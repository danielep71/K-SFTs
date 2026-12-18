"""Tests of input_rules.py and check_input_rules.py: the template holds the shading and the validations
of the input sheets (#372), and each departure is reported."""

from __future__ import annotations

import re
import shutil
import tempfile
import unittest
import zipfile
from collections.abc import Callable
from pathlib import Path

import check_input_rules
import input_rules
from check_input_rules import ENGINE, TABLES, TEMPLATE, check
from check_sheet_layout import sheet_parts
from test_check_sheet_layout import rewrite

ROOT = Path(__file__).resolve().parents[1]
GEOMETRY = input_rules.Geometry(input_rules.Rows(7, 206), input_rules.Rows(5, 5004), input_rules.Rows(23, 57),
                                input_rules.Rows(62, 95), input_rules.Rows(100, 139))
# A cell reference whose column is not absolute: a letter group, not after "$" or a letter, then a row
RELATIVE_COLUMN = re.compile(r"(?<![$A-Za-z_])[A-Z]{1,3}(?=\$?\d|\{r\})")


class RulesTest(unittest.TestCase):
    def test_every_formula_keeps_its_columns_and_moves_its_rows(self) -> None:
        for rule in input_rules.rules(GEOMETRY):
            with self.subTest(rule=rule.id):
                self.assertIn("{r}", rule.formula)
                self.assertEqual(RELATIVE_COLUMN.findall(re.sub(r'"[^"]*"', '""', rule.formula)), [])
                self.assertNotIn("{r}", rule.at(9))
                self.assertIn(f"${rule.column}9", rule.at(9))

    def test_every_formula_fits_the_dialogs_of_excel(self) -> None:
        for rule in input_rules.rules(GEOMETRY):
            with self.subTest(rule=rule.id):
                self.assertLessEqual(len(rule.at(rule.rows.last)), input_rules.FORMULA_LIMIT)

    def test_no_formula_refers_to_another_sheet_or_holds_an_array_constant(self) -> None:
        for rule in input_rules.rules(GEOMETRY):
            with self.subTest(rule=rule.id):
                self.assertIsNone(check_input_rules.excel_problem(rule.at(rule.rows.first)))
        self.assertEqual(input_rules.range_names(GEOMETRY), {"FX_Codes": "'Params'!$C$100:$C$139",
                                                             "NettingSet_IDs": "'NettingSets'!$C$7:$C$206"})
        self.assertIsNotNone(check_input_rules.excel_problem("COUNTIF(Params!$C$100:$C$139,$F7)=0"))
        self.assertIsNotNone(check_input_rules.excel_problem("MATCH($H7,{1,2,3},0)"))

    def test_ids_are_unique_and_messages_tell_the_rules_of_a_sheet_apart(self) -> None:
        rules = input_rules.rules(GEOMETRY)
        self.assertEqual(len({rule.id for rule in rules}), len(rules))
        for rule in rules:
            others = [other.id for other in rules if other.sheet == rule.sheet and other is not rule
                      and rule.message in other.message]
            self.assertEqual(others, [], rule.id)

    def test_only_a_netting_set_shades_every_row_of_a_repeated_id(self) -> None:
        self.assertEqual([rule.id for rule in input_rules.rules(GEOMETRY) if rule.duplicate], ["ns-duplicate"])

    def test_every_input_column_of_the_engine_is_listed_once(self) -> None:
        columns = input_rules.validated(GEOMETRY)
        self.assertEqual([c.column for c in columns if c.sheet == "NettingSets"], list("CDEFGHIJKLMNOP"))
        self.assertEqual([c.column for c in columns if c.sheet == "Transactions"], list("CDEFGHIJKLMNOPQRS"))
        self.assertEqual(len(input_rules.PARAMETERS), 14)
        self.assertLessEqual(set(input_rules.REGULATORY_PARAMETERS), set(input_rules.PARAMETERS))


class CoverageTest(unittest.TestCase):
    def test_a_column_is_covered_only_without_a_gap(self) -> None:
        rows = input_rules.Rows(5, 10)
        self.assertTrue(check_input_rules.covered("F", rows, check_input_rules.boxes("F5:F7 E8:G10")))
        self.assertFalse(check_input_rules.covered("F", rows, check_input_rules.boxes("F5:F7 F9:F10")))
        self.assertFalse(check_input_rules.covered("F", rows, check_input_rules.boxes("E5:E10")))
        self.assertTrue(check_input_rules.covered("E", input_rules.Rows(6, 6), check_input_rules.boxes("E6")))


class TemplateTest(unittest.TestCase):
    def setUp(self) -> None:
        self.folder = Path(tempfile.mkdtemp(prefix="input-rules-"))
        for path in (TEMPLATE, ENGINE, TABLES):
            (self.folder / path).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy(ROOT / path, self.folder / path)
        with zipfile.ZipFile(ROOT / TEMPLATE) as package:
            self.parts = sheet_parts(package)

    def tearDown(self) -> None:
        shutil.rmtree(self.folder)

    def sheet(self, name: str, change: Callable[[str], str]) -> None:
        rewrite(self.folder / TEMPLATE, self.parts[name], change)

    def findings(self) -> list[str]:
        return [str(item) for item in check(self.folder)[0]]

    def assertFinding(self, text: str) -> None:
        findings = self.findings()
        self.assertTrue(any(text in item for item in findings), findings)

    def test_the_template_holds_every_rule_and_validation(self) -> None:
        findings, shaded, checked = check(ROOT)
        self.assertEqual([str(item) for item in findings], [])
        self.assertEqual(shaded, len(input_rules.rules(GEOMETRY)))
        self.assertEqual(checked, len(input_rules.validated(GEOMETRY)) + len(input_rules.PARAMETERS))

    def test_a_missing_shading_rule_is_reported(self) -> None:
        self.sheet("Transactions", lambda xml: re.sub(
            r'<conditionalFormatting sqref="I5:I5004">.*?</conditionalFormatting>', "", xml, flags=re.S))
        self.assertFinding("Transactions!I5:I5004: rule tx-side of tools/input_rules.py is missing")

    def test_a_rule_not_listed_is_reported(self) -> None:
        self.sheet("Transactions", lambda xml: xml.replace(
            '<conditionalFormatting sqref="I5:I5004">',
            '<conditionalFormatting sqref="D5:D5004"><cfRule type="expression" dxfId="0" priority="99">'
            '<formula>LEN($D5)&gt;9</formula></cfRule></conditionalFormatting>'
            '<conditionalFormatting sqref="I5:I5004">', 1))
        self.assertFinding("Transactions!D5:D5004: a conditional format not listed")

    def test_a_changed_formula_is_reported_both_ways(self) -> None:
        self.sheet("Transactions", lambda xml: xml.replace('|LENT|', '|LENDER|', 1))
        self.assertFinding("Transactions!I5:I5004: a conditional format not listed")
        self.assertFinding("rule tx-side of tools/input_rules.py is missing")

    def test_a_formula_excel_would_not_open_is_reported(self) -> None:
        self.sheet("Transactions", lambda xml: xml.replace("FX_Codes", "Params!$C$100:$C$139", 1))
        self.assertFinding("Transactions!R5:R5004: a conditional format refers to another sheet")
        self.sheet("NettingSets", lambda xml: xml.replace("MOD(", "MATCH({1,2},", 1))
        self.assertFinding("NettingSets!H7:H206: a conditional format holds an array constant")

    def test_a_range_name_that_moved_is_reported(self) -> None:
        rewrite(self.folder / TEMPLATE, "xl/workbook.xml", lambda xml: xml.replace("$C$100:$C$139", "$C$100:$C$120", 1))
        self.assertFinding("workbook name FX_Codes must refer to 'Params'!$C$100:$C$139")

    def test_a_missing_validation_is_reported(self) -> None:
        self.sheet("Transactions", lambda xml: re.sub(r'<dataValidation [^>]*sqref="I5:I5004">.*?</dataValidation>',
                                                      "", xml, flags=re.S))
        self.assertFinding("Transactions!I5:I5004: Side needs a validation with an input message")

    def test_a_regulatory_value_missing_from_an_error_message_is_reported(self) -> None:
        self.sheet("Params", lambda xml: xml.replace(" Regulatory value: 30%.", "", 1))
        self.assertFinding("parameter NonEligibleHaircut must give its regulatory value")

    def test_a_message_the_engine_does_not_write_is_reported(self) -> None:
        path = self.folder / ENGINE
        text = path.read_text(encoding="cp1252")
        path.write_text(text.replace("Side must be LENT or RECEIVED", "Side is LENT or RECEIVED"),
                        encoding="cp1252", newline="")
        self.assertFinding("rule tx-side cites 'Side must be LENT or RECEIVED'")


if __name__ == "__main__":
    unittest.main()
