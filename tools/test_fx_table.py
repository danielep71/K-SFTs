"""Tests of the FX table of Params in the workbook template (#397).

The rates are quoted as the market quotes them: units of each currency per 1 unit of the reporting currency. The
template lists the euro and the currencies of the ECB reference rates of the demo portfolio, with a Pair label, and
spare input rows below them, unlocked and validated, so that a currency can be added with the sheet protected.
The rebase reads the rows of the table as a run reads them, past a currency cell that holds a worksheet error.
"""

from __future__ import annotations

import json
import re
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree

from test_template_buttons import sheet_parts

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "src" / "workbook" / "SFT_Template.xlsx"
DEMO = ROOT / "tests" / "derivations" / "prototype" / "demo-portfolio.json"
CONFIG = ROOT / "src" / "core" / "CORE_Config.bas"
MAIN_MODULE = ROOT / "src" / "workbook" / "M_Main.bas"
MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
HEADERS = ["Currency Code", "Currency Description", "Units of ccy per 1 unit of reporting ccy", "Pair"]


def column_row(ref: str) -> tuple[str, int]:
    match = re.fullmatch(r"([A-Z]+)(\d+)", ref)
    assert match, ref
    return match.group(1), int(match.group(2))


class FxTableTests(unittest.TestCase):
    sheet: ElementTree.Element
    workbook: str
    locked: list[bool]
    cells: dict[str, tuple[str | None, int]]
    header: int
    fx: dict[str, float]

    @classmethod
    def setUpClass(cls) -> None:
        with zipfile.ZipFile(TEMPLATE) as package:
            workbook = package.read("xl/workbook.xml").decode("utf-8")
            strings = [re.sub("<[^>]+>", "", item) for item in
                       re.findall(r"<si>(.*?)</si>", package.read("xl/sharedStrings.xml").decode("utf-8"), re.S)]
            styles = ElementTree.fromstring(package.read("xl/styles.xml"))
            cls.sheet = ElementTree.fromstring(package.read(sheet_parts(package)["Params"]))
        cls.workbook = workbook
        cls.locked = []
        xfs = styles.find(MAIN + "cellXfs")
        assert xfs is not None
        for xf in xfs:
            protection = xf.find(MAIN + "protection")
            cls.locked.append(protection is None or protection.attrib.get("locked", "1") != "0")
        cls.cells = {}
        for cell in cls.sheet.iter(MAIN + "c"):
            value = cell.findtext(MAIN + "v")
            formula = cell.findtext(MAIN + "f")
            if cell.attrib.get("t") == "s" and value is not None:
                value = strings[int(value)]
            cls.cells[cell.attrib["r"]] = (formula and "=" + formula or value, int(cell.attrib.get("s", "0")))
        top = re.search(r"<definedName name=\"FX_Table\">'?Params'?!\$C\$(\d+)<", workbook)
        assert top is not None
        cls.header = int(top.group(1))
        cls.fx = json.loads(DEMO.read_text())["fx"]

    def test_the_headers_are_those_the_engine_reads(self) -> None:
        found = [self.cells.get(f"{column}{self.header}", (None, 0))[0] for column in "CDEF"]
        self.assertEqual(found, HEADERS)
        config = CONFIG.read_bytes().decode("cp1252")
        self.assertIn(f'FX_HEADERS         As String = "{HEADERS[0]}||{HEADERS[2]}"', config)

    def test_the_rates_are_market_quotes_of_the_demo_portfolio(self) -> None:
        for offset, (code, rate) in enumerate(self.fx.items(), 1):
            row = self.header + offset
            self.assertEqual(self.cells[f"C{row}"][0], code)
            self.assertEqual(float(self.cells[f"E{row}"][0] or "nan"), rate, code)
        self.assertEqual(self.fx["EUR"], 1)
        self.assertGreater(self.fx["USD"], 1)  # EUR/USD above 1: units of USD per 1 EUR, not the inverse

    def test_every_row_has_a_pair_label(self) -> None:
        row = self.header + 1
        self.assertEqual(self.cells[f"F{row}"][0], f'=IF($C{row}="","",ReportingCcy&"/"&$C{row})')

    def test_the_spare_rows_are_unlocked_and_validated(self) -> None:
        validations = {item.attrib.get("promptTitle"): item.attrib["sqref"]
                       for item in self.sheet.iter(MAIN + "dataValidation")}
        _, last = column_row(validations["Currency"].split(":")[1])
        self.assertEqual(validations["FX rate"], f"E{self.header + 1}:E{last}")
        spare = self.header + len(self.fx) + 1
        self.assertGreater(last, spare)
        for row in range(self.header + 1, last + 1):
            for column in "CDE":
                cell = self.cells.get(f"{column}{row}")
                self.assertIsNotNone(cell, f"{column}{row}")
                assert cell is not None
                self.assertFalse(self.locked[cell[1]], f"{column}{row} is locked")

    def test_the_rebase_reads_past_a_currency_error_and_refuses_it(self) -> None:
        # LibreOffice reads =NA() in a cell as 0, so no workbook scenario can hold a currency error: the source is
        # checked instead. A currency cell holding an error is blank to IsBlankCell; the run reads past it
        # (CORE_Engine.LoadFXTable), so a rebase that stopped there would leave the rates below it unrebased.
        source = re.sub(r" _\n\s*", " ", MAIN_MODULE.read_text(encoding="cp1252"))
        for name in ("Private Function RebaseFxTable(", "Private Function FxTableRate("):
            body = source[source.index(name):]
            body = body[: body.index("End Function")]
            loops = re.findall(r"Do While Not CORE_Util\.IsBlankCell\(Header\.Offset\(([^)]*)\)\.Value\)(.*)", body)
            self.assertTrue(loops, name)
            for offset, rest in loops:
                self.assertIn(f"Or VBA.IsError(Header.Offset({offset}).Value)", rest, name)
        rebase = source[source.index("Private Function RebaseFxTable("):]
        rebase = rebase[: rebase.index("End Function")]
        refusal = rebase.index("If VBA.IsError(Header.Offset(RowIndex, 0).Value) Then")
        self.assertIn("RESULT=REFUSED; reason=", rebase[refusal:refusal + 400])
        self.assertLess(refusal, rebase.index("WRITE THEM ALL, OR NONE"))


if __name__ == "__main__":
    unittest.main()
