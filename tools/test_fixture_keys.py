"""Tests of fixture_keys.py: the key tables of TEST_CASES.md and the fixtures read through them."""

from __future__ import annotations

import copy
import json
import tempfile
import unittest
from pathlib import Path
from typing import Any

import fixture_keys

ROOT = Path(__file__).resolve().parents[1]
DEMO = json.loads((ROOT / "tests/derivations/prototype/demo-portfolio.json").read_text("utf-8"))
MAPPING = fixture_keys.load_mapping(ROOT)


def fixtures() -> dict[str, dict[str, Any]]:
    found: dict[str, dict[str, Any]] = {}
    for path in sorted((ROOT / "tests/fixtures").glob("*.json")):
        found[path.stem] = json.loads(path.read_text("utf-8"))
    return found


def small() -> dict[str, Any]:
    """A fixture of one netting set with a repo-style transaction and two collateral items."""
    return {
        "schema_version": 1, "kind": "sft-fixture", "id": "illustrative-small", "synthetic": True,
        "description": "A test", "category": "nominal", "calculation_currency_code": "EUR",
        "valuation_date": "2026-09-30",
        "netting_sets": [{
            "id": "NS", "counterparty_id": "CP",
            "inputs": {"master_netting_agreement_flag": True, "counterparty_class_code": "INST",
                       "counterparty_credit_quality_step_count": 1,
                       "large_or_illiquid_flag": False, "remargin_frequency_business_days": 3},
            "transactions": [{"id": "T1", "product": "reverse_repo", "inputs": {
                "start_date": "2026-09-15", "maturity_date": "2026-12-15", "asset_code": "CASH",
                "market_value_amount": 100, "currency_code": "EUR"}}],
            "collateral": [
                {"id": "C1", "transaction_id": "T1", "inputs": {
                    "asset_code": "DEBT", "issue_id": "I1", "issuer_code": "SOV",
                    "credit_quality_step_count": 1, "security_maturity_date": "2030-08-15",
                    "market_value_amount": 50, "currency_code": "USD", "fx_rate": 0.86}},
                {"id": "C2", "transaction_id": "T1", "inputs": {
                    "asset_code": "CASH", "market_value_amount": 40, "currency_code": "USD",
                    "fx_rate": 0.86}}]}]}


class MappingTests(unittest.TestCase):
    def test_tables_are_read_from_the_document(self) -> None:
        self.assertEqual(len(MAPPING.products), 5)
        self.assertEqual(MAPPING.products["margin_lending"], "MARGINLEND")
        names = [q.quantity for q in MAPPING.quantities]
        self.assertEqual(len(names), len(set(names)))
        status = MAPPING.quantity("netting_set_status")
        self.assertIsNotNone(status)
        assert status is not None
        self.assertEqual((status.source, status.column, status.unit), ("Results", "Status", "text"))
        self.assertIsNone(status.rule_netted)
        self.assertIsNone(MAPPING.quantity("no_such_quantity"))

    def test_every_input_sheet_column_is_mapped_once_and_in_order(self) -> None:
        for sheet, count in (("NettingSets", 14), ("Transactions", 16)):
            columns = MAPPING.sheet_columns(sheet)
            self.assertEqual(len(columns), count, sheet)
            indexes = [fixture_keys.column_index(c.column) for c in columns]
            self.assertEqual(indexes, sorted(set(indexes)))
            self.assertEqual(indexes[0], 2)  # column C, as the template's input sheets

    def test_column_index(self) -> None:
        self.assertEqual([fixture_keys.column_index(c) for c in ("A", "C", "R", "Z", "AA")],
                         [0, 2, 17, 25, 26])

    def test_columns_of_the_template_match_the_headers_the_table_names(self) -> None:
        text = (ROOT / "tools/build_template.py").read_text("utf-8")
        for key in MAPPING.inputs:
            if key.sheet in ("NettingSets", "Transactions"):
                self.assertIn(f'("{key.header}",', text, key)

    def test_every_key_of_every_fixture_is_mapped(self) -> None:
        by_level = {level: {k.key for k in MAPPING.keys_for(level)}
                    for level in ("netting_set", "transaction", "collateral")}
        for name, fixture in fixtures().items():
            for netting_set in fixture["netting_sets"]:
                self.assertLessEqual(set(netting_set["inputs"]), by_level["netting_set"], name)
                for transaction in netting_set["transactions"]:
                    self.assertLessEqual(set(transaction["inputs"]), by_level["transaction"], name)
                for item in netting_set["collateral"]:
                    self.assertLessEqual(set(item["inputs"]), by_level["collateral"], name)

    def test_a_missing_table_or_section_is_reported(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            (root / "docs/methodology").mkdir(parents=True)
            document = root / fixture_keys.DOCUMENT
            document.write_text("# Cases\n\n## Something else\n", encoding="utf-8")
            with self.assertRaisesRegex(fixture_keys.FixtureError, "no section"):
                fixture_keys.load_mapping(root)
            document.write_text("# Cases\n\n## Prototype input keys\n\n| Level |\n| --- |\n",
                                encoding="utf-8")
            with self.assertRaisesRegex(fixture_keys.FixtureError, "no table headed 'Product'"):
                fixture_keys.load_mapping(root)

    def test_a_malformed_row_is_reported(self) -> None:
        text = (ROOT / fixture_keys.DOCUMENT).read_text("utf-8")
        for old, new, message in (
                ("| leg | `issue_id` | inputs |", "| leg | `issue_id` | nowhere |", "unknown level"),
                ("| mna | flag |\n", "| mna |\n", "does not have 8 cells"),
                ("| `netting_set_status` | Results |", "| `netting_set_status` | Sheet9 |",
                 "unknown source")):
            with tempfile.TemporaryDirectory() as directory:
                root = Path(directory)
                (root / "docs/methodology").mkdir(parents=True)
                self.assertIn(old, text)
                (root / fixture_keys.DOCUMENT).write_text(text.replace(old, new, 1),
                                                          encoding="utf-8")
                with self.assertRaisesRegex(fixture_keys.FixtureError, message):
                    fixture_keys.load_mapping(root)


class PrototypeInputsTests(unittest.TestCase):
    def test_a_fixture_becomes_the_workbook_rows(self) -> None:
        inputs = fixture_keys.prototype_inputs(small(), MAPPING)
        self.assertEqual(inputs.params, {"AsOfDate": "2026-09-30", "ReportingCcy": "EUR"})
        self.assertEqual(inputs.fx, {"EUR": 1, "USD": 0.86})
        row = inputs.netting_sets[0]
        self.assertEqual((row["id"], row["counterparty"], row["mna"], row["large"], row["class"]),
                         ("NS", "CP", "Y", "N", "INST"))
        self.assertEqual((row["cqs"], row["remargin_bd"], row["scra"], row["regime"]),
                         (1, 3, "", ""))
        # the lent leg first, then the legs received, each carrying the transaction's data
        self.assertEqual([(g["leg"], g["tx"], g["side"]) for g in inputs.legs],
                         [("T1", "T1", "LENT"), ("C1", "T1", "RECEIVED"), ("C2", "T1", "RECEIVED")])
        for leg in inputs.legs:
            self.assertEqual((leg["ns"], leg["type"], leg["start"], leg["maturity"]),
                             ("NS", "REVREPO", "2026-09-15", "2026-12-15"))
        self.assertEqual((inputs.legs[1]["asset"], inputs.legs[1]["cqs"], inputs.legs[1]["mv"],
                          inputs.legs[1]["ccy"], inputs.legs[1]["listing"]), ("DEBT", 1, 50, "USD", ""))

    def test_flags_and_blanks(self) -> None:
        fixture = small()
        inputs = fixture["netting_sets"][0]["inputs"]
        inputs["master_netting_agreement_flag"] = False
        inputs["margin_disputes_flag"] = True
        inputs["scra_grade_code"] = None
        row = fixture_keys.prototype_inputs(fixture, MAPPING).netting_sets[0]
        self.assertEqual((row["mna"], row["disputes"], row["scra"], row["zero_haircut"]),
                         ("N", "Y", "", ""))
        inputs["margin_disputes_flag"] = "yes"
        with self.assertRaisesRegex(fixture_keys.FixtureError, "not true or false"):
            fixture_keys.prototype_inputs(fixture, MAPPING)

    def test_a_product_outside_the_table_is_written_upper_case(self) -> None:
        fixture = small()
        fixture["netting_sets"][0]["transactions"][0]["product"] = "swap"
        legs = fixture_keys.prototype_inputs(fixture, MAPPING).legs
        self.assertEqual({leg["type"] for leg in legs}, {"SWAP"})

    def test_a_number_must_be_a_number(self) -> None:
        fixture = small()
        fixture["netting_sets"][0]["collateral"][0]["inputs"]["market_value_amount"] = "50"
        with self.assertRaisesRegex(fixture_keys.FixtureError, "market_value_amount"):
            fixture_keys.prototype_inputs(fixture, MAPPING)

    def test_currencies_need_one_rate_into_the_calculation_currency(self) -> None:
        fixture = small()
        # every leg in another currency states its rate, even when another leg already did
        del fixture["netting_sets"][0]["collateral"][0]["inputs"]["fx_rate"]
        with self.assertRaisesRegex(fixture_keys.FixtureError, "USD needs an fx_rate"):
            fixture_keys.prototype_inputs(fixture, MAPPING)
        fixture = small()
        fixture["netting_sets"][0]["collateral"][1]["inputs"]["fx_rate"] = 0.9
        with self.assertRaisesRegex(fixture_keys.FixtureError, "has the rates 0.86 and 0.9"):
            fixture_keys.prototype_inputs(fixture, MAPPING)
        fixture = small()
        fixture["netting_sets"][0]["transactions"][0]["inputs"]["fx_rate"] = 1.1
        with self.assertRaisesRegex(fixture_keys.FixtureError, "has the rate 1, not 1.1"):
            fixture_keys.prototype_inputs(fixture, MAPPING)

    def test_collateral_must_belong_to_a_transaction(self) -> None:
        fixture = small()
        fixture["netting_sets"][0]["collateral"][0]["transaction_id"] = None
        with self.assertRaisesRegex(fixture_keys.FixtureError, "only legs of a transaction"):
            fixture_keys.prototype_inputs(fixture, MAPPING)
        fixture["netting_sets"][0]["collateral"][0]["transaction_id"] = "T9"
        with self.assertRaisesRegex(fixture_keys.FixtureError, "collateral\\[0\\]"):
            fixture_keys.prototype_inputs(fixture, MAPPING)

    def test_the_input_is_not_changed(self) -> None:
        fixture = small()
        before = copy.deepcopy(fixture)
        fixture_keys.prototype_inputs(fixture, MAPPING)
        self.assertEqual(fixture, before)

    def test_ported_fixtures_carry_the_demo_portfolio(self) -> None:
        """Each netting set of the demo portfolio is in a fixture with the same inputs."""
        by_id = {}
        for name, fixture in fixtures().items():
            for netting_set in fixture["netting_sets"]:
                by_id[netting_set["id"]] = (name, fixture)
        legs_fields = ("tx", "side", "type", "start", "maturity", "asset", "issue", "issuer", "cqs",
                       "sec_maturity", "listing", "fund_h", "mv", "ccy")
        for demo_set in DEMO["netting_sets"]:
            name, fixture = by_id[demo_set["id"]]
            inputs = fixture_keys.prototype_inputs(fixture, MAPPING)
            self.assertEqual(inputs.params["AsOfDate"], DEMO["params"]["AsOfDate"], name)
            row = {k: v for k, v in inputs.netting_sets[0].items() if k != "counterparty"}
            self.assertEqual(row, {k: v for k, v in demo_set.items() if k != "counterparty"}, name)
            wanted = sorted(tuple(str(leg[f]) for f in legs_fields) for leg in DEMO["legs"]
                            if leg["ns"] == demo_set["id"])
            found = sorted(tuple(str(leg[f]) for f in legs_fields) for leg in inputs.legs)
            self.assertEqual(found, wanted, name)
            for currency, rate in inputs.fx.items():
                self.assertEqual(rate, DEMO["fx"][currency], name)


if __name__ == "__main__":
    unittest.main()
