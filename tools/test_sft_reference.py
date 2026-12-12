"""Tests of tests/derivations/sft_reference.py: its fixture mode, and that it honours signs,
units, rounding and aggregation. Expected values here are worked by hand in the tests, never
taken from the workbook."""

from __future__ import annotations

import contextlib
import copy
import importlib.util
import io
import json
import math
import tempfile
import unittest
from pathlib import Path
from types import ModuleType
from typing import Any
from unittest import mock

import fixture_keys

ROOT = Path(__file__).resolve().parents[1]


def load_reference() -> ModuleType:
    spec = importlib.util.spec_from_file_location(
        "sft_reference", ROOT / "tests/derivations/sft_reference.py")
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


REF: Any = load_reference()
MAPPING = fixture_keys.load_mapping(ROOT)
BASE, TABLES = REF.load_reference_data()
SQRT_HALF = math.sqrt(0.5)  # sqrt((N_R + T_M - 1) / 10) for daily remargining and 5 BD


def ns_inputs(**more: Any) -> dict[str, Any]:
    out: dict[str, Any] = {"master_netting_agreement_flag": True, "counterparty_class_code": "INST",
                           "counterparty_credit_quality_step_count": 1,
                           "large_or_illiquid_flag": False, "margin_disputes_flag": False,
                           "zero_haircut_conditions_flag": False}
    out.update(more)
    return out


def cash(mv: float, ccy: str = "EUR", **more: Any) -> dict[str, Any]:
    out = {"asset_code": "CASH", "market_value_amount": mv, "currency_code": ccy}
    if ccy != "EUR":
        out["fx_rate"] = RATES[ccy]
    out.update(more)
    return out


def bond(mv: float, issue: str, maturity: str = "2030-08-15", ccy: str = "EUR") -> dict[str, Any]:
    out = {"asset_code": "DEBT", "issue_id": issue, "issuer_code": "SOV",
           "credit_quality_step_count": 1, "security_maturity_date": maturity,
           "market_value_amount": mv, "currency_code": ccy}
    if ccy != "EUR":
        out["fx_rate"] = RATES[ccy]
    return out


RATES = {"USD": 1.16, "GBP": 0.86}  # units of the currency per 1 EUR, as the market quotes them


def make(inputs: dict[str, Any], *transactions: tuple[dict[str, Any], list[dict[str, Any]]],
         date: str = "2026-09-30", product: str = "reverse_repo") -> dict[str, Any]:
    """A fixture of one netting set; each transaction is (lent leg inputs, [received legs])."""
    txs, collateral = [], []
    for index, (lent, received) in enumerate(transactions, 1):
        txs.append({"id": f"T{index}", "product": product,
                    "inputs": {"start_date": "2026-09-15", "maturity_date": "2026-12-15", **lent}})
        for number, item in enumerate(received, 1):
            collateral.append({"id": f"C{index}{number}", "transaction_id": f"T{index}",
                               "inputs": item})
    return {"schema_version": 1, "kind": "sft-fixture", "id": "illustrative-unit",
            "synthetic": True, "description": "A unit test", "category": "nominal",
            "calculation_currency_code": "EUR", "valuation_date": date,
            "netting_sets": [{"id": "NS", "counterparty_id": "CP", "inputs": inputs,
                              "transactions": txs, "collateral": collateral}]}


def results(fixture: dict[str, Any]) -> tuple[dict[str, Any], dict[str, Any]]:
    res, detail = REF.fixture_results(fixture, MAPPING, BASE, TABLES)
    return res["NS"], detail.get("NS", {})


def repository_fixtures() -> dict[str, dict[str, Any]]:
    return {path.stem: json.loads(path.read_text("utf-8"))
            for path in sorted((ROOT / "tests/fixtures").glob("*.json"))}


class DemoPortfolioTests(unittest.TestCase):
    def test_fixtures_reproduce_the_demo_portfolios_expected_values(self) -> None:
        demo = json.loads((ROOT / "tests/derivations/prototype/demo-portfolio.expected.json")
                          .read_text("utf-8"))["results"]
        seen = set()
        for name, fixture in repository_fixtures().items():
            res, _ = REF.fixture_results(fixture, MAPPING, BASE, TABLES)
            for ns_id, got in res.items():
                if ns_id not in demo:
                    continue
                seen.add(ns_id)
                self.assertEqual(set(got), set(demo[ns_id]), f"{name} {ns_id}")
                for key, want in demo[ns_id].items():
                    if isinstance(want, str):
                        self.assertEqual(got[key], want, f"{name} {ns_id} {key}")
                    else:  # the legs are summed in another order: equal to rounding, 1e-12 relative
                        self.assertTrue(math.isclose(got[key], want, rel_tol=1e-12, abs_tol=1e-9),
                                        f"{name} {ns_id} {key}: {got[key]!r} vs {want!r}")
        self.assertEqual(seen, set(demo))

    def test_the_prototype_path_is_unchanged(self) -> None:
        demo = json.loads((ROOT / "tests/derivations/prototype/demo-portfolio.json").read_text())
        expected = json.loads((ROOT / "tests/derivations/prototype/demo-portfolio.expected.json")
                              .read_text("utf-8"))["results"]
        self.assertEqual(json.loads(json.dumps(REF.calculate(demo, TABLES))), expected)

    def test_a_stop_is_a_run_stopped_error(self) -> None:
        demo = json.loads((ROOT / "tests/derivations/prototype/demo-portfolio.json").read_text())
        demo["params"]["AsOfDate"] = "2024-12-31"
        with self.assertRaises(REF.RunStopped):
            REF.calculate(demo, TABLES)
        demo["params"].update(AsOfDate="2026-09-30", Regime="BCBS")
        with self.assertRaises(ValueError):
            REF.calculate(demo, TABLES)


class SignsUnitsRoundingAndAggregationTests(unittest.TestCase):
    def test_the_exposure_is_floored_at_zero_not_negative(self) -> None:
        res, _ = results(make(ns_inputs(), (cash(100.0), [cash(200.0)])))
        self.assertEqual((res["e_star"], res["sum_e"], res["sum_c"]), (0.0, 100.0, 200.0))
        self.assertGreaterEqual(res["e_star"], 0.0)
        self.assertFalse(math.copysign(1.0, res["e_star"]) < 0)  # not even -0.0

    def test_lent_is_the_exposure_and_received_the_collateral(self) -> None:
        # cash against cash carries no haircut: E* is E - C, and only when E is the larger
        res, _ = results(make(ns_inputs(), (cash(100.0), [cash(90.0)])))
        self.assertEqual(res["e_star"], 10.0)
        res, _ = results(make(ns_inputs(), (cash(90.0), [cash(100.0)])))
        self.assertEqual(res["e_star"], 0.0)

    def test_without_netting_each_transaction_is_floored_before_the_sum(self) -> None:
        fixture = make(ns_inputs(master_netting_agreement_flag=False),
                       (cash(100.0), [cash(150.0)]), (cash(100.0), [cash(60.0)]))
        res, detail = results(fixture)
        self.assertEqual(detail, {"T1": 0.0, "T2": 40.0})
        self.assertEqual(res["e_star"], 40.0)  # not 100 + 100 - 150 - 60 = -10, floored to 0
        self.assertEqual(res["sum_e"], 200.0)
        self.assertEqual(res["sum_c"], 210.0)

    def test_without_netting_the_haircut_scales_with_the_holding_period(self) -> None:
        # one reverse repo against a 3-5 year sovereign bond: H10 = 2%, scaled by sqrt(5 / 10)
        lent, received = 1_000_000.37, 1_000_000.11
        fixture = make(ns_inputs(master_netting_agreement_flag=False), (cash(lent), [bond(
            received, "B")]))
        res, detail = results(fixture)
        closed = lent - received * (1 - 0.02 * SQRT_HALF)
        self.assertTrue(math.isclose(res["e_star"], closed, rel_tol=1e-13))
        self.assertEqual(res["holding_bd"], 5)
        self.assertEqual(detail["T1"], res["e_star"])

    def test_nothing_is_rounded_on_the_way(self) -> None:
        lent, received = 1_000_000.37, 1_000_000.11
        res, _ = results(make(ns_inputs(master_netting_agreement_flag=False),
                              (cash(lent), [bond(received, "B")])))
        self.assertNotEqual(res["e_star"], round(res["e_star"], 2))
        self.assertNotEqual(res["e_star"], round(res["e_star"]))
        # the amounts are summed as given, to the cent and beyond
        res, _ = results(make(ns_inputs(), (cash(0.1), [cash(0.05)]), (cash(0.2), [cash(0.01)])))
        self.assertEqual(res["sum_e"], 0.1 + 0.2)
        self.assertEqual(res["sum_c"], 0.05 + 0.01)

    def test_net_and_gross_are_summed_over_the_issues(self) -> None:
        # two issues received against cash: H10 2% (3-5 years) and 4% (5-10 years), both scaled
        a, b = 6_000_000.0, 4_000_000.0
        fixture = make(ns_inputs(), (cash(10_000_000.0), [
            bond(a, "A", "2030-08-15"), bond(b, "B", "2033-05-25")]))
        res, _ = results(fixture)
        net = a * 0.02 * SQRT_HALF + b * 0.04 * SQRT_HALF
        self.assertTrue(math.isclose(res["net"], net, rel_tol=1e-13))
        self.assertTrue(math.isclose(res["gross"], net, rel_tol=1e-13))  # same sign: net = gross
        self.assertEqual(res["n"], 2)
        self.assertTrue(math.isclose(res["systematic"], 0.4 * net, rel_tol=1e-13))
        self.assertTrue(math.isclose(res["idiosyncratic"], 0.6 * net / math.sqrt(2), rel_tol=1e-13))
        expected = 0.4 * net + 0.6 * net / math.sqrt(2)  # E - C = 0, no currency mismatch
        self.assertTrue(math.isclose(res["e_star"], expected, rel_tol=1e-13))

    def test_offsetting_issues_net_but_add_up_in_gross(self) -> None:
        # one issue lent and one received: the net exposure is the difference of E_s x H_s, the
        # gross one the sum of |E_s| x H_s
        lent = {"asset_code": "DEBT", "issue_id": "L", "issuer_code": "SOV",
                "credit_quality_step_count": 1, "security_maturity_date": "2033-05-25",
                "market_value_amount": 5_000_000.0, "currency_code": "EUR"}
        res, _ = results(make(ns_inputs(), (lent, [bond(8_000_000.0, "R", "2030-08-15")])))
        h_lent, h_recv = 0.04 * SQRT_HALF, 0.02 * SQRT_HALF
        net = abs(5_000_000.0 * h_lent - 8_000_000.0 * h_recv)
        gross = 5_000_000.0 * h_lent + 8_000_000.0 * h_recv
        self.assertTrue(math.isclose(res["net"], net, rel_tol=1e-12))
        self.assertTrue(math.isclose(res["gross"], gross, rel_tol=1e-13))
        self.assertLess(res["net"], res["gross"])
        self.assertEqual(res["n"], 2)

    def test_an_issue_below_a_tenth_of_the_largest_is_not_counted_in_n(self) -> None:
        big = bond(6_000_000.0, "A")
        small = bond(500_000.0, "B", "2033-05-25")  # below 10% of 6,000,000
        res, _ = results(make(ns_inputs(), (cash(6_500_000.0), [big, small])))
        self.assertEqual(res["n"], 1)
        net = 6_000_000.0 * 0.02 * SQRT_HALF + 500_000.0 * 0.04 * SQRT_HALF
        self.assertTrue(math.isclose(res["net"], net, rel_tol=1e-13))  # still in net and gross
        self.assertTrue(math.isclose(res["gross"], net, rel_tol=1e-13))

    def test_the_currency_mismatch_is_per_currency_not_per_leg(self) -> None:
        # EUR 10m lent against USD 4m and GBP 2m cash received, and USD 1m cash lent: the USD
        # position is 1m - 4m in USD, the GBP one -2m, each converted and charged 8% x sqrt(0.5)
        fixture = make(ns_inputs(), (cash(10_000_000.0), [cash(4_000_000.0, "USD"),
                                                          cash(2_000_000.0, "GBP")]),
                       (cash(1_000_000.0, "USD"), [cash(0.0, "EUR")]))
        res, _ = results(fixture)
        usd = abs((1_000_000.0 - 4_000_000.0) / 1.16)
        gbp = abs(-2_000_000.0 / 0.86)
        fx_term = (usd + gbp) * 0.08 * SQRT_HALF
        self.assertTrue(math.isclose(res["fx_term"], fx_term, rel_tol=1e-13))
        e = 10_000_000.0 + 1_000_000.0 / 1.16
        c = 4_000_000.0 / 1.16 + 2_000_000.0 / 0.86
        self.assertEqual(res["sum_e"], e)
        self.assertEqual(res["sum_c"], c)
        self.assertTrue(math.isclose(res["e_star"], e - c + fx_term, rel_tol=1e-13))

    def test_the_settlement_currency_has_no_mismatch(self) -> None:
        fixture = make(ns_inputs(settlement_currency_code="USD"),
                       (cash(1_000_000.0, "USD"), [cash(900_000.0, "USD")]))
        res, _ = results(fixture)
        self.assertEqual(res["fx_term"], 0)
        self.assertTrue(math.isclose(res["e_star"], 100_000.0 / 1.16, rel_tol=1e-13))

    def test_without_netting_a_collateral_currency_other_than_the_exposure_costs_hfx(self) -> None:
        fixture = make(ns_inputs(master_netting_agreement_flag=False),
                       (cash(1_000_000.0), [cash(1_000_000.0 * 1.16, "USD")]))
        res, _ = results(fixture)
        hfx = 0.08 * SQRT_HALF
        self.assertTrue(math.isclose(res["fx_term"], 1_000_000.0 * hfx, rel_tol=1e-13))
        self.assertTrue(math.isclose(res["e_star"], 1_000_000.0 * hfx, rel_tol=1e-9))

    def test_the_holding_period_follows_the_flags_and_the_product(self) -> None:
        def holding(**flags: Any) -> Any:
            product = flags.pop("product", "reverse_repo")
            res, _ = results(make(ns_inputs(**flags), (cash(100.0), [cash(90.0)]), product=product))
            return res["holding_bd"]

        self.assertEqual(holding(), 5)
        self.assertEqual(holding(product="margin_lending"), 10)
        self.assertEqual(holding(large_or_illiquid_flag=True), 20)
        self.assertEqual(holding(margin_disputes_flag=True), 10)
        self.assertEqual(holding(large_or_illiquid_flag=True, margin_disputes_flag=True), 40)
        self.assertEqual(holding(large_or_illiquid_flag=True, product="margin_lending"), 20)
        self.assertEqual(holding(holding_period_override_business_days=3), 5)  # only lengthens
        self.assertEqual(holding(holding_period_override_business_days=30), 30)

    def test_the_haircut_scales_with_remargining_and_the_holding_period(self) -> None:
        bonds = (cash(1_000_000.0), [bond(1_000_000.0, "A")])
        base, _ = results(make(ns_inputs(), bonds))
        slow, _ = results(make(ns_inputs(remargin_frequency_business_days=3), bonds))
        large, _ = results(make(ns_inputs(large_or_illiquid_flag=True), bonds))
        self.assertTrue(math.isclose(slow["net"] / base["net"], math.sqrt(7 / 5), rel_tol=1e-12))
        self.assertTrue(math.isclose(large["net"] / base["net"], math.sqrt(20 / 5), rel_tol=1e-12))

    def test_the_zero_haircut_declaration_removes_every_haircut(self) -> None:
        bonds = (cash(60_000_000.0), [bond(59_700_000.0, "A")])
        res, _ = results(make(ns_inputs(zero_haircut_conditions_flag=True), bonds))
        self.assertEqual((res["net"], res["gross"], res["fx_term"]), (0.0, 0.0, 0))
        self.assertEqual(res["e_star"], 300_000.0)
        off, _ = results(make(ns_inputs(), bonds))
        self.assertGreater(off["e_star"], 300_000.0)

    def test_a_table_row_limited_to_another_regime_is_not_used(self) -> None:
        # #141 item 7: the Regimes column of the haircut and risk-weight tables. The bond of the
        # test, 3.88 years from the reporting date, takes the row DEBT_SOV_CQS1_3TO5 (2%).
        fixture = make(ns_inputs(), (cash(1_000_000.0), [bond(1_000_000.0, "A")]))
        base, _ = results(fixture)
        key = "DEBT_SOV_CQS1_3TO5"
        self.assertEqual({r[0]: r[6] for r in TABLES["haircuts"]}[key], "BOTH")
        other = copy.deepcopy(TABLES)
        for row in other["haircuts"]:
            if row[0] == key:
                row[6] = "BCBS"
        res, _ = REF.fixture_results(fixture, MAPPING, BASE, other)
        # without its row the bond is not eligible: not recognised, so no collateral, no haircut
        self.assertEqual(res["NS"]["sum_c"], 0.0)
        self.assertGreater(res["NS"]["e_star"], base["e_star"])
        crr = copy.deepcopy(TABLES)
        for row in crr["haircuts"]:
            if row[0] == key:
                row[6] = "CRR"
        same, _ = REF.fixture_results(fixture, MAPPING, BASE, crr)
        self.assertEqual(same["NS"], base)
        # the same for the risk-weight table: a row of another regime leaves the netting set INVALID
        # (three months from 2026-09-15 reach 2026-12-15, so the netting set takes the short-term row)
        weights = copy.deepcopy(TABLES)
        for row in weights["risk_weights"]:
            if row[0] == "INST_ST_CQS1":
                row[4] = "BCBS"
        invalid, _ = REF.fixture_results(fixture, MAPPING, BASE, weights)
        self.assertEqual(invalid["NS"]["status"], "INVALID: 1 input error(s)")

    def test_the_risk_weight_figures_follow_e_star(self) -> None:
        res, _ = results(make(ns_inputs(), (cash(100.0), [cash(90.0)])))
        self.assertEqual(res["e_star"], 10.0)
        self.assertEqual(res["rwa"], 10.0 * res["rw"])
        self.assertEqual(res["own_funds"], 10.0 * res["rw"] * 0.08)


class RefusalTests(unittest.TestCase):
    def test_a_reporting_date_before_2025_stops_the_run(self) -> None:
        fixture = make(ns_inputs(), (cash(100.0), [cash(90.0)]), date="2024-12-31")
        res, detail = REF.fixture_results(fixture, MAPPING, BASE, TABLES)
        self.assertEqual(res, {"NS": {"status": "STOPPED"}})
        self.assertEqual(detail, {})
        fixture["valuation_date"] = "2025-01-01"
        self.assertEqual(results(fixture)[0]["status"], "VALID")

    def test_bcbs_and_qccp_netting_sets_are_invalid_with_no_figure(self) -> None:
        for inputs in (ns_inputs(regime_code="BCBS"), ns_inputs(counterparty_class_code="QCCP")):
            res, detail = results(make(inputs, (cash(100.0), [cash(90.0)])))
            self.assertEqual(res["status"], "INVALID: 1 input error(s)")
            self.assertNotIn("e_star", res)
            self.assertEqual(detail, {})

    def test_an_unsupported_asset_code_makes_the_netting_set_incomplete(self) -> None:
        res, _ = results(make(ns_inputs(), (cash(100.0), [{
            "asset_code": "BOND", "issue_id": "X", "market_value_amount": 90.0,
            "currency_code": "EUR"}])))
        self.assertEqual(res["status"], "INCOMPLETE: 1 of 1 transaction(s) rejected")
        self.assertNotIn("e_star", res)


class ExpectedFileTests(unittest.TestCase):
    def document(self, fixture: dict[str, Any]) -> dict[str, Any]:
        document: dict[str, Any] = REF.expected_document(fixture, MAPPING, BASE, TABLES)
        return document

    def outputs(self, fixture: dict[str, Any]) -> dict[tuple[str, str | None], dict[str, Any]]:
        return {(o["quantity"], o["transaction"]): o for o in self.document(fixture)["outputs"]}

    def test_a_netted_set_has_the_documented_outputs(self) -> None:
        outputs = self.outputs(make(ns_inputs(), (cash(100.0), [bond(90.0, "A")])))
        self.assertEqual({q for q, _ in outputs}, {
            "netting_set_status", "holding_period_business_days", "exposure_sum_amount",
            "collateral_sum_amount", "net_exposure_amount", "gross_exposure_amount", "issue_count",
            "systematic_term_amount", "idiosyncratic_term_amount", "fx_term_amount",
            "fully_adjusted_exposure_amount", "illustrative_risk_weight_rate",
            "illustrative_risk_weighted_amount", "illustrative_own_funds_amount"})
        self.assertEqual(outputs[("fully_adjusted_exposure_amount", None)]["rule"], "CRR.220.3")
        self.assertEqual(outputs[("fully_adjusted_exposure_amount", None)]["unit"], "EUR")

    def test_a_set_without_netting_has_transaction_outputs_and_no_net_figures(self) -> None:
        outputs = self.outputs(make(ns_inputs(master_netting_agreement_flag=False),
                                    (cash(100.0), [cash(150.0)]), (cash(100.0), [cash(60.0)])))
        names = {q for q, _ in outputs}
        self.assertNotIn("net_exposure_amount", names)
        self.assertNotIn("issue_count", names)
        self.assertEqual(outputs[("transaction_fully_adjusted_exposure_amount", "T1")]["value"], 0.0)
        self.assertEqual(outputs[("transaction_fully_adjusted_exposure_amount", "T2")]["value"],
                         40.0)
        self.assertEqual(outputs[("fully_adjusted_exposure_amount", None)]["rule"], "CRR.223.5")
        self.assertEqual(outputs[("fx_term_amount", None)]["rule"], "CRR.223.1")

    def test_the_holding_period_rule_follows_article_285(self) -> None:
        def rule(**flags: Any) -> Any:
            out = self.outputs(make(ns_inputs(**flags), (cash(100.0), [cash(90.0)])))
            return out[("holding_period_business_days", None)]["rule"]

        self.assertEqual(rule(), "CRR.224.2")
        self.assertEqual(rule(large_or_illiquid_flag=True), "CRR.285.3")
        self.assertEqual(rule(margin_disputes_flag=True), "CRR.285.4")
        self.assertEqual(rule(large_or_illiquid_flag=True, margin_disputes_flag=True), "CRR.285.4")

    def test_the_zero_haircut_declaration_takes_article_227_for_the_haircut_figures(self) -> None:
        def rules(**flags: Any) -> dict[str, Any]:
            out = self.outputs(make(ns_inputs(**flags), (cash(100.0), [bond(90.0, "A")])))
            return {q: o["rule"] for (q, _), o in out.items()}

        declared = rules(zero_haircut_conditions_flag=True)
        for quantity in ("net_exposure_amount", "gross_exposure_amount", "fx_term_amount"):
            self.assertEqual(declared[quantity], "CRR.227", quantity)
        self.assertEqual(declared["fully_adjusted_exposure_amount"], "CRR.220.3")
        plain = rules()
        self.assertEqual((plain["net_exposure_amount"], plain["gross_exposure_amount"],
                          plain["fx_term_amount"]), ("CRR.226", "CRR.226", "CRR.220.3"))
        outputs = self.outputs(make(ns_inputs(zero_haircut_conditions_flag=True),
                                    (cash(100.0), [bond(90.0, "A")])))
        self.assertIn("Art. 227", outputs[("net_exposure_amount", None)]["reference"]["derivation"])

    def test_units_tolerances_and_provenance(self) -> None:
        outputs = self.outputs(make(ns_inputs(), (cash(100.0), [bond(90.0, "A")])))
        amount = outputs[("fully_adjusted_exposure_amount", None)]
        self.assertEqual(amount["tolerance"], {"absolute": 1e-6, "relative": 1e-9})
        rate = outputs[("illustrative_risk_weight_rate", None)]
        self.assertEqual((rate["unit"], rate["tolerance"], rate["rule"]),
                         ("1", {"absolute": 1e-9, "relative": 1e-9}, None))
        days = outputs[("holding_period_business_days", None)]
        self.assertEqual(days["unit"], "business_days")
        status = outputs[("netting_set_status", None)]
        self.assertEqual(status["text"], "VALID")
        self.assertNotIn("tolerance", status)
        for output in outputs.values():
            reference = output["reference"]
            self.assertEqual(reference["class"], "illustrative")
            self.assertEqual(reference["script"], "tests/derivations/sft_reference.py")
            self.assertTrue((ROOT / reference["script"]).is_file())
            self.assertIsNone(reference["source"])
            self.assertIn("illustrative", reference["derivation"])
        # the supported and the illustrative figures are told apart by their names (D7)
        illustrative = {q for q, _ in outputs if q.startswith("illustrative_")}
        self.assertEqual(illustrative, {"illustrative_risk_weight_rate",
                                        "illustrative_risk_weighted_amount",
                                        "illustrative_own_funds_amount"})

    def test_a_refusal_has_a_status_and_nothing_else(self) -> None:
        for fixture, text in (
                (make(ns_inputs(regime_code="BCBS"), (cash(1.0), [cash(1.0)])),
                 "INVALID: 1 input error(s)"),
                (make(ns_inputs(), (cash(1.0), [cash(1.0)]), date="2024-12-31"), "STOPPED")):
            outputs = self.outputs(fixture)
            self.assertEqual(list(outputs), [("netting_set_status", None)])
            self.assertEqual(outputs[("netting_set_status", None)]["text"], text)

    def test_the_text_is_deterministic_and_ends_with_a_newline(self) -> None:
        fixture = make(ns_inputs(), (cash(100.0), [bond(90.0, "A")]))
        first = REF.render(self.document(fixture))
        self.assertEqual(first, REF.render(self.document(copy.deepcopy(fixture))))
        self.assertTrue(first.endswith("}\n"))
        self.assertNotIn("-0.0", first)
        self.assertNotIn("NaN", first)
        json.loads(first)

    def test_the_repository_expected_files_are_what_the_reference_writes(self) -> None:
        self.assertEqual(REF.check_expected(MAPPING, BASE, TABLES), [])

    def test_no_expected_value_comes_from_the_workbook(self) -> None:
        # the reference reads fixtures, the key tables and its own data files only
        source = (ROOT / "tests/derivations/sft_reference.py").read_text("utf-8")
        for word in ("lo_regression", "run_fixtures", "uno", "openpyxl", "test-results", ".xlsx"):
            self.assertNotIn(word, source.replace("tests/derivations", ""), word)


class CheckAndWriteTests(unittest.TestCase):
    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        root = Path(directory.name)
        (root / "fixtures").mkdir()
        (root / "expected").mkdir()
        fixture = make(ns_inputs(), (cash(100.0), [bond(90.0, "A")]))
        fixture["id"] = "illustrative-unit"
        (root / "fixtures/illustrative-unit.json").write_text(json.dumps(fixture), "utf-8")
        patches = [mock.patch.object(REF, "FIXTURE_DIR", root / "fixtures"),
                   mock.patch.object(REF, "EXPECTED_DIR", root / "expected"),
                   mock.patch.object(REF, "ROOT", root)]
        for patch in patches:
            patch.start()
            self.addCleanup(patch.stop)
        self.root = root

    def check(self) -> list[str]:
        problems: list[str] = REF.check_expected(MAPPING, BASE, TABLES)
        return problems

    def test_write_then_check_passes_and_a_stale_file_is_found(self) -> None:
        self.assertEqual(len(self.check()), 1)
        self.assertIn("missing", self.check()[0])
        with contextlib.redirect_stdout(io.StringIO()):
            REF.write_expected(MAPPING, BASE, TABLES)
        self.assertEqual(self.check(), [])
        path = self.root / "expected/illustrative-unit.crr.json"
        path.write_text(path.read_text("utf-8").replace('"VALID"', '"INVALID"'), "utf-8")
        self.assertIn("differs from the reference", self.check()[0])

    def test_an_expected_file_without_a_fixture_is_found(self) -> None:
        with contextlib.redirect_stdout(io.StringIO()):
            REF.write_expected(MAPPING, BASE, TABLES)
        (self.root / "expected/illustrative-orphan.crr.json").write_text("{}", "utf-8")
        self.assertEqual(self.check(), ["expected/illustrative-orphan.crr.json: no fixture"])

    def test_the_command_line_check_exits_with_the_result(self) -> None:
        args = mock.Mock(fixtures=False, write_expected=False, check=True)
        with mock.patch.object(REF.fixture_keys, "load_mapping", return_value=MAPPING), \
                mock.patch.object(REF, "load_reference_data", return_value=(BASE, TABLES)):
            with contextlib.redirect_stdout(io.StringIO()) as out:
                self.assertEqual(REF.fixture_mode(args), 1)
            self.assertIn("fixture-expected: FAIL", out.getvalue())
            with contextlib.redirect_stdout(io.StringIO()) as out:
                REF.write_expected(MAPPING, BASE, TABLES)
                self.assertEqual(REF.fixture_mode(args), 0)
            self.assertIn("fixture-expected: PASS (1 fixture(s)", out.getvalue())


if __name__ == "__main__":
    unittest.main()
