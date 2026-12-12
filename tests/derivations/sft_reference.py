"""Independent reference implementation of the K-SFTs calculation.

Computes, for every netting set of a fixture, the fully adjusted exposure
value E* of securities financing transactions under the financial collateral
comprehensive method with supervisory haircuts, the risk weight, the
risk-weighted exposure amount and the own funds requirement, following the
specification in docs/methodology/PROTOTYPE.md:

  single transaction (no eligible master netting agreement)
      E* = max(0, sum_i E_i (1 + H_i) - sum_j C_j (1 - H_j - Hfx_j))
                                    [CRE22.46; CRR Art. 223(2), (3), (5)]
  netting set under an eligible master netting agreement
      E* = max(0, sum E - sum C + 0.4 net + 0.6 gross / sqrt(N)
                  + sum_k |E_k^fx| Hfx)       [CRE22.65; CRR Art. 220(3)]
  haircut scaling   H = H10 sqrt((N_R + T_M - 1) / 10)
                                            [CRE22.59; CRR Art. 226]
  RWA = E* x RW;  own funds requirement = 8% x RWA (both illustrative)

The support matrix (docs/methodology/SUPPORT_MATRIX.md) refuses, as the engine
does: a reporting date before 2025-01-01 or a Params regime other than CRR
stops the run; a netting set in the BCBS regime or of class QCCP is INVALID.

The VBA engine and this module are written from the same specification but
share no code; tests/derivations/prototype/demo-portfolio.expected.json is generated from this module and the
TestCatalogue sheet compares the workbook with it.

Fixture mode computes the same figures for the numerical fixtures of
tests/fixtures/ and writes them, with their provenance, as the expected
results of tests/expected/ (docs/methodology/TEST_CASES.md). Expected values
come only from this module, never from a run of the VBA engine.

Usage:
  python tests/derivations/sft_reference.py                   # print a summary of the demo portfolio
  python tests/derivations/sft_reference.py --write           # write tests/derivations/prototype/demo-portfolio.expected.json
  python tests/derivations/sft_reference.py --fixtures        # print the result of every fixture
  python tests/derivations/sft_reference.py --write-expected  # write tests/expected/<case>.crr.json
  python tests/derivations/sft_reference.py --check           # fail if an expected file differs from the reference
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import math
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "tools"))
import fixture_keys  # noqa: E402  (the key mapping of TEST_CASES.md; it holds no formula)
REPO_STYLE = {"REPO", "REVREPO", "SECLEND", "SECBORROW"}
CAPITAL_MARKET = {"MARGINLEND"}
TYPES = REPO_STYLE | CAPITAL_MARKET
ASSETS = {"CASH", "DEBT", "EQUITY", "GOLD", "FUND", "OTHER"}
CLASSES = {"SOV", "INST", "CORP"}
REGIME = "CRR"                      # the only supported regime (D1)
FIRST_AS_OF = dt.date(2025, 1, 1)   # earliest supported reporting date (D2)


def date(text):
    if text in ("", None):
        return None
    return dt.date.fromisoformat(text)


def yes(text):
    return str(text).strip().upper() in ("Y", "YES", "TRUE", "1")


def add_months(day: dt.date, months: int) -> dt.date:
    """VBA DateAdd("m") semantics: same day, clipped to the month's end."""
    month = day.month - 1 + months
    year = day.year + month // 12
    month = month % 12 + 1
    for d in range(day.day, 27, -1):
        try:
            return dt.date(year, month, d)
        except ValueError:
            continue
    return dt.date(year, month, day.day)


def maturity_band(years: float) -> str:
    if years <= 1:
        return "LE1"
    if years <= 3:
        return "1TO3"
    if years <= 5:
        return "3TO5"
    if years <= 10:
        return "5TO10"
    return "GT10"


def haircut_key(leg, as_of, days_per_year):
    """Return (key, residual maturity years or None, note) of a leg."""
    asset = leg["asset"]
    if asset == "CASH":
        return "CASH", None, ""
    if asset == "GOLD":
        return "GOLD", None, ""
    if asset == "EQUITY":
        listing = str(leg["listing"]).upper()
        if listing == "MAIN":
            return "EQUITY_MAIN", None, ""
        if listing == "LISTED":
            return "EQUITY_LISTED", None, ""
        return "", None, "equity not listed"
    if asset == "DEBT":
        mat = date(leg["sec_maturity"])
        years = (mat - as_of).days / days_per_year
        issuer = leg["issuer"]
        cat = {"SOV": "SOV", "INST": "OTH", "CORP": "OTH", "SEC": "SEC"}[issuer]
        cqs = leg["cqs"]
        note = ""
        if cqs in ("", None):
            if issuer == "INST":
                band = "CQS23"
                note = "unrated institution debt treated as CQS 2-3"
            else:
                return "", years, "unrated debt"
        else:
            cqs = int(cqs)
            band = {1: "CQS1", 2: "CQS23", 3: "CQS23", 4: "CQS4"}.get(cqs, "CQS56")
        if band == "CQS4":
            return f"DEBT_{cat}_CQS4_ALL", years, note
        return f"DEBT_{cat}_{band}_{maturity_band(years)}", years, note
    return "", None, "asset type not eligible"


def holding_period(types, ns, p):
    base = max(p["HoldingRepoBD"] if t in REPO_STYLE else p["HoldingCapitalMarketBD"] for t in types)
    if yes(ns["large"]):
        base = max(base, p["HoldingLargeBD"])
    if ns["holding_override"] not in ("", None):
        base = max(base, float(ns["holding_override"]))
    if yes(ns["disputes"]):
        base *= 2
    return base


def risk_weight_key(ns, short_term):
    cls = ns["class"]
    cqs = ns["cqs"]
    if cls == "SOV":
        return f"SOV_CQS{int(cqs)}" if cqs not in ("", None) else "SOV_UNRATED"
    if cls == "CORP":
        return f"CORP_CQS{int(cqs)}" if cqs not in ("", None) else "CORP_UNRATED"
    st = "ST_" if short_term else ""
    if cqs not in ("", None):
        return f"INST_{st}CQS{int(cqs)}"
    return f"INST_{st}SCRA_{ns['scra']}"


class RunStopped(ValueError):
    """The run stops: the engine refuses the reporting date or the Params regime."""


def calculate(fixture, tables, detail=None):
    """Results per netting set; `detail`, when given, receives the E* of each transaction of the
    netting sets calculated without netting (detail[netting set id][transaction id])."""
    p = fixture["params"]
    as_of = date(p["AsOfDate"])
    if as_of < FIRST_AS_OF or p["Regime"] != REGIME:
        raise RunStopped("the run stops: reporting date before 2025-01-01 or a regime other than CRR")
    dpy = p["DaysPerYear"]
    fx = fixture["fx"]
    results = {}
    legs_by_ns = {}
    for leg in fixture["legs"]:
        legs_by_ns.setdefault(leg["ns"], []).append(leg)
    for ns in fixture["netting_sets"]:
        regime = ns["regime"] or p["Regime"]
        # refusals of the support matrix; as the engine, a refused regime
        # override falls back to the Params regime, and INVALID comes first
        errors = (regime != REGIME) + (ns["class"] not in CLASSES)
        if errors:
            results[ns["id"]] = {"regime": p["Regime"], "status": f"INVALID: {errors} input error(s)"}
            continue
        # a table row applies when its Regimes column is BOTH or this regime
        hc = {r[0]: r[5] for r in tables["haircuts"] if r[6] in ("BOTH", regime)}
        rw = {r[0]: r[3] for r in tables["risk_weights"] if r[4] in ("BOTH", regime)}
        legs = legs_by_ns.get(ns["id"], [])
        res = {"regime": regime, "status": "VALID"}
        if not legs:
            res["status"] = "NO TRANSACTIONS"
            results[ns["id"]] = res
            continue
        # group legs into transactions and reject invalid ones
        txs = {}
        for leg in legs:
            txs.setdefault(leg["tx"], []).append(leg)
        rejected = [t for t, ls in txs.items() if any(lg["asset"] not in ASSETS or lg["type"] not in TYPES for lg in ls)]
        if rejected:
            res["status"] = f"INCOMPLETE: {len(rejected)} of {len(txs)} transaction(s) rejected"
            results[ns["id"]] = res
            continue
        settle = ns["settlement_ccy"] or p["ReportingCcy"]
        nr = float(ns["remargin_bd"]) if ns["remargin_bd"] not in ("", None) else 1.0
        zero = yes(ns["zero_haircut"])
        mna = yes(ns["mna"])

        def leg_view(leg, t_m):
            key, years, _ = haircut_key(leg, as_of, dpy)
            # fx: units of the currency per 1 unit of the reporting currency, as the market quotes it;
            # an amount in the reporting currency is kept as it is (rate 1)
            rate = fx[leg["ccy"]]
            value = leg["mv"] if rate == 1 else leg["mv"] / rate
            scale = math.sqrt((nr + t_m - 1) / p["HaircutBaseBD"])
            if leg["asset"] == "FUND":
                h10, eligible = float(leg["fund_h"]), True
            elif key in hc:
                h10, eligible = hc[key], True
            else:
                h10, eligible = p["NonEligibleHaircut"], False
            h = 0.0 if zero else h10 * scale
            hfx = 0.0 if zero else p["FXHaircut"] * scale
            recognised = eligible or leg["side"] == "LENT"
            return dict(value=value, h=h, hfx=hfx, recognised=recognised, sign=1 if leg["side"] == "LENT" else -1)

        short_term = all(
            lg["maturity"] and add_months(date(lg["start"]), 3) >= date(lg["maturity"])
            for ls in txs.values() for lg in ls)

        if mna:
            t_m = holding_period({lg["type"] for lg in legs}, ns, p)
            views = [(lg, leg_view(lg, t_m)) for lg in legs]
            views = [(lg, v) for lg, v in views if v["recognised"]]
            sum_e = sum(v["value"] for lg, v in views if v["sign"] > 0)
            sum_c = sum(v["value"] for lg, v in views if v["sign"] < 0)
            issues = {}
            ccys = {}
            for lg, v in views:
                ccys[lg["ccy"]] = ccys.get(lg["ccy"], 0.0) + v["sign"] * v["value"]
                if lg["asset"] == "CASH":
                    continue
                e = issues.setdefault(lg["issue"].upper(), {"es": 0.0, "h": v["h"]})
                e["es"] += v["sign"] * v["value"]
            net = abs(sum(i["es"] * i["h"] for i in issues.values()))
            gross = sum(abs(i["es"]) * i["h"] for i in issues.values())
            largest = max([abs(i["es"]) for i in issues.values()] or [0.0])
            n = sum(1 for i in issues.values()
                    if abs(i["es"]) > 0 and abs(i["es"]) >= p["IssueCountThreshold"] * largest)
            hfx = 0.0 if zero else p["FXHaircut"] * math.sqrt((nr + t_m - 1) / p["HaircutBaseBD"])
            fx_term = sum(abs(v) * hfx for k, v in ccys.items() if k != settle)
            sys_term = p["NetWeight"] * net
            idio_term = p["GrossWeight"] * gross / math.sqrt(n) if n > 0 else 0.0
            e_star = max(0.0, sum_e - sum_c + sys_term + idio_term + fx_term)
            res.update(holding_bd=t_m, sum_e=sum_e, sum_c=sum_c, net=net, gross=gross, n=n,
                       systematic=sys_term, idiosyncratic=idio_term, fx_term=fx_term)
        else:
            e_star = 0.0
            sum_e = sum_c = fx_term = 0.0
            t_max = 0.0
            for t, ls in txs.items():
                t_m = holding_period({ls[0]["type"]}, ns, p)
                t_max = max(t_max, t_m)
                views = [(lg, leg_view(lg, t_m)) for lg in ls]
                exp_ccy = {lg["ccy"] for lg, v in views if v["sign"] > 0}
                assert len(exp_ccy) == 1
                exp_ccy = exp_ccy.pop()
                ev = sum(v["value"] * (1 + v["h"]) for lg, v in views if v["sign"] > 0 and v["recognised"])
                cv = 0.0
                for lg, v in views:
                    if v["sign"] < 0 and v["recognised"]:
                        h_fx = v["hfx"] if lg["ccy"] != exp_ccy else 0.0
                        cv += v["value"] * (1 - v["h"] - h_fx)
                        fx_term += v["value"] * h_fx
                        sum_c += v["value"]
                sum_e += sum(v["value"] for lg, v in views if v["sign"] > 0 and v["recognised"])
                e_star += max(0.0, ev - cv)
                if detail is not None:
                    detail.setdefault(ns["id"], {})[t] = max(0.0, ev - cv)
            res.update(holding_bd=t_max, sum_e=sum_e, sum_c=sum_c, fx_term=fx_term)
        key = risk_weight_key(ns, short_term)
        if ns["rw_override"] in ("", None) and key not in rw:
            # as the engine, an INVALID netting set keeps no figures
            results[ns["id"]] = {"regime": regime, "status": "INVALID: 1 input error(s)"}
            if detail is not None:
                detail.pop(ns["id"], None)
            continue
        weight = float(ns["rw_override"]) if ns["rw_override"] not in ("", None) else rw[key]
        res.update(e_star=e_star, rw_key=key, rw=weight, rwa=e_star * weight,
                   own_funds=e_star * weight * p["CapitalRatio"])
        results[ns["id"]] = res
    return results




# ---------------------------------------------------------------------------
# Fixture mode: tests/fixtures/<case>.json -> tests/expected/<case>.crr.json
#
# A fixture is read through the key mapping of docs/methodology/TEST_CASES.md
# (tools/fixture_keys.py), turned into the portfolio shape that calculate()
# reads, and every quantity of the output table of that document is written
# with its rule, unit, tolerance and provenance. The expected values come only
# from this module: never from the VBA engine, never from a LibreOffice or
# Excel run.
# ---------------------------------------------------------------------------

SCRIPT = "tests/derivations/sft_reference.py"
DERIVED_BY = "Daniele Penza"
EXPECTED_DATE = "2026-12-01"
FIXTURE_DIR = ROOT / "tests/fixtures"
EXPECTED_DIR = ROOT / "tests/expected"
PARAMS_FILE = "tests/derivations/prototype/demo-portfolio.json"
TABLES_FILE = "tests/derivations/prototype/regulatory-tables.json"
# TEST_CASES.md, Tolerance: full precision for an independent or illustrative value
TOLERANCE_AMOUNT = {"absolute": 1e-6, "relative": 1e-9}
TOLERANCE_RATE = {"absolute": 1e-9, "relative": 1e-9}

HOW = {
    "netting_set_status": "Status of the netting set under SUPPORT_MATRIX.md: {reason}.",
    "holding_period_business_days": "Holding period T_M = max(5 BD repo-style, 10 BD margin lending, "
        "20 BD when the large or illiquid flag is set, the override), doubled when the disputes flag is "
        "set; the maximum over the transactions when no netting applies (CRR Art. 224(2), 285(3) and (4)).",
    "exposure_sum_amount": "Sum E of the recognised values lent, converted into the calculation currency.",
    "collateral_sum_amount": "Sum C of the recognised values received, converted into the calculation "
        "currency.",
    "net_exposure_amount": "Net exposure |sum over issues of E_s x H_s|, the haircut scaled by sqrt((N_R + "
        "T_M - 1) / 10) (CRR Art. 220(3), 226).",
    "gross_exposure_amount": "Gross exposure, the sum over issues of |E_s| x H_s (CRR Art. 220(3)).",
    "issue_count": "N, the number of issues with |E_s| of at least 10% of the largest (CRR Art. 220(3)).",
    "systematic_term_amount": "0.4 x net exposure (CRR Art. 220(3)).",
    "idiosyncratic_term_amount": "0.6 x gross exposure / sqrt(N) (CRR Art. 220(3)).",
    "fx_term_amount": "Currency-mismatch term (CRR Art. 220(3), 223(1)).",
    "fully_adjusted_exposure_amount": "Fully adjusted exposure value E* (CRR Art. 220(3), 223(5)).",
    "transaction_fully_adjusted_exposure_amount": "E* of the transaction = max(0, E x (1 + He) - C x "
        "(1 - Hc - Hfx)), floored at 0 before the transactions are summed (CRR Art. 223(2), (3), (5)).",
    "illustrative_risk_weight_rate": "Illustrative per D7 (SUPPORT_MATRIX.md): risk weight {key} of "
        "tests/derivations/prototype/regulatory-tables.json, not traced to a registered text.",
    "illustrative_risk_weighted_amount": "Illustrative per D7 (SUPPORT_MATRIX.md): E* x the illustrative "
        "risk weight.",
    "illustrative_own_funds_amount": "Illustrative per D7 (SUPPORT_MATRIX.md): 8% x the illustrative "
        "risk-weighted amount.",
}
HOW_NETTED = {
    "fx_term_amount": "Sum over the currencies other than the settlement currency of |E_k^fx| x Hfx, "
        "the net position per currency (CRR Art. 220(3)).",
    "fully_adjusted_exposure_amount": "E* = max(0, sum E - sum C + 0.4 net + 0.6 gross / sqrt(N) + FX "
        "term) (CRR Art. 220(3)).",
}
HOW_SINGLE = {
    "fx_term_amount": "Sum of the values received in a currency other than that of the exposure x Hfx "
        "(CRR Art. 223(1), 224 Table 4).",
    "fully_adjusted_exposure_amount": "E* = sum over the transactions of max(0, E x (1 + He) - C x "
        "(1 - Hc - Hfx)) (CRR Art. 223(2), (3), (5)).",
}


def load_reference_data():
    """The parameter set and tables of the prototype, which the template carries too."""
    base = json.loads((ROOT / PARAMS_FILE).read_text())["params"]
    tables = json.loads((ROOT / TABLES_FILE).read_text())
    return base, tables


def fixture_results(fixture, mapping, base, tables):
    """(results per netting set, E* per transaction) of a fixture, as calculate() computes them."""
    inputs = fixture_keys.prototype_inputs(fixture, mapping)
    params = {**base, **inputs.params, "Regime": REGIME}
    portfolio = {"params": params, "fx": inputs.fx, "netting_sets": inputs.netting_sets,
                 "legs": inputs.legs}
    detail = {}
    try:
        return calculate(portfolio, tables, detail), detail
    except RunStopped:
        return {n["id"]: {"status": "STOPPED"} for n in inputs.netting_sets}, {}


def status_reason(status, netting_set):
    """Why a netting set has its status, in a few words, for the derivation text."""
    inputs = netting_set.get("inputs") or {}
    if status == "STOPPED":
        return "the run stops: a reporting date before 2025-01-01 is refused (D2)"
    if status.startswith("INVALID"):
        if inputs.get("regime_code") not in (None, REGIME):
            return "a netting set in the BCBS regime is refused (D1)"
        if inputs.get("counterparty_class_code") not in CLASSES:
            return "the counterparty class QCCP is refused: exposures to CCPs are out of scope (D3, D5)"
        return "an input is refused"
    if status.startswith("INCOMPLETE"):
        return ("a transaction with an asset or transaction code outside the support matrix is "
                "rejected and the exposure of the netting set is withheld (D4, D6)")
    if status == "NO TRANSACTIONS":
        return "the netting set has no transaction"
    return "the netting set is calculated"


def holding_rule(inputs, default):
    """The rule that sets the holding period: Art. 285(4) after disputes, 285(3) for a large set."""
    if inputs.get("margin_disputes_flag"):
        return "CRR.285.4"
    if inputs.get("large_or_illiquid_flag"):
        return "CRR.285.3"
    return default


ZERO_HAIRCUT_QUANTITIES = {"net_exposure_amount", "gross_exposure_amount", "fx_term_amount"}


def zero_haircut_rule(inputs, quantity, default):
    """Art. 227 sets the haircuts of a declared netting set to 0, so it governs the figures they drive."""
    if inputs.get("zero_haircut_conditions_flag") and quantity.quantity in ZERO_HAIRCUT_QUANTITIES:
        return "CRR.227"
    return default


def derivation(quantity, fixture, netting_set, res, netted):
    name = quantity.quantity
    text = (HOW_NETTED if netted else HOW_SINGLE).get(name) or HOW[name]
    text = text.format(reason=status_reason(res["status"], netting_set), key=res.get("rw_key"))
    if zero_haircut_rule(netting_set.get("inputs") or {}, quantity, None):
        text += " The 0% haircut conditions are declared (CRR Art. 227), so every haircut is 0."
    rounding = "" if quantity.unit == "text" else " and no intermediate rounding"
    return (f"{text} Computed by {SCRIPT} from the fixture {fixture['id']} with the parameters of "
            f"{PARAMS_FILE}{rounding}; illustrative, not a validation figure.")


def expected_output(quantity, fixture, netting_set, res, value, tx=None, netted=False):
    inputs = netting_set.get("inputs") or {}
    rule = quantity.rule_netted if netted else quantity.rule_single
    if quantity.quantity == "holding_period_business_days":
        rule = holding_rule(inputs, rule)
    rule = zero_haircut_rule(inputs, quantity, rule)
    out = {"quantity": quantity.quantity, "netting_set": netting_set["id"], "transaction": tx,
           "rule": rule}
    if quantity.unit == "text":
        out["text"] = value
    else:
        unit = fixture["calculation_currency_code"] if quantity.unit == "currency" else quantity.unit
        out.update(value=value, unit=unit, tolerance=dict(
            TOLERANCE_AMOUNT if quantity.unit == "currency" else TOLERANCE_RATE))
    out["reference"] = {
        "class": "illustrative", "source": None, "locator": None,
        "derivation": derivation(quantity, fixture, netting_set, res, netted),
        "script": SCRIPT, "derived_by": DERIVED_BY, "reviewed_by": None, "date": EXPECTED_DATE}
    return out


def expected_document(fixture, mapping, base, tables):
    results, detail = fixture_results(fixture, mapping, base, tables)
    outputs = []
    for netting_set in fixture["netting_sets"]:
        res = results[netting_set["id"]]
        netted = bool((netting_set.get("inputs") or {}).get("master_netting_agreement_flag"))
        for quantity in mapping.quantities:
            if quantity.source == "Results" and quantity.field in res:
                outputs.append(expected_output(quantity, fixture, netting_set, res,
                                               res[quantity.field], netted=netted))
            elif quantity.source == "Positions":
                for tx, value in detail.get(netting_set["id"], {}).items():
                    outputs.append(expected_output(quantity, fixture, netting_set, res, value, tx,
                                                   netted))
    return {"schema_version": 1, "kind": "sft-expected", "fixture": fixture["id"], "regime": "CRR",
            "outputs": outputs}


def render(document):
    return json.dumps(document, indent=2, ensure_ascii=False) + "\n"


def fixture_files():
    return sorted(FIXTURE_DIR.glob("*.json"))


def expected_path(fixture_id):
    return EXPECTED_DIR / f"{fixture_id}.crr.json"


def generated(mapping, base, tables):
    """{fixture id: (fixture, expected-file text)} for every fixture, in file order."""
    found = {}
    for path in fixture_files():
        fixture = json.loads(path.read_text())
        found[fixture["id"]] = (fixture, render(expected_document(fixture, mapping, base, tables)))
    return found


def fixtures_summary(mapping, base, tables):
    for fixture_id, (fixture, _) in generated(mapping, base, tables).items():
        results, _ = fixture_results(fixture, mapping, base, tables)
        for ns_id, res in results.items():
            figure = f"E*={res['e_star']:>16,.2f}" if "e_star" in res else " " * 19
            print(f"{fixture_id:46s} {ns_id:16s} {figure} {res['status']}")


def check_expected(mapping, base, tables):
    """Problems: an expected file that is not what the reference writes now, or has no fixture."""
    problems = []
    known = generated(mapping, base, tables)
    for fixture_id, (_, text) in known.items():
        path = expected_path(fixture_id)
        if not path.is_file():
            problems.append(f"{path.relative_to(ROOT)}: missing; run --write-expected")
        elif path.read_text(encoding="utf-8") != text:
            problems.append(f"{path.relative_to(ROOT)}: differs from the reference; run "
                            "--write-expected and review the change")
    for path in sorted(EXPECTED_DIR.glob("*.crr.json")):
        if path.name.removesuffix(".crr.json") not in known:
            problems.append(f"{path.relative_to(ROOT)}: no fixture")
    return problems


def write_expected(mapping, base, tables):
    EXPECTED_DIR.mkdir(parents=True, exist_ok=True)
    for fixture_id, (_, text) in generated(mapping, base, tables).items():
        path = expected_path(fixture_id)
        path.write_text(text, encoding="utf-8", newline="\n")
        print("written", path.relative_to(ROOT))


def fixture_mode(args):
    mapping = fixture_keys.load_mapping(ROOT)
    base, tables = load_reference_data()
    if args.fixtures:
        fixtures_summary(mapping, base, tables)
    if args.write_expected:
        write_expected(mapping, base, tables)
    if args.check:
        problems = check_expected(mapping, base, tables)
        for problem in problems:
            print("FAIL:", problem)
        print("fixture-expected:", "FAIL" if problems else "PASS",
              f"({len(generated(mapping, base, tables))} fixture(s) against the reference)")
        return 1 if problems else 0
    return 0


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--write", action="store_true",
                        help="write the prototype's demo-portfolio.expected.json")
    parser.add_argument("--fixtures", action="store_true",
                        help="print the reference result of every fixture in tests/fixtures")
    parser.add_argument("--write-expected", action="store_true",
                        help="write tests/expected/<case>.crr.json for every fixture")
    parser.add_argument("--check", action="store_true",
                        help="fail when an expected file is not what the reference writes now")
    args = parser.parse_args()
    if args.fixtures or args.write_expected or args.check:
        return fixture_mode(args)
    fixture = json.loads((ROOT / PARAMS_FILE).read_text())
    tables = json.loads((ROOT / TABLES_FILE).read_text())
    results = calculate(fixture, tables)
    for k, r in results.items():
        if "e_star" in r:
            print(f"{k:15s} {r['regime']:5s} T={r['holding_bd']:>4} E*={r['e_star']:>16,.2f} "
                  f"RW={r['rw']:.2%} RWA={r['rwa']:>16,.2f} OF={r['own_funds']:>14,.2f} {r['status']}")
        else:
            print(f"{k:15s} {r['regime']:5s} {r['status']}")
    if args.write:
        out = ROOT / "tests/derivations/prototype/demo-portfolio.expected.json"
        out.write_text(json.dumps({
            "source": "tests/derivations/sft_reference.py on tests/derivations/prototype/demo-portfolio.json",
            "results": results}, indent=1) + "\n")
        print("written", out.relative_to(ROOT))
    return 0


if __name__ == "__main__":
    sys.exit(main())
