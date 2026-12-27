"""Build the macro-free K-SFTs workbook template.

Writes src/workbook/SFT_Template.xlsx from the demo portfolio, regulatory tables
and expected values in tests/derivations/prototype/, in the layout that
src/core/CORE_Config.bas describes: every table in column C, located through
the workbook name of its first header cell; every parameter read through the
workbook name equal to its code. The template holds no VBA: save it as .xlsm
and import the modules of src/ (see INSTALLATION.md). The sheet buttons call
RunSFT, ValidateInputs and ClearOutputs by name; the help of a sheet is the Ribbon's Sheet help.

Usage: python tools/build_template.py
"""

from __future__ import annotations

import datetime as dt
import json
import posixpath
import re
import zipfile
from collections.abc import Sequence
from pathlib import Path
from typing import Any

import check_sheet_layout as layout
import cover_sheet
import input_rules
import navigation_bar
import ribbon_template
import xlsxwriter  # type: ignore[import-untyped,import-not-found,unused-ignore]
from xlsxwriter.utility import (  # type: ignore[import-untyped,import-not-found,unused-ignore]
    xl_col_to_name,
    xl_rowcol_to_cell,
)

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "src/workbook/SFT_Template.xlsx"
# The calculation reference of docs/assets, 1,800 pixels wide in 256 colours:
# SFT_calculation_reference.png halved, so that the template stays small.
CARD = ROOT / "docs/assets/SFT_calculation_reference_workbook.png"

FIXTURE = json.loads((ROOT / "tests/derivations/prototype/demo-portfolio.json").read_text())
TABLES = json.loads((ROOT / "tests/derivations/prototype/regulatory-tables.json").read_text())
EXPECTED = json.loads((ROOT / "tests/derivations/prototype/demo-portfolio.expected.json").read_text())["results"]

NAVY, BLUE, BAND, GOLD, INPUT, GREY = "#1F3864", "#2E75B6", "#265A99", "#FFC000", "#FFF2CC", "#BFBFBF"
TAB_DOC, TAB_IN, TAB_OUT, TAB_TEST = "#1F3864", "#BF9000", "#2E75B6", "#548235"
FONT = "Aptos"

wb = xlsxwriter.Workbook(str(OUT))
wb.set_properties({"title": "", "author": "", "company": "", "comments": ""})
wb.formats[0].set_font_name(FONT)
wb.formats[0].set_font_size(10)

# Tab order: the Cover and the entry sheet first, the inputs, the outputs, the
# bank comparison, the tests and the documentation last. The sheets marked
# PLACEHOLDER hold only their title and a note; the v1.0.0 issue named there
# builds them. Every sheet is created here, in order, and filled below.
TAB_ORDER = ["Cover", "Home", "Params", "NettingSets", "Transactions", "Dashboard", "Results", "Positions", "LegCalc",
             "Checks", "BankNettingSets", "Reconciliation", "BankTransactions", "TransactionReconciliation",
             "ReconSummary", "TestCatalogue", "FormulaTest", "Basel_vs_CRR", "README"]
assert TAB_ORDER == layout.SHEET_ORDER, "the sheet order of tools/sheet-layout.json"
SHEETS = {sheet_name: wb.add_worksheet(sheet_name) for sheet_name in TAB_ORDER}

_cache: dict[tuple[tuple[str, Any], ...], Any] = {}


def fmt(**kw: Any) -> Any:
    key = tuple(sorted(kw.items()))
    if key not in _cache:
        base: dict[str, Any] = {"font_name": FONT, "valign": "vcenter"}
        base.update(kw)
        # An input cell, known by its fill, is the only kind left editable on
        # the protected sheets.
        if kw.get("bg_color") == INPUT:
            base["locked"] = False
        _cache[key] = wb.add_format(base)
    return _cache[key]


F: dict[str, Any] = {
    "brand": fmt(font_size=14, font_color=GOLD, bg_color="#000000", align="left"),
    "band1": fmt(bg_color="#000000"),
    "title": fmt(font_size=18, bold=True, font_color="#FFFFFF", bg_color=BAND, align="left"),
    "band2": fmt(bg_color=BAND),
    "note": fmt(font_size=10, italic=True, font_color="#595959"),
    "note_wrap": fmt(font_size=9, font_color="#595959", text_wrap=True),
    "runinfo": fmt(font_size=10, italic=True, font_color="#7F6000"),
    "section": fmt(font_size=14, bold=True, font_color=NAVY, bottom=2, bottom_color=NAVY),
    "hdr_in": fmt(font_size=9, bold=True, font_color="#FFFFFF", bg_color=NAVY, text_wrap=True, border=1,
                  border_color=GREY),
    "hdr_in_c": fmt(font_size=9, bold=True, font_color="#FFFFFF", bg_color=NAVY, text_wrap=True, border=1,
                    border_color=GREY, align="center"),
    # Header of an override that makes the run WHAT-IF or bypasses a table.
    "hdr_in_ovr": fmt(font_size=9, bold=True, font_color="#FFFFFF", bg_color="#C00000", text_wrap=True,
                      border=1, border_color=GREY, align="center"),
    "hdr_out": fmt(font_size=10, bold=True, font_color="#FFFFFF", bg_color=BLUE, text_wrap=True, border=1,
                   border_color=GREY, align="center"),
    "hdr_out_l": fmt(font_size=10, bold=True, font_color="#FFFFFF", bg_color=BLUE, text_wrap=True, border=1,
                     border_color=GREY),
    "code": fmt(font_size=10, bold=True),
    # The same, unlocked, for the rows of the Params tables, which the user
    # edits and extends by inserted rows.
    "code_in": fmt(font_size=10, bold=True, locked=False),
    "desc_in": fmt(font_size=9, locked=False),
    "desc_c_in": fmt(font_size=9, align="center", locked=False),
    "ref_in": fmt(font_size=9, font_color="#595959", locked=False),
    "desc": fmt(font_size=9),
    "desc_c": fmt(font_size=9, align="center"),
    "desc_date": fmt(font_size=9, num_format="yyyy-mm-dd"),
    "ref": fmt(font_size=9, font_color="#595959"),
    "ref_wrap": fmt(font_size=9, font_color="#595959", text_wrap=True, valign="top"),
    "in_txt": fmt(font_size=9, bg_color=INPUT, border=1, border_color=GREY, num_format="@"),
    "in_ctr": fmt(font_size=9, bg_color=INPUT, border=1, border_color=GREY, num_format="@", align="center"),
    "in_amt": fmt(font_size=9, bg_color=INPUT, border=1, border_color=GREY, num_format="#,##0"),
    "in_num_c": fmt(font_size=9, bg_color=INPUT, border=1, border_color=GREY, num_format="General", align="center"),
    "in_int": fmt(font_size=9, bg_color=INPUT, border=1, border_color=GREY, num_format="0", align="center"),
    # A number shown as entered, e.g. 365.25 days per year.
    "in_gen": fmt(font_size=9, bg_color=INPUT, border=1, border_color=GREY, num_format="General", align="center"),
    "in_pct": fmt(font_size=9, bg_color=INPUT, border=1, border_color=GREY, num_format="0.00%", align="center"),
    "in_pct3": fmt(font_size=9, bg_color=INPUT, border=1, border_color=GREY, num_format="0.000%", align="center"),
    "in_rate": fmt(font_size=9, bg_color=INPUT, border=1, border_color=GREY, num_format="0.000000"),
    "in_date": fmt(font_size=9, bg_color=INPUT, border=1, border_color=GREY, num_format="yyyy-mm-dd", align="center"),
    "in_bool": fmt(font_size=9, bg_color=INPUT, border=1, border_color=GREY, align="center"),
    "out_txt": fmt(font_size=10, num_format="@"),
    "out_txt_c": fmt(font_size=10, num_format="@", align="center"),
    "out_txt_r": fmt(font_size=10, num_format="@", align="right"),
    "rd_h": fmt(font_size=14, bold=True, font_color=NAVY, bottom=2, bottom_color=NAVY, text_wrap=True),
    "rd_k": fmt(font_size=10, bold=True, text_wrap=True, bottom=3, bottom_color=GREY),
    "rd_v": fmt(font_size=9, text_wrap=True, bottom=3, bottom_color=GREY),
    "rd_v_c": fmt(font_size=9, text_wrap=True, bottom=3, bottom_color=GREY, align="center"),
    # README tables: each section is boxed, with a rule between label and text
    # and dashed lines between items; the last item closes the box.
    "rm_h": fmt(font_size=14, bold=True, font_color=NAVY, bottom=2, bottom_color=NAVY, text_wrap=True,
                valign="vcenter"),
    "rm_k": fmt(font_size=10, bold=True, text_wrap=True, valign="vcenter", left=1, left_color=NAVY, right=1,
                right_color=NAVY, bottom=3, bottom_color=GREY),
    "rm_v": fmt(font_size=9, text_wrap=True, valign="vcenter", right=1, right_color=NAVY, bottom=3,
                bottom_color=GREY),
    "rm_k_last": fmt(font_size=10, bold=True, text_wrap=True, valign="vcenter", left=1, left_color=NAVY,
                     right=1, right_color=NAVY, bottom=1, bottom_color=NAVY),
    "rm_v_last": fmt(font_size=9, text_wrap=True, valign="vcenter", right=1, right_color=NAVY, bottom=1,
                     bottom_color=NAVY),
    "rd_link": fmt(font_size=9, text_wrap=True, bottom=3, bottom_color=GREY, font_color="#0563C1", underline=1),
    "rm_link": fmt(font_size=9, font_color="#0563C1", underline=1, align="right", bottom=2, bottom_color=NAVY),
    "cf_bad": wb.add_format({"bg_color": "#F8CBAD"}),
    "cf_warn": wb.add_format({"bg_color": "#FFE699"}),
    "cf_pass": wb.add_format({"bg_color": "#C6EFCE", "font_color": "#006100"}),
    "cf_fail": wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006"}),
    "cf_input": wb.add_format(input_rules.SHADE),
}


# Columns A (the navigation bar) and B (the gutter of its triangle) are frozen on every sheet.
NAV_COL_WIDTH = navigation_bar.NAV_COL_WIDTH
GUTTER_WIDTH = navigation_bar.GUTTER_WIDTH
FROZEN_COLS = navigation_bar.FROZEN_COLS
TITLES: dict[str, str] = {}  # sheet name: the title of C2, which the shapes of the title row must clear
BAND_LAST_COL: dict[str, int] = {}  # sheet name: the last column of its title bands


def banner(ws: Any, title: str, last_col: int) -> None:
    """Brand and title bands over B:last_col, their texts in C1 and C2; one spare column, the rest hidden."""
    ws.hide_gridlines(2)
    ws.set_column(last_col + 2, 16383, None, None, {"hidden": True})
    ws.set_column(0, 0, NAV_COL_WIDTH, F["band1"])  # the navigation bar's column (tools/navigation_bar.py)
    ws.set_column(1, 1, GUTTER_WIDTH)  # the gutter of the hide/show triangle
    ws.set_row(0, 24)
    ws.set_row(1, 26.1)
    for c in range(1, last_col + 1):
        ws.write_blank(0, c, None, F["band1"])
        ws.write_blank(1, c, None, F["band2"])
    ws.write(0, 2, "K-SFTs", F["brand"])
    ws.write(1, 2, title, F["title"])
    TITLES[ws.get_name()] = title
    BAND_LAST_COL[ws.get_name()] = last_col


def name(nm: str, ws_title: str, row: int, col: int, absolute: bool = True) -> None:
    wb.define_name(nm, f"='{ws_title}'!" + xl_rowcol_to_cell(row, col, row_abs=absolute, col_abs=absolute))


def date(text: str) -> dt.datetime | None:
    return dt.datetime.fromisoformat(text) if text else None


def validate(ws: Any, cells: str, title: str, prompt: str, rule: dict[str, Any] | None = None,
             error: tuple[str, str] | None = None) -> None:
    """Add a data-validation rule with its input message; a rule without error is free text."""
    opts = dict(rule) if rule else {"validate": "any"}
    opts.update(input_title=title, input_message=prompt)
    if error:
        opts.update(error_title=error[0], error_message=error[1])
    if len(title) > 32 or len(prompt) > 255 or (error and (len(error[0]) > 32 or len(error[1]) > 255)):
        raise ValueError(f"validation text of {cells} longer than Excel allows")
    if ws.data_validation(cells, opts) != 0:
        raise ValueError(f"validation of {cells} rejected")


YN = {"validate": "list", "source": ["Y", "N"]}
CQS = {"validate": "list", "source": ["1", "2", "3", "4", "5", "6"]}
REGIME = {"validate": "list", "source": ["CRR"]}
REGIMES = {"validate": "list", "source": ["BOTH", "CRR"]}
SHARE = {"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 1}
DAYS = {"validate": "integer", "criteria": "between", "minimum": 1, "maximum": 250}
DAYS_PER_YEAR = ["366", "365", "364", "360"]  # the day counts DaysPerYear accepts, as CORE_Engine.LoadParams (#420)
ANY_DATE = {"validate": "date", "criteria": ">", "value": 0}


def unique(cells: str) -> dict[str, Any]:
    """Custom rule: the first cell of cells appears once in cells."""
    first, last = cells.split(":")
    col = first.rstrip("0123456789")
    return {"validate": "custom", "value": f"=COUNTIF(${col}${first[len(col):]}:${col}${last[len(col):]},{first})=1"}


def ccy3(cell: str) -> dict[str, Any]:
    """Custom rule: a three-letter code once trimmed, as the engine reads it."""
    return {"validate": "custom", "value": f"=LEN(TRIM({cell}))=3"}


# ----------------------------------------------------------------------------
# README
# ----------------------------------------------------------------------------
readme = SHEETS["README"]
readme.set_tab_color(TAB_DOC)
banner(readme, "ReadMe", 5)
readme.set_column(2, 2, 55.43)
readme.set_column(3, 3, 162.72)
readme.set_column(4, 4, 14)
readme.set_column(5, 5, 5)
readme.set_column(6, 6, None, None, {"hidden": True})
readme.write(2, 2, "Exposure value E* of securities financing transactions under the financial collateral "
             "comprehensive method with supervisory haircuts of the EU CRR (Art. 220-227). The risk weight, "
             "risk-weighted exposure amount and own funds requirement are illustrative.", F["note"])
readme.set_row(2, 30)
README = [
    ("How to use", None),
    ("1. Enable macros", "This file is the macro-free template. Save it as an Excel Macro-Enabled Workbook "
     "(.xlsm), import the modules of src/core, src/modules and src/workbook (INSTALLATION.md), then open "
     "it and click \"Enable Content\". The SFT_* cells on FormulaTest show #NAME? until the modules are "
     "imported; press Ctrl+Alt+F9 afterwards."),
    ("2. Parameters", "Params: reporting date, reporting currency, Regime (CRR, the only one), days per "
     "year, holding periods, the FX and non-eligible haircuts, the netting weights and N threshold, the "
     "capital ratio, the supervisory haircut table (H10, 10 business days, daily remargining), the "
     "risk-weight table and FX rates (units of each currency per 1 unit of the reporting currency, as the "
     "market quotes them). Download prices, beside the FX rates, writes the closing price of each pair "
     "(Microsoft 365) or the ECB reference rate of the reporting date; every run records the source of the "
     "rates. Yellow cells are inputs."),
    ("3. Netting sets", "NettingSets: one row per netting set - its counterparty, whether an eligible master "
     "netting agreement covers it, its settlement currency, the counterparty's exposure class, CQS or SCRA "
     "grade, the remargining frequency, the 20-day and dispute drivers of the holding period, an optional "
     "holding-period override, the 0% haircut declaration and optional risk-weight and regime overrides."),
    ("4. Transactions", "Transactions: one row per leg. A leg is cash or one security issue the bank lent, "
     "sold or posted (LENT, E) or borrowed, bought or received (RECEIVED, C). Legs sharing a TransactionID "
     "form one transaction and repeat its netting set, type, start and maturity dates. Amounts can be in "
     "any currency of the FX table."),
    ("5. Run", "Click \"Run SFT\" (macro RunSFT). Results, Positions, LegCalc and Checks are rebuilt, and "
     "the reconciliation sheets when the bank sheets hold figures. "
     "\"Validate inputs\" runs the checks only and clears the other output sheets; \"Clear outputs\" "
     "empties the output sheets."),
    ("6. Review", "Checks lists every error (transaction rejected, netting set withheld, run stopped), "
     "warning and information message, including each difference from the regulatory parameter set "
     "(WHAT-IF). TestCatalogue compares Results with independently derived values; FormulaTest unit-tests "
     "the SFT_* functions."),
    ("7. Reconcile", "Optional: enter a bank's own figures on BankNettingSets and BankTransactions, with an amount "
     "scale and two tolerances, or load them from a CSV, text or Excel file with \"Import file\" (BANK_FILES.md); "
     "\"Clear bank figures\" empties the sheet. Run SFT then compares them figure by figure on Reconciliation and "
     "TransactionReconciliation; ReconSummary counts the classes. A comparison is a reference, not a validation."),
    ("8. Regime", "CRR is the only supported regime: a BCBS value on Params, on a netting set or in a table "
     "row is refused. Basel_vs_CRR lists the differences between CRE22 / CRE20 (CRE20 not registered) and the CRR and how the "
     "workbook treats them."),
    ("9. Navigate", "The bar in column A of every sheet lists the sheets in sections; click one to go to it, "
     "with or without macros. The small triangle at the top of the bar hides it, with all its shapes, on "
     "every sheet, and shows it again."),
    ("Sign and input conventions", None),
    ("Side", "LENT: cash or securities lent, sold under repo or posted as collateral (E). RECEIVED: cash or "
     "securities borrowed, bought under reverse repo or received as collateral (C). A reverse repo is "
     "cash LENT and securities RECEIVED; a repo is securities LENT and cash RECEIVED."),
    ("Transaction type", "REPO, REVREPO, SECLEND, SECBORROW: repo-style transactions, minimum holding period "
     "5 business days; MARGINLEND: other capital-market-driven transaction, 10 [CRE22.56-22.57; CRR Art. "
     "224(2)(b)-(c), 192(3)]. A netting set with an eligible MNA holding both uses 10 [CRE22.58]; without "
     "one, each transaction takes its own."),
    ("Asset type", "CASH; DEBT with issuer SOV / INST / CORP / SEC, issue CQS (blank = unrated) and security "
     "maturity date; EQUITY with listing MAIN (main index), LISTED (recognised exchange) or OTHER; GOLD; "
     "FUND with its look-through haircut H10 (or the highest haircut of any asset the fund may invest in); "
     "OTHER. Every non-cash leg names its Issue ID: legs of one issue are netted under a master netting "
     "agreement."),
    ("Dates", "Date cells take Excel dates: typing 2026-09-30 enters one. The engine also reads text in the "
     "form yyyy-mm-dd, for example pasted or imported. Cell rules check typed entries only; the engine checks "
     "every value on Run."),
    ("Eligibility", "A leg other than a fund whose haircut key is not in the haircut table is "
     "not eligible [CRR Art. 196, 197, 198(1)]: lent, it takes NonEligibleHaircut (30%) [CRE22.54; CRR Art. 224(4)]; received, it is not "
     "recognised as collateral. A fund takes the H10 entered on its leg. "
     "Unrated debt of an institution is treated as CQS 2-3 [CRE22.34(3)(b), 22.49; Art. 197(4), 224(6)]."),
    ("Margin balance", "A net margin balance cannot be a transaction of its own: enter it as a cash leg of a "
     "transaction of its netting set, LENT when posted (E), RECEIVED when received (C). Under netting the result "
     "is the same; without netting it changes that transaction's E*."),
    ("Protection", "Every sheet is protected against accidental changes, without a password: only the yellow "
     "cells and the rows of the Params tables can be edited. The input sheets can still be filtered, sorted "
     "and extended by inserted rows; the macros write the outputs."),
    ("Methodology (per netting set)", None),
    ("Netting (eligible MNA)", "E* = max(0, sum E - sum C + 0.4 x net + 0.6 x gross / sqrt(N) + sum |E_fx| x "
     "Hfx); net = |sum E_s H_s|, gross = sum |E_s| H_s over security issues s, N = issues with |E_s| at "
     "least one tenth of the largest, E_fx = net position in each currency other than the settlement currency "
     "[CRE22.64-22.65; CRR Art. 220(3)]."),
    ("Single transaction (no MNA)", "E* = max(0, E x (1 + He) - C x (1 - Hc - Hfx)) per transaction, summed "
     "over the netting set; baskets use value-weighted haircuts [CRE22.46, 22.55; CRR Art. 223]."),
    ("Haircuts", "H = H10 x sqrt((N_R + T_M - 1) / 10); T_M = holding period, N_R = business days between "
     "remargining [CRE22.59; CRR Art. 226]. Currency mismatch Hfx = 8% scaled the same way [CRE22.52; "
     "Art. 224 Table 4]."),
    ("Holding period", "5 BD repo-style, 10 BD margin lending; 20 BD for a netting set with more than 5,000 "
     "transactions at any point in the previous quarter or with illiquid collateral; doubled after more than "
     "two margin-call disputes; an override can only lengthen it [CRE22.57-22.58; CRR Art. 192(3), 224(2), "
     "285(3)-(4)]."),
    ("0% haircut", "Declared per netting set; the engine checks the conditions it can see (repo-style only, "
     "cash and eligible central government or central bank debt, one currency, daily remargining) and takes the "
     "rest, including the 0% risk weight of the securities, as declared [CRE22.60, 22.36-22.37; CRR Art. 227]."),
    ("Capital (illustrative)", "RWA = E* x RW of the counterparty; own funds requirement = 8% x RWA "
     "[CRE22.48; RBC20.1 and CRR Art. 92(1)(c), not registered]. Institutions: ECRA by CQS, SCRA grade A / A_ENH / B / C when "
     "unrated, short-term weights when every transaction has an original maturity of 3 months or less "
     "[CRR Art. 120; CRE20.18-20.21 and Art. 121, not registered]. Illustrative only: of the risk-weight table, only "
     "the weights of rated institutions are checked, against Art. 120."),
    ("Sheets", None),
    ("Cover", "Start - the front page: the version, the key facts of the last run by formula, links to Home, the "
     "Dashboard and README, and the entity and classification printed on it; with macros disabled, a notice says "
     "the commands need them"),
    ("Home", "Start - what the workbook calculates, the steps of a run with a link to each sheet, and the state "
     "of the last run (formulas only)"),
    ("Params", "Inputs - parameters, haircut table, risk-weight table, FX rates"),
    ("NettingSets", "Inputs - netting sets, counterparties and holding-period drivers"),
    ("Transactions", "Inputs - transaction legs"),
    ("Dashboard", "Output - the last run on one page, formulas only: netting sets by status, E* of the VALID "
     "ones with the withheld ones counted beside it, E* by regime and counterparty class, the ten largest, the "
     "checks by severity and the reconciliation; no figure when the last run did not complete"),
    ("Results", "Output - E* per netting set, with the illustrative risk weight, RWA and own funds, and "
     "TOTAL CRR over the VALID netting sets"),
    ("Positions", "Output - per VALID netting set: with netting, each security issue (E_s, H_s, counted in N) "
     "and each currency (FX term); without netting, each transaction"),
    ("LegCalc", "Output - every leg: haircut key, eligibility, residual maturity, H10, holding period, scale, "
     "H, Hfx, adjusted value"),
    ("Checks", "Output - errors (transaction rejected, netting set withheld, run stopped), warnings and "
     "information"),
    ("TestCatalogue", "Regression - expected values from tests/derivations/sft_reference.py against Results"),
    ("FormulaTest", "Unit tests of the SFT_* worksheet functions"),
    ("Basel_vs_CRR", "Documentation - Basel CRE22 / CRE20 vs EU CRR and workbook treatment"),
    ("BankNettingSets", "Input - a bank's own figures per netting set, with the amount scale and the absolute and "
     "relative tolerances; typed, pasted or imported from a file"),
    ("Reconciliation", "Output - the bank netting sets against Results, one row per figure, with the difference "
     "and its class"),
    ("BankTransactions", "Input - a bank's own figures per transaction, with their scale and tolerances; typed, "
     "pasted or imported from a file"),
    ("TransactionReconciliation", "Output - the bank transactions against LegCalc (E, C) and Positions (the "
     "haircut figures and E* without netting)"),
    ("ReconSummary", "Output - counts and differences by class, following the filters of the two "
     "reconciliation sheets"),
    ("Worksheet functions (usable in any cell)", None),
    ("SFT_HoldingPeriod(MinimumBD, [LargeOrIlliquid], [Disputes], [OverrideBD], [LargeBD])", "Holding period T_M"),
    ("SFT_ScaledHaircut(H10, HoldingBD, [RemarginBD], [BaseBD])", "Haircut for T_M and N_R"),
    ("SFT_ExposureSingle(E, He, C, Hc, [Hfx])", "E* of one transaction"),
    ("SFT_NetExposure(Es, Hs)", "Net exposure |sum E_s H_s|"),
    ("SFT_GrossExposure(Es, Hs)", "Gross exposure sum |E_s| H_s"),
    ("SFT_IssueCount(Es, [Threshold])", "N: issues of at least one tenth of the largest"),
    ("SFT_ExposureNetted(SumE, SumC, NetExposure, GrossExposure, N, [FXTerm], [NetWeight], [GrossWeight])",
     "E* of a netting set"),
    ("SFT_CapitalRequirement(EAD, RiskWeight, [CapitalRatio])", "Own funds requirement; RWA with ratio 1"),
    ("Scope and limitations", None),
    ("Not covered", "SA-CCR and derivatives; internal models (IMM, VaR, own-estimate haircuts); "
     "the simple approach; secured lending and commodity repos; haircut floors for non-centrally cleared "
     "SFTs (CRE56, not in the CRR); maturity mismatch; short-term issue ratings; unfunded credit protection "
     "(guarantees, credit derivatives); cross-product netting with derivatives; CVA; the SCRA sovereign floor; "
     "capital buffers and Pillar 2."),
    ("Refused", "Exposures to CCPs (class QCCP) and the Basel regime (BCBS) make a netting set INVALID; a BCBS "
     "regime on Params or a table row, or a reporting date before 2025-01-01, stops the run."),
    ("Status", "Prototype. Parameter set CRE22-CRR-2026-10-30, from CRE22 (effective 1 January 2023), CRE20 "
     "(not registered) and the consolidated CRR of 26.06.2026; its parameters are checked in "
     "docs/methodology/PARAMETER_CHECK.md (#173). Only E* is supported "
     "(docs/methodology/SUPPORT_MATRIX.md). Expected values come from an independent Python derivation, not "
     "from published worked examples."),
    ("Sample data", "Illustrative counterparties, securities and FX rates. BCBS-MNA and CRR-QCCP show the "
     "refusal of the Basel regime and of a CCP counterparty; DEMO-REJECTED shows how a rejected transaction "
     "withholds a netting set's E*."),
    ("Code", None),
    ("Modules", "M_Main (macros), M_Engine (the run on the sheets), CORE_Engine (calculation), CORE_Formulas (the SFT_* "
     "calculation), SFT_Formulas (public SFT_* functions), CORE_Reconcile and M_Reconcile (comparison with the bank sheets), "
     "CORE_BankFile (bank files), CORE_Config (layout and parameter set), CORE_Util and M_Sheets (helpers). No external "
     "references: no Scripting.Dictionary, no WorksheetFunction."),
]
# Each section: a spacer row, its heading, then its items grouped under the
# heading (collapsible, with the button on the heading row). Every row is 30
# points high, the spacer rows 10; no item runs over two lines.
readme.outline_settings(True, False, True, False)
r = 3
heads: dict[str, int] = {}
for i, (key, value) in enumerate(README):
    if value is None:
        readme.set_row(r, 9.95)
        r += 1
        readme.set_row(r, 30)
        readme.write(r, 2, key, F["rm_h"])
        readme.write_blank(r, 3, None, F["rm_h"])
        heads[key] = r
    else:
        last = i + 1 == len(README) or README[i + 1][1] is None
        readme.set_row(r, 30, None, {"level": 1})
        readme.write(r, 2, key, F["rm_k_last" if last else "rm_k"])
        readme.write(r, 3, value, F["rm_v_last" if last else "rm_v"])
    r += 1
# The calculation reference closes the sheet, below its own heading; the
# methodology heading links to it. A link scrolls the sheet only until its
# target is in view, near the bottom of the window, so it points 38 rows
# below the heading: the heading and the picture are then on screen.
readme.set_row(r, 9.95)
readme.set_row(r + 1, 30)
readme.write(r + 1, 2, "Calculation reference", F["rm_h"])
readme.write_blank(r + 1, 3, None, F["rm_h"])
readme.write_url(heads["Methodology (per netting set)"], 3, f"internal:'README'!C{r + 2 + 38}", F["rm_link"],
                 "One-page calculation reference: formulas, haircuts and capital (below, on this sheet)")
readme.insert_image(r + 2, 2, str(CARD), {
    "x_scale": 0.85, "y_scale": 0.85, "y_offset": 10, "object_position": 2,
    "description": "K-SFTs calculation reference: SFT exposure formulas, supervisory haircuts, holding periods, "
                   "capital and prototype limits under the EU CRR and Basel CRE22"})
readme.freeze_panes(3, FROZEN_COLS)
# Read-only: every cell is locked; the sheet is protected with the others, below.

# ----------------------------------------------------------------------------
# PARAMS
# ----------------------------------------------------------------------------
P = FIXTURE["params"]
PARAMS = [
    ("AsOfDate", "Reporting (calculation) date", date(P["AsOfDate"]), "in_date", ""),
    ("ReportingCcy", "Reporting currency (all amounts converted into it)", P["ReportingCcy"], "in_ctr", ""),
    ("Regime", "Regime: CRR (EU), the only supported one; BCBS is refused", P["Regime"], "in_ctr",
     "see Basel_vs_CRR sheet"),
    ("DaysPerYear", "Calendar days per year for the residual maturity of debt securities", P["DaysPerYear"],
     "in_gen", "Year convention"),
    ("HaircutBaseBD", "Holding period of the haircut table (BD)", P["HaircutBaseBD"], "in_int",
     "CRE22.49 / CRR Art. 224 Table 1 (10-day column)"),
    ("HoldingRepoBD", "Minimum holding period, repo-style transactions (BD)", P["HoldingRepoBD"], "in_int",
     "CRE22.57 / CRR Art. 224(2)(b)"),
    ("HoldingCapitalMarketBD", "Minimum holding period, other capital-market-driven transactions (BD)",
     P["HoldingCapitalMarketBD"], "in_int", "CRE22.57 / CRR Art. 224(2)(c), 192(3)"),
    ("HoldingLargeBD", "Holding period, >5,000 transactions or illiquid collateral (BD)", P["HoldingLargeBD"],
     "in_int", "CRE22.58 / CRR Art. 224(2), 285(3)"),
    ("FXHaircut", "Currency-mismatch haircut Hfx, 10 BD", P["FXHaircut"], "in_pct", "CRE22.52 / CRR Art. 224 Table 4"),
    ("NonEligibleHaircut", "Haircut of non-eligible securities lent, 10 BD", P["NonEligibleHaircut"], "in_pct",
     "CRE22.54 / CRR Art. 224(4)"),
    ("NetWeight", "Weight of the net exposure (systematic term)", P["NetWeight"], "in_num_c",
     "CRE22.64-22.65 / CRR Art. 220(3)"),
    ("GrossWeight", "Weight of the gross exposure (idiosyncratic term)", P["GrossWeight"], "in_num_c",
     "CRE22.64-22.65 / CRR Art. 220(3)"),
    ("IssueCountThreshold", "Issues below this share of the largest |E_s| are not counted in N",
     P["IssueCountThreshold"], "in_num_c", "CRE22.65 / CRR Art. 220(3)"),
    ("CapitalRatio", "Own funds requirement per unit of RWA", P["CapitalRatio"], "in_pct",
     "RBC20.1 / CRR Art. 92(1)(c) (not registered; illustrative)"),
]
PARAM_RULES: dict[str, tuple[str, str, dict[str, Any], tuple[str, str]]] = {
    "AsOfDate": ("Reporting date", "Date the exposures are calculated for. Residual maturities of debt "
                 "securities are measured from it. From 1 January 2025.",
                 {"validate": "date", "criteria": ">=", "value": dt.datetime(2025, 1, 1)},
                 ("Invalid reporting date", "Enter a date on or after 1 January 2025, when the CRR as amended by "
                  "Regulation (EU) 2024/1623 applies.")),
    "ReportingCcy": ("Reporting currency", "A currency of the list: the euro, then the currencies of the ECB "
                     "reference rates. Every amount is converted into it with the FX table below, which needs its "
                     "rate.", {"validate": "list", "source": list(FIXTURE["fx"])},
                     ("Invalid currency", "Choose a currency from the list, e.g. EUR.")),
    "Regime": ("Regime", "CRR = EU rules (Art. 220-227), the only supported regime; BCBS is refused. Used "
               "for every netting set without a regime override.", REGIME, ("Invalid regime", "Choose CRR.")),
    "DaysPerYear": ("Days per year", "Calendar days per year for the residual maturity of debt securities: "
                    "366, 365, 364 or 360. Normally 365.", {"validate": "list", "source": DAYS_PER_YEAR},
                    ("Invalid day count", "Choose 366, 365, 364 or 360 from the list. Normally 365.")),
    "HaircutBaseBD": ("Haircut holding period", "Holding period of the haircut table, in business days. "
                      "Regulatory value 10 (CRE22.49; CRR Art. 224 Table 1).", DAYS,
                      ("Invalid holding period", "Enter a whole number of business days from 1 to 250. Regulatory "
                       "value: 10.")),
    "HoldingRepoBD": ("Minimum holding, repo-style", "Minimum holding period of repo-style transactions, in "
                      "business days. Regulatory value 5 (CRE22.57; CRR Art. 224(2)(b)).", DAYS,
                      ("Invalid holding period", "Enter a whole number of business days from 1 to 250. Regulatory "
                       "value: 5.")),
    "HoldingCapitalMarketBD": ("Minimum holding, capital market", "Minimum holding period of other "
                               "capital-market-driven transactions, in business days. Regulatory value 10 "
                               "(CRE22.57; CRR Art. 224(2)(c), 192(3)).", DAYS,
                               ("Invalid holding period", "Enter a whole number of business days from 1 to 250. "
                                "Regulatory value: 10.")),
    "HoldingLargeBD": ("Holding period, large set", "Holding period of a netting set with more than 5,000 "
                       "transactions or illiquid collateral, in business days. Regulatory value 20 (CRE22.58; "
                       "CRR Art. 224(2), 285(3)).", DAYS,
                       ("Invalid holding period", "Enter a whole number of business days from 1 to 250. Regulatory "
                        "value: 20.")),
    "FXHaircut": ("Currency-mismatch haircut", "Haircut Hfx for a currency mismatch at 10 business days. "
                  "Regulatory value 8% (CRE22.52; CRR Art. 224 Table 4).", SHARE,
                  ("Invalid haircut", "Enter a percentage from 0% to 100%. Regulatory value: 8%.")),
    "NonEligibleHaircut": ("Non-eligible haircut", "Haircut of a non-eligible security lent, at 10 business "
                           "days. Regulatory value 30% (CRE22.54; CRR Art. 224(4)).", SHARE,
                           ("Invalid haircut", "Enter a percentage from 0% to 100%. Regulatory value: 30%.")),
    "NetWeight": ("Net exposure weight", "Weight of the net exposure, the systematic term of the netting "
                  "formula. Regulatory value 0.4 (CRE22.65; CRR Art. 220(3)).", SHARE,
                  ("Invalid weight", "Enter a number from 0 to 1. Regulatory value: 0.4.")),
    "GrossWeight": ("Gross exposure weight", "Weight of the gross exposure, the idiosyncratic term of the "
                    "netting formula. Regulatory value 0.6 (CRE22.65; CRR Art. 220(3)).", SHARE,
                    ("Invalid weight", "Enter a number from 0 to 1. Regulatory value: 0.6.")),
    "IssueCountThreshold": ("Issue-count threshold", "Issues whose |E_s| is below this share of the largest "
                            "|E_s| are not counted in N. Regulatory value 0.1 (CRE22.65; CRR Art. 220(3)).",
                            SHARE, ("Invalid threshold", "Enter a number from 0 to 1. Regulatory value: 0.1.")),
    "CapitalRatio": ("Capital ratio", "Own funds requirement per unit of risk-weighted exposure amount. "
                     "Regulatory value 8% (RBC20.1; CRR Art. 92(1)(c); not registered, illustrative).", SHARE,
                     ("Invalid capital ratio", "Enter a percentage from 0% to 100%. Regulatory value: 8%.")),
}
prm = SHEETS["Params"]
prm.set_tab_color(TAB_IN)
banner(prm, "Parameters", 9)
prm.set_paper(9)
prm.set_column(2, 2, 26)
prm.set_column(3, 3, 63)
prm.set_column(4, 4, 16)
prm.set_column(5, 8, 14)
prm.set_column(9, 9, 37.71)
prm.write(2, 2, "Codes in column C are read by the engine through the workbook name equal to each code. The sheet "
          "is protected: only the yellow values and the rows of the three tables can be changed.", F["note"])
prm.set_row(2, 30)
prm.set_row(4, 30)
for c, h in enumerate(["Code", "Description", "Value", "Reference"]):
    prm.write(4, 2 + c, h, F["hdr_in_c" if h == "Value" else "hdr_in"])
name("Params_Code", "Params", 4, 2)
name("Params_Value", "Params", 4, 4)
r = 5
for code, desc, value, style, ref in PARAMS:
    prm.set_row(r, 20.1)
    prm.write(r, 2, code, F["code"])
    prm.write(r, 3, desc, F["desc"])
    if isinstance(value, dt.datetime):
        prm.write_datetime(r, 4, value, F[style])
    else:
        prm.write(r, 4, value, F[style])
    prm.write(r, 5, ref, F["ref"])
    name(code, "Params", r, 4)
    cell = xl_rowcol_to_cell(r, 4)
    title, prompt, rule, error = PARAM_RULES[code]
    validate(prm, cell, title, prompt, rule or ccy3(cell), error)
    r += 1

r += 1
prm.set_row(r, 26.1)
prm.write(r, 2, "Supervisory haircuts H10 (10 business days, daily remargining) - CRE22.49 / CRR Art. 224",
          F["section"])
r += 1
prm.set_row(r, 30)
for c, h in enumerate(["HC_Key", "Asset type", "Issuer category", "Credit quality", "Residual maturity",
                       "Haircut H10", "Regimes", "Reference"]):
    prm.write(r, 2 + c, h, F["hdr_in_c" if 2 <= c <= 6 else "hdr_in"])
name("HC_Table", "Params", r, 2)
r += 1
first = r
for key, asset, issuer, cq, band, h10, regimes, ref in TABLES["haircuts"]:
    prm.write(r, 2, key, F["code_in"])
    prm.write(r, 3, asset, F["desc_in"])
    prm.write(r, 4, issuer, F["desc_c_in"])
    prm.write(r, 5, cq, F["desc_c_in"])
    prm.write(r, 6, band, F["desc_c_in"])
    prm.write(r, 7, h10, F["in_pct3"])
    prm.write(r, 8, regimes, F["in_ctr"])
    prm.write(r, 9, ref, F["ref_in"])
    r += 1
HC_ROWS = input_rules.Rows(first + 1, r)
keys = f"C{first + 1}:C{r}"
validate(prm, keys, "Haircut key", "Key the engine builds from the asset type, issuer, credit quality and "
         "residual maturity of a leg, e.g. DEBT_SOV_CQS1_LE1. Listed once; a key not in the table is not "
         "eligible.", unique(keys), ("Duplicate key", "This key is already in the table. Enter it once."))
validate(prm, f"H{first + 1}:H{r}", "Haircut H10", "Supervisory haircut at 10 business days with daily "
         "remargining (CRE22.49; CRR Art. 224 Tables 1 and 3).", SHARE,
         ("Invalid haircut", "Enter a percentage from 0% to 100%."))
validate(prm, f"I{first + 1}:I{r}", "Regimes", "Regimes in which the row applies: BOTH or CRR. A row limited "
         "to BCBS is refused.", REGIMES, ("Invalid regime", "Choose BOTH or CRR."))
prm.write(r, 3, "Keys not in this table are not eligible. To add a key, right-click a row of the table and "
          "Insert: the new row keeps the table's rules. Leave no blank row.",
          F["ref"])

r += 2
prm.set_row(r, 26.1)
prm.write(r, 2, "Risk weights (illustrative) - CRE20 / CRR Art. 114, 120-122 (only Art. 120 registered)", F["section"])
r += 1
prm.set_row(r, 30)
for c, h in enumerate(["RW_Key", "Exposure class", "Grade", "Risk weight", "Regimes", "Reference"]):
    prm.write(r, 2 + c, h, F["hdr_in_c" if 2 <= c <= 4 else "hdr_in"])
name("RW_Table", "Params", r, 2)
r += 1
first = r
for key, cls, grade, weight, regimes, ref in TABLES["risk_weights"]:
    prm.write(r, 2, key, F["code_in"])
    prm.write(r, 3, cls, F["desc_in"])
    prm.write(r, 4, grade, F["desc_c_in"])
    prm.write(r, 5, weight, F["in_pct"])
    prm.write(r, 6, regimes, F["in_ctr"])
    prm.write(r, 7, ref, F["ref_in"])
    r += 1
RW_ROWS = input_rules.Rows(first + 1, r)
keys = f"C{first + 1}:C{r}"
validate(prm, keys, "Risk-weight key", "Key the engine builds from the counterparty class and its CQS, SCRA "
         "grade or short-term status, e.g. INST_CQS2. Listed once.", unique(keys),
         ("Duplicate key", "This key is already in the table. Enter it once."))
validate(prm, f"F{first + 1}:F{r}", "Risk weight", "Illustrative risk weight of the counterparty, from 0% to "
         "1250% (CRE20; CRR Art. 114, 120-122; only Art. 120 registered).",
         {"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 12.5},
         ("Invalid risk weight", "Enter a percentage from 0% to 1250%."))
validate(prm, f"G{first + 1}:G{r}", "Regimes", "Regimes in which the row applies: BOTH or CRR. A row limited "
         "to BCBS is refused.", REGIMES, ("Invalid regime", "Choose BOTH or CRR."))
prm.write(r, 3, "ST_ = every transaction of the netting set has an original maturity of 3 months or less. "
          "A_ENH = SCRA grade A with CET1 >= 14% and leverage ratio >= 5%. To add a key, right-click a row of "
          "the table and Insert: the new row keeps the table's rules.", F["ref"])

r += 2
prm.set_row(r, 26.1)
prm.write(r, 2, "FX rates", F["section"])
# Download prices (#397): the source of the rates is chosen in D, the button sits in E
# and F, and G states the source and the date of the rates last downloaded. The date, the source and the
# fingerprint of the table as downloaded are kept in hidden cells of column AQ; column AR holds the price formulas
# while a lookup runs. The template has no download: its fingerprint is blank, so a run records its rates as Manual.
FX_SOURCES = ["Closing price", "ECB reference rate"]
prm.write(r, 3, FX_SOURCES[0], F["in_ctr"])
name("FX_Source", "Params", r, 3)
validate(prm, f"D{r + 1}", "Source of the rates", "What Download prices writes into the FX table: the closing "
         "price of each pair on the reporting date (STOCKHISTORY, Microsoft 365), or the euro reference rate of the "
         "ECB, crossed through the euro.", {"validate": "list", "source": FX_SOURCES},
         ("Invalid source", "Choose Closing price or ECB reference rate."))
FX_HIDDEN_COL = 42  # AQ
price_date = date(P["AsOfDate"])
assert price_date is not None
prm.write_datetime(r - 2, FX_HIDDEN_COL, price_date, F["desc_date"])  # on the two rows above the title and on it
name("FX_PriceDate", "Params", r - 2, FX_HIDDEN_COL)
prm.write(r - 1, FX_HIDDEN_COL, FX_SOURCES[1], F["desc"])  # the demo rates are the ECB fixings of the reporting date
name("FX_PriceSource", "Params", r - 1, FX_HIDDEN_COL)
prm.write_blank(r, FX_HIDDEN_COL, None, F["desc"])
name("FX_PriceFingerprint", "Params", r, FX_HIDDEN_COL)
prm.write_formula(r, 6, '=IF(OR(FX_PriceDate="",NOT(ISNUMBER(FX_PriceDate))),"",IF(FX_PriceSource="ECB reference '
                  'rate","ECB reference rates of ","Closing prices of ")&YEAR(FX_PriceDate)&"-"&TEXT(MONTH('
                  'FX_PriceDate),"00")&"-"&TEXT(DAY(FX_PriceDate),"00"))', F["ref"],
                  f"ECB reference rates of {P['AsOfDate']}")
FX_TITLE_ROW = r
r += 1
prm.set_row(r, 50.25)
for c, h in enumerate(["Currency Code", "Currency Description", "Units of ccy per 1 unit of reporting ccy", "Pair"]):
    prm.write(r, 2 + c, h, F["hdr_in_c" if c >= 2 else "hdr_in"])
name("FX_Table", "Params", r, 2)
r += 1
first = r
# The euro and the currencies of the ECB reference rates, at the ECB fixings of the reporting date, quoted as the
# market quotes them: units of each currency per 1 unit of the reporting currency (EUR).
CCY_NAMES = {"EUR": "Euro", "AUD": "Australian dollar", "BRL": "Brazilian real", "CAD": "Canadian dollar",
             "CHF": "Swiss franc", "CNY": "Chinese yuan renminbi", "CZK": "Czech koruna", "DKK": "Danish krone",
             "GBP": "Pound sterling", "HKD": "Hong Kong dollar", "HUF": "Hungarian forint",
             "IDR": "Indonesian rupiah", "ILS": "Israeli shekel", "INR": "Indian rupee", "ISK": "Icelandic krona",
             "JPY": "Japanese yen", "KRW": "South Korean won", "MXN": "Mexican peso", "MYR": "Malaysian ringgit",
             "NOK": "Norwegian krone", "NZD": "New Zealand dollar", "PHP": "Philippine peso",
             "PLN": "Polish zloty", "RON": "Romanian leu", "SEK": "Swedish krona", "SGD": "Singapore dollar",
             "THB": "Thai baht", "TRY": "Turkish lira", "USD": "US dollar", "ZAR": "South African rand"}
if list(FIXTURE["fx"]) != list(CCY_NAMES):
    raise ValueError("the FX table of the demo portfolio must list the currencies of CCY_NAMES, in order")
FX_PAIR_ROWS = input_rules.FX_ROWS  # rows of the FX table that carry the Pair label: the listed currencies and room for ten more
for ccy, rate in FIXTURE["fx"].items():
    prm.write(r, 2, ccy, F["code_in"])
    prm.write(r, 3, CCY_NAMES[ccy], F["desc_in"])
    prm.write(r, 4, rate, F["in_rate"])
    r += 1
# The spare rows below the listed currencies are input cells too, unlocked and validated like the others, so
# that a currency can be added below the last row with the sheet protected.
for spare in range(r, first + FX_PAIR_ROWS):
    prm.write_blank(spare, 2, None, F["code_in"])
    prm.write_blank(spare, 3, None, F["desc_in"])
    prm.write_blank(spare, 4, None, F["in_rate"])
for pair_row in range(first + 1, first + 1 + FX_PAIR_ROWS):
    prm.write_formula(pair_row - 1, 5, f'=IF($C{pair_row}="","",ReportingCcy&"/"&$C{pair_row})', F["desc_c"], "")
r = first + FX_PAIR_ROWS
FX_ROWS = input_rules.Rows(first + 1, r)
keys = f"C{first + 1}:C{r}"
validate(prm, keys, "Currency", "Three-letter code, e.g. USD, listed once. Add currencies directly below the "
         "last row, with no blank rows.", {"validate": "custom", "value": f"=AND({ccy3(f'C{first + 1}')['value'][1:]},"
                                                      f"{unique(keys)['value'][1:]})"},
         ("Invalid or duplicate currency", "Enter a three-letter code that is not already in the table."))
validate(prm, f"E{first + 1}:E{r}", "FX rate", "Units of this currency per 1 unit of the reporting currency, as "
         "the market quotes it: with EUR, EUR/USD 1.16 is 1.16. The reporting currency itself is 1.",
         {"validate": "custom", "value": f"=AND(ISNUMBER(E{first + 1}),E{first + 1}>0,OR(UPPER(TRIM(C{first + 1}))"
                                         f"<>UPPER(TRIM(ReportingCcy)),E{first + 1}=1))"},
         ("Invalid FX rate", "Enter a number greater than zero; the reporting currency's rate must be 1."))
prm.write(r, 3, f"Add currencies directly below the last row, in the {FX_PAIR_ROWS - len(CCY_NAMES)} spare rows "
          "above (no blank rows in column C). Quote as the market does: with a EUR reporting currency, EUR/USD 1.16 "
          "is entered as 1.16.", F["ref"])
prm.freeze_panes(3, FROZEN_COLS)

# ----------------------------------------------------------------------------
# NETTING SETS
# ----------------------------------------------------------------------------
NS_COLS = [
    ("NettingSetID", 18, "in_txt", "id"),
    ("Counterparty", 58.29, "in_txt", "counterparty"),
    ("Eligible master netting agreement (Y/N)", 12, "in_bool", "mna"),
    ("Settlement ccy (blank = reporting)", 11, "in_ctr", "settlement_ccy"),
    ("Counterparty class (SOV / INST / CORP)", 13, "in_ctr", "class"),
    ("Counterparty CQS (1-6, blank = unrated)", 11, "in_ctr", "cqs"),
    ("SCRA grade (A / A_ENH / B / C)", 11, "in_ctr", "scra"),
    ("Remargin frequency N_R (BD)", 11, "in_int", "remargin_bd"),
    (">5,000 trades or illiquid collateral (Y/N)", 13, "in_bool", "large"),
    ("Margin disputes (Y/N)", 10, "in_bool", "disputes"),
    ("Holding period override (BD)", 11, "in_int", "holding_override"),
    ("0% haircut conditions met (Y/N)", 11, "in_bool", "zero_haircut"),
    ("Risk weight override", 11, "in_pct", "rw_override"),
    ("Regime override (blank = Params)", 11, "in_ctr", "regime"),
]
NS_ROWS = input_rules.NS_ROWS
ns = SHEETS["NettingSets"]
ns.set_tab_color(TAB_IN)
banner(ns, "Netting sets", 2 + len(NS_COLS) - 1)
ns.set_paper(9)
ns.merge_range(2, 2, 2, 2 + len(NS_COLS) - 1, "", F["note_wrap"])
ns.write(2, 2, "One row per netting set. Eligible master netting agreement = Y: all its transactions are netted "
         "(CRE22.62-22.65 / CRR Art. 220); N: each transaction is calculated on its own (CRE22.46 / Art. 223). "
         "An unrated institution needs its SCRA grade. Y in '0% haircut' declares that the conditions of "
         "CRE22.60 / Art. 227 are met.", F["note_wrap"])
ns.set_row(2, 44.1)
ns.set_row(5, 62.1)
HDR_NS = 5
# Text columns keep left-aligned headers; the overrides that bypass the
# risk-weight table or the Params regime are marked red.
NS_OVERRIDES = {"rw_override", "regime"}
for c, (h, w, style, key) in enumerate(NS_COLS):
    ns.set_column(2 + c, 2 + c, w)
    head = "hdr_in" if style == "in_txt" else "hdr_in_ovr" if key in NS_OVERRIDES else "hdr_in_c"
    ns.write(HDR_NS, 2 + c, h, F[head])
name("NettingSets_Header", "NettingSets", HDR_NS, 2)
for i in range(NS_ROWS):
    rr = HDR_NS + 1 + i
    src = FIXTURE["netting_sets"][i] if i < len(FIXTURE["netting_sets"]) else None
    for c, (h, w, style, key) in enumerate(NS_COLS):
        value = src[key] if src else ""
        if value == "" or value is None:
            ns.write_blank(rr, 2 + c, None, F[style])
        else:
            ns.write(rr, 2 + c, value, F[style])
last_ns = HDR_NS + NS_ROWS
def ns_range(col: int) -> str:
    return f"{xl_col_to_name(col)}{HDR_NS + 2}:{xl_col_to_name(col)}{last_ns + 1}"


rng = ns_range
top = HDR_NS + 2
validate(ns, rng(2), "Netting-set ID", "Unique ID of the netting set. Transactions refer to it in their "
         "NettingSetID column.", unique(rng(2)),
         ("Duplicate ID", "This netting-set ID is already used. Enter a unique ID."))
validate(ns, rng(3), "Counterparty", "Name of the counterparty, shown on Results.")
validate(ns, rng(4), "Master netting agreement", "Required. Y: the transactions are netted under an eligible "
         "master netting agreement (CRE22.62-22.65; CRR Art. 220). N: each transaction is calculated on its own "
         "(CRE22.46; Art. 223).", YN, ("Invalid choice", "Choose Y or N."))
validate(ns, rng(5), "Settlement currency", "Currency the netting set settles in; with netting, positions in "
         "other currencies take the currency-mismatch haircut. Blank = the reporting currency. It must be in "
         "the Params FX table.", ccy3(f"F{top}"),
         ("Invalid currency", "Enter a three-letter code from the FX table, or leave blank."))
validate(ns, rng(6), "Counterparty class", "SOV = sovereign, INST = institution, CORP = corporate. Selects "
         "the illustrative risk weight (CRE20; CRR Art. 114, 120-122; only Art. 120 registered). QCCP is refused: CCPs are "
         "out of scope.",
         {"validate": "list", "source": ["SOV", "INST", "CORP"]},
         ("Invalid class", "Choose SOV, INST or CORP."))
validate(ns, rng(7), "Counterparty CQS", "Credit quality step 1 to 6 of the counterparty; blank = unrated.",
         CQS, ("Invalid CQS", "Choose a whole number from 1 to 6, or leave blank."))
validate(ns, rng(8), "SCRA grade", "Unrated institutions only: A, A_ENH (grade A with CET1 >= 14% and leverage "
         "ratio >= 5%), B or C (CRE20.18-20.21; CRR Art. 121; not registered).",
         {"validate": "list", "source": ["A", "A_ENH", "B", "C"]},
         ("Invalid grade", "Choose A, A_ENH, B or C, or leave blank."))
validate(ns, rng(9), "Remargin frequency N_R", "Business days between remargining; blank = 1, daily. Scales "
         "the haircuts (CRE22.59; CRR Art. 226).", {"validate": "integer", "criteria": ">=", "value": 1},
         ("Invalid frequency", "Enter a whole number of business days of 1 or more, or leave blank."))
validate(ns, rng(10), "Large or illiquid", "Y if the netting set had more than 5,000 transactions at any "
         "point in the previous quarter or holds illiquid collateral: holding period 20 business days "
         "(CRE22.58; CRR Art. 285(3)). Blank = N.", YN, ("Invalid choice", "Choose Y or N, or leave blank."))
validate(ns, rng(11), "Margin disputes", "Y after more than two margin-call disputes in the previous two "
         "quarters that lasted longer than the margin period of risk: the holding period is doubled "
         "(CRE22.58; CRR Art. 285(4)). Blank = N.", YN, ("Invalid choice", "Choose Y or N, or leave blank."))
validate(ns, rng(12), "Holding period override", "Optional holding period in business days. It can only "
         "lengthen the regulatory one. Blank = none.", {"validate": "integer", "criteria": ">=", "value": 0},
         ("Invalid override", "Enter a whole number of business days of 0 or more, or leave blank."))
validate(ns, rng(13), "0% haircut conditions", "Y declares that the conditions of CRE22.60 / CRR Art. 227 are "
         "met; the engine checks the ones it can see. Blank = N.", YN,
         ("Invalid choice", "Choose Y or N, or leave blank."))
validate(ns, rng(14), "Risk weight override", "Optional risk weight from 0% to 1250%, used instead of the "
         "risk-weight table. Blank = none.",
         {"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 12.5},
         ("Invalid risk weight", "Enter a percentage from 0% to 1250%, or leave blank."))
validate(ns, rng(15), "Regime override", "CRR for this netting set; blank = the Params Regime. BCBS is "
         "refused.", REGIME, ("Invalid regime", "Choose CRR, or leave blank."))
ns.autofilter(HDR_NS, 2, last_ns, 2 + len(NS_COLS) - 1)
ns.freeze_panes(HDR_NS + 1, max(3, FROZEN_COLS))
ns.set_row(3, 33.95)

# ----------------------------------------------------------------------------
# TRANSACTIONS
# ----------------------------------------------------------------------------
TX_COLS = [
    ("LegID", 13, "in_txt", "leg"),
    ("TransactionID", 13, "in_txt", "tx"),
    ("NettingSetID", 16, "in_txt", "ns"),
    ("Transaction type", 12, "in_ctr", "type"),
    ("Start date", 11, "in_date", "start"),
    ("Maturity date (blank = open)", 11, "in_date", "maturity"),
    ("Side (LENT / RECEIVED)", 11, "in_ctr", "side"),
    ("Asset type", 10, "in_ctr", "asset"),
    ("Issue ID", 17, "in_txt", "issue"),
    ("Issuer type (SOV / INST / CORP / SEC)", 11, "in_ctr", "issuer"),
    ("Issue CQS (1-6, blank = unrated)", 10, "in_ctr", "cqs"),
    ("Security maturity date", 11, "in_date", "sec_maturity"),
    ("Equity listing (MAIN / LISTED / OTHER)", 11, "in_ctr", "listing"),
    ("Fund haircut H10", 10, "in_pct", "fund_h"),
    ("Market value", 15, "in_amt", "mv"),
    ("Currency", 9, "in_ctr", "ccy"),
    ("Comment", 44, "in_txt", "comment"),
]
TX_ROWS = input_rules.TX_ROWS
tx = SHEETS["Transactions"]
tx.set_tab_color(TAB_IN)
banner(tx, "Transactions", 2 + len(TX_COLS) - 1)
tx.write(2, 2, "One row per leg: LENT = given by the bank (E), RECEIVED = received (C).", F["note"])
tx.set_row(2, 33.95)
HDR_TX = 3
tx.set_row(HDR_TX, 51.95)
for c, (h, w, style, _) in enumerate(TX_COLS):
    tx.set_column(2 + c, 2 + c, w)
    tx.write(HDR_TX, 2 + c, h, F["hdr_in" if style == "in_txt" else "hdr_in_c"])
name("Transactions_Header", "Transactions", HDR_TX, 2)
for i in range(TX_ROWS):
    rr = HDR_TX + 1 + i
    src = FIXTURE["legs"][i] if i < len(FIXTURE["legs"]) else None
    for c, (h, w, style, key) in enumerate(TX_COLS):
        value = src[key] if src else ""
        if value == "" or value is None:
            tx.write_blank(rr, 2 + c, None, F[style])
        elif style == "in_date":
            tx.write_datetime(rr, 2 + c, date(value), F[style])
        else:
            tx.write(rr, 2 + c, value, F[style])
last_tx = HDR_TX + TX_ROWS
def tx_range(col: int) -> str:
    return f"{xl_col_to_name(col)}{HDR_TX + 2}:{xl_col_to_name(col)}{last_tx + 1}"


rng = tx_range
top = HDR_TX + 2
validate(tx, rng(2), "Leg ID", "Unique ID of the leg. A row with data but no Leg ID is rejected.",
         unique(rng(2)), ("Duplicate Leg ID", "This Leg ID is already used. Enter a unique ID."))
validate(tx, rng(3), "Transaction ID", "Legs sharing this ID form one transaction, with at least one leg LENT "
         "and one RECEIVED.")
validate(tx, rng(4), "Netting set", "NettingSetID of a row on NettingSets. Every leg of a transaction repeats "
         "it.")
validate(tx, rng(5), "Transaction type", "REPO, REVREPO (reverse repo), SECLEND (securities lent), SECBORROW "
         "(securities borrowed) or MARGINLEND (margin lending). Every leg of a transaction repeats it.",
         {"validate": "list", "source": ["REPO", "REVREPO", "SECLEND", "SECBORROW", "MARGINLEND"]},
         ("Invalid type", "Choose REPO, REVREPO, SECLEND, SECBORROW or MARGINLEND."))
validate(tx, rng(6), "Start date", "Start date of the transaction. Every leg of a transaction repeats it.",
         ANY_DATE, ("Invalid date", "Enter a date."))
validate(tx, rng(7), "Maturity date", "Maturity date of the transaction, not before its start date; blank = "
         "open. Every leg of a transaction repeats it.",
         {"validate": "custom", "value": f"=AND(ISNUMBER(H{top}),H{top}>0,OR(NOT(ISNUMBER(G{top})),H{top}>=G{top}))"},
         ("Invalid maturity date", "Enter a date on or after the start date, or leave blank."))
validate(tx, rng(8), "Side", "LENT: given by the bank (E). RECEIVED: received by the bank (C).",
         {"validate": "list", "source": ["LENT", "RECEIVED"]}, ("Invalid side", "Choose LENT or RECEIVED."))
validate(tx, rng(9), "Asset type", "CASH, DEBT (debt security), EQUITY, GOLD, FUND (collective investment "
         "undertaking) or OTHER.", {"validate": "list", "source": ["CASH", "DEBT", "EQUITY", "GOLD", "FUND", "OTHER"]},
         ("Invalid asset type", "Choose CASH, DEBT, EQUITY, GOLD, FUND or OTHER."))
validate(tx, rng(10), "Issue ID", "Required for every non-cash leg, e.g. the ISIN. Legs of one issue are "
         "netted under a master netting agreement and must describe it the same way.")
validate(tx, rng(11), "Issuer type", "Debt securities only: SOV = sovereign, INST = institution, CORP = "
         "corporate, SEC = securitisation.", {"validate": "list", "source": ["SOV", "INST", "CORP", "SEC"]},
         ("Invalid issuer type", "Choose SOV, INST, CORP or SEC."))
validate(tx, rng(12), "Issue CQS", "Debt securities only: credit quality step 1 to 6 of the issue; blank = "
         "unrated.", CQS, ("Invalid CQS", "Choose a whole number from 1 to 6, or leave blank."))
validate(tx, rng(13), "Security maturity date", "Debt securities only: maturity date of the security, after the "
         "reporting date. It sets the residual-maturity band of the haircut.", ANY_DATE,
         ("Invalid date", "Enter a date."))
validate(tx, rng(14), "Equity listing", "Equities only: MAIN = main index, LISTED = recognised exchange, OTHER "
         "= other equity.", {"validate": "list", "source": ["MAIN", "LISTED", "OTHER"]},
         ("Invalid listing", "Choose MAIN, LISTED or OTHER."))
validate(tx, rng(15), "Fund haircut H10", "Funds only: haircut at 10 business days, by look-through or the "
         "highest haircut of any asset the fund may invest in.", SHARE,
         ("Invalid haircut", "Enter a percentage from 0% to 100%."))
validate(tx, rng(16), "Market value", "Market value of the leg in its currency, above 0. The side gives the "
         "sign.", {"validate": "decimal", "criteria": ">", "value": 0},
         ("Invalid market value", "Enter a number above 0."))
validate(tx, rng(17), "Currency", "Three-letter code of the leg's currency. It must be in the Params FX table.",
         ccy3(f"R{top}"), ("Invalid currency", "Enter a three-letter code from the FX table."))
validate(tx, rng(18), "Comment", "Free text, not read by the engine.")
tx.autofilter(HDR_TX, 2, last_tx, 2 + len(TX_COLS) - 1)
tx.freeze_panes(HDR_TX + 1, max(4, FROZEN_COLS))

# Shading of the inputs the engine rejects (#372): tools/input_rules.py states each rule, the
# Checks message it matches, and the columns that need a validation; tools/check_input_rules.py
# checks the template against it. A conditional format also sees a value that is pasted, which a
# data validation does not.
if [code for code, *_ in PARAMS] != list(input_rules.PARAMETERS):
    raise ValueError("the parameters of Params must be those of tools/input_rules.py, in order")
INPUT_GEOMETRY = input_rules.Geometry(
    netting_sets=input_rules.Rows(HDR_NS + 2, last_ns + 1), transactions=input_rules.Rows(HDR_TX + 2, last_tx + 1),
    haircuts=HC_ROWS, risk_weights=RW_ROWS, fx=FX_ROWS)
for range_name, refers_to in input_rules.range_names(INPUT_GEOMETRY).items():
    wb.define_name(range_name, "=" + refers_to)  # the tables the rules read on another sheet
SHADED_SHEETS = {"NettingSets": ns, "Transactions": tx, "Params": prm}
for shading in input_rules.rules(INPUT_GEOMETRY):
    SHADED_SHEETS[shading.sheet].conditional_format(
        shading.cells, {"type": "formula", "criteria": "=" + shading.at(shading.rows.first), "format": F["cf_input"]})

# ----------------------------------------------------------------------------
# OUTPUT SHEETS
# ----------------------------------------------------------------------------


def output_sheet(title: str, tab_title: str, header_row: int, columns: Sequence[tuple[str, float]], note: str | None,
                 header_name: str, freeze_col: int = 4) -> Any:
    ws = SHEETS[tab_title]
    ws.set_tab_color(TAB_OUT)
    banner(ws, title, 2 + len(columns) - 1)
    if note:
        ws.write(2, 2, note, F["note"])
    ws.set_row(2, 30)
    ws.set_row(header_row, 44.1)
    for c, (h, w) in enumerate(columns):
        ws.set_column(2 + c, 2 + c, w)
        ws.write(header_row, 2 + c, h, F["hdr_out_l"] if c < 2 else F["hdr_out"])
    name(header_name, tab_title, header_row, 2)
    ws.freeze_panes(header_row + 1, max(freeze_col, FROZEN_COLS))
    return ws


RS_COLS = [("NettingSetID", 16), ("Counterparty", 64), ("Regime", 8), ("MNA", 6), ("Transactions used", 11),
           ("Legs used", 8), ("Holding period T_M (BD)", 9), ("Remargin N_R (BD)", 9), ("Haircut scale", 9),
           ("Sum E (lent)", 15), ("Sum C (received)", 15), ("Net exposure", 13), ("Gross exposure", 13),
           ("N (issues)", 7), ("0.4 x net", 13), ("0.6 x gross / sqrt(N)", 13), ("FX term", 13), ("E* (EAD)", 15),
           ("Exposure class", 9), ("Risk weight key", 16), ("Risk weight (illustrative)", 11),
           ("RWA (illustrative)", 15), ("Own funds requirement (illustrative)", 15), ("Status", 40)]
HDR_RS = 5
res = output_sheet("Results", "Results", HDR_RS, RS_COLS, None, "Results_Header")
res.write(3, 2, "No results yet: press Run SFT.", F["runinfo"])
name("Results_RunInfo", "Results", 3, 2)
res.write(2, 2, "Withheld netting sets (INVALID, INCOMPLETE) are shaded; totals add VALID netting sets. "
          "The risk weight, RWA and own funds are illustrative: only E* is supported.", F["note"])

# Out of date (#373). A completed run copies the inputs it read into hidden columns of Results, to the right of
# the table (M_Sheets.StoreRunInputs): the netting sets, the transactions (the comment aside) and the Params sheet,
# each from its first data row down to the last row the sheet uses, a text as "T:" and the text, so that no ID
# made of digits becomes a number, an error value as "E:". It writes in Inputs_AtRun how many rows of each it
# copied. One array formula per input column counts, by formula, the cells of that window that differ from the
# copy, a number by value, a text exactly (EXACT tells the case), a Boolean, a number and a text always apart,
# and the cells filled below it; the status line adds them, so it holds with macros disabled, and shows nothing
# until a copy is kept. The window starts on the row below the header, which a row inserted as the first data row
# does not move (row 1 on Params), and is sized by the run, so that rows inserted into a table, as the sheets
# allow, are compared too.
FP_FIRST_COL = 2 + len(RS_COLS) + 2  # two blank columns after the table
FP_SNAP_COL = FP_FIRST_COL + len(NS_COLS) + len(TX_COLS) + 2  # the copy, after the counts


def fp_rows(index: int) -> str:
    """The rows of a block the last run copied, at least 1."""
    return f"MAX(1,Results!${xl_col_to_name(FP_FIRST_COL + index)}$2)"


def fp_window(sheet: str, first_col: int, last_col: int, header_row: int | None, rows: str) -> tuple[str, str]:
    """A block of an input sheet as large as its copy, from the row below its header (row 1 without a header),
    as the run reads it; and the rest of its columns below it."""
    cols = f"${xl_col_to_name(first_col)}:${xl_col_to_name(last_col)}"
    anchor = "1" if header_row is None else f"ROW({sheet}!${xl_col_to_name(first_col)}${header_row})+1"
    width = last_col - first_col + 1
    window = (f"INDEX({sheet}!{cols},{anchor},1):"
              f"INDEX({sheet}!{cols},{anchor}+{rows}-1,{width})")
    below = (f"INDEX({sheet}!{cols},{anchor}+{rows},1):"
             f"INDEX({sheet}!{cols},ROWS({sheet}!{cols}),{width})")
    return window, below


def fp_copy(first_col: int, cols: int, rows: str) -> str:
    """The copy of a block: as many rows as the run copied."""
    whole = f"Results!${xl_col_to_name(first_col)}:${xl_col_to_name(first_col + cols - 1)}"
    return f"INDEX({whole},1,1):INDEX({whole},{rows},{cols})"


def fp_changes(live: str, copy: str, below: str) -> str:
    """The cells of a block that differ from their copy, and those filled below it (an array formula)."""
    a, b = live, copy
    same = (f'IF(ISERROR({a}),--({b}<>"E:"),IF(ISLOGICAL({a})<>ISLOGICAL({b}),1,IF(ISNUMBER({a})<>ISNUMBER({b}),1,'
            f'IF(ISNUMBER({a})+ISLOGICAL({a}),--({a}<>{b}),--NOT(EXACT(IF(ISTEXT({a}),"T:"&{a},""),{b}&""))))))')
    return f"{{=SUM(IFERROR({same},1))+IFERROR(COUNTA({below}),0)}}"


FP_BLOCKS: list[tuple[str, int | None, int]] = [
    ("NettingSets", HDR_NS + 1, len(NS_COLS)),  # the header row, counted from 1
    ("Transactions", HDR_TX + 1, len(TX_COLS) - 1),  # the comment is the last column
    ("Params", None, FX_HIDDEN_COL - 1)]  # from row 1


def fp_blocks() -> int:
    """Write the counts and name the copies; return the column after the last count."""
    count, snap = FP_FIRST_COL, FP_SNAP_COL
    for index, (sheet, header_row, cols) in enumerate(FP_BLOCKS):
        rows = fp_rows(index)
        wb.define_name(f"Inputs_AtRun_{sheet}",
                       f"=Results!${xl_col_to_name(snap)}:${xl_col_to_name(snap + cols - 1)}")
        if sheet == "Params":  # one count for the whole sheet
            live, below = fp_window(sheet, 2, 1 + cols, header_row, rows)
            res.write_array_formula(0, count, 0, count, fp_changes(live, fp_copy(snap, cols, rows), below), None, 0)
            wb.define_name("Inputs_Params", f"=Params!$C$1:${xl_col_to_name(1 + cols)}$1")
            count += 1
        else:
            for c in range(cols):
                live, below = fp_window(sheet, 2 + c, 2 + c, header_row, rows)
                res.write_array_formula(0, count, 0, count, fp_changes(live, fp_copy(snap + c, 1, rows), below),
                                        None, 0)
                count += 1
        snap += cols
    res.set_column(FP_FIRST_COL, snap - 1, 4, None, {"hidden": True})
    return count


fp_count = fp_blocks()
wb.define_name("Inputs_Changes", f"=Results!${xl_col_to_name(FP_FIRST_COL)}$1:${xl_col_to_name(fp_count - 1)}$1")
wb.define_name("Inputs_AtRun", f"=Results!${xl_col_to_name(FP_FIRST_COL)}$2:"
                               f"${xl_col_to_name(FP_FIRST_COL + len(FP_BLOCKS) - 1)}$2")
res.write_formula(4, 2, '=IF(COUNT(Inputs_AtRun)=0,"",IF(SUM(Inputs_Changes)=0,'
                  '"Results current: the inputs, tables and parameters are as the last run read them.",'
                  '"OUT OF DATE: an input, a table or a parameter changed after the last run; press Run SFT."))',
                  F["runinfo"], "")
name("Results_Status", "Results", 4, 2)
res.conditional_format(4, 2, 4, 2 + len(RS_COLS) - 1, {"type": "formula", "criteria": '=LEFT($C$5,11)="OUT OF DATE"',
                                                      "format": F["cf_bad"]})


def table_rows(header_row: int, columns: Sequence[tuple[str, float]]) -> str:
    """Address of a table's data rows, from its header row to row 100000."""
    return str(xl_rowcol_to_cell(header_row + 1, 2)) + ":" + str(xl_rowcol_to_cell(99999, 2 + len(columns) - 1))


def table_column(header_row: int, columns: Sequence[tuple[str, float]], header: str) -> str:
    """First data cell of a table column, found by its header, with the column absolute."""
    col = 2 + [h for h, _ in columns].index(header)
    return str(xl_rowcol_to_cell(header_row + 1, col, col_abs=True))


status = table_column(HDR_RS, RS_COLS, "Status")
withheld = f'=OR(LEFT({status},7)="INVALID",LEFT({status},10)="INCOMPLETE")'
res.conditional_format(table_rows(HDR_RS, RS_COLS), {"type": "formula", "criteria": withheld, "format": F["cf_bad"]})

PS_COLS = [("NettingSetID", 16), ("Kind", 13), ("Position", 18), ("Asset type / transaction type", 12),
           ("Currency", 9), ("Legs", 6), ("Holding period T_M (BD)", 9), ("Lent / posted (E)", 15),
           ("Received / held (C)", 15), ("Net E_s = E - C", 15), ("H (scaled) / Hfx", 10), ("E_s x H_s", 13),
           ("|E_s| x H_s", 13), ("Counted in N / currency role", 13), ("FX term", 13), ("E x (1 + H)", 15),
           ("C x (1 - H - Hfx)", 15), ("E* (transaction)", 15)]
output_sheet("Positions", "Positions", 4, PS_COLS,
             "Each VALID netting set: with netting, one row per security issue and per currency; without "
             "netting, one row per transaction (single-transaction formula).", "Positions_Header")

LC_COLS = [("LegID", 13), ("TransactionID", 13), ("NettingSetID", 16), ("Status", 13), ("Transaction type", 11),
           ("Side", 10), ("Asset type", 9), ("Haircut key", 22), ("Eligible", 8), ("Residual maturity (years)", 10),
           ("Value (rep ccy)", 15), ("Signed value (E +, C -)", 15), ("H10", 9), ("Holding period T_M (BD)", 9),
           ("Scale", 8), ("H", 10), ("Hfx (no netting)", 10), ("Adjusted value", 15), ("Regime", 8),
           ("Messages", 70)]
output_sheet("Leg-level calculation", "LegCalc", 4, LC_COLS,
             "Every leg with its haircut; excluded legs show the reason in Messages.", "LegCalc_Header")

# Code, Field and Origin (#373): the stable code of the rule (docs/CHECK_CODES.md), the input column or parameter
# concerned and the procedure that raised the line; the filter covers the header and the rows below it.
CK_COLS = [("Severity", 14.86), ("Sheet", 15.86), ("Row", 7), ("Reference", 34.71), ("Message", 174),
           ("Code", 24), ("Field", 30), ("Origin", 34)]
HDR_CK = 4
CK_FILTER_ROWS = 50000  # rows the filter covers, as on the reconciliation sheets
ck = output_sheet("Checks", "Checks", HDR_CK, CK_COLS,
                  "ERROR: input rejected; the netting set's E* is withheld (INCOMPLETE or INVALID) or the run "
                  "stops. WARNING: accepted with an assumption. INFO: information only. Filter by Code: "
                  "docs/CHECK_CODES.md lists every code.", "Checks_Header", 3)
for c, (h, _width) in enumerate(CK_COLS):
    if h in ("Message", "Code", "Field", "Origin"):
        ck.write(HDR_CK, 2 + c, h, F["hdr_out_l"])
ck.autofilter(HDR_CK, 2, HDR_CK + CK_FILTER_ROWS, 2 + len(CK_COLS) - 1)
severity = table_column(HDR_CK, CK_COLS, "Severity")
ck.conditional_format(table_rows(HDR_CK, CK_COLS), {"type": "formula", "criteria": f'={severity}="ERROR"',
                                                    "format": F["cf_bad"]})
ck.conditional_format(table_rows(HDR_CK, CK_COLS), {"type": "formula", "criteria": f'={severity}="WARNING"',
                                                    "format": F["cf_warn"]})

# ----------------------------------------------------------------------------
# TEST CATALOGUE
# ----------------------------------------------------------------------------
MEASURES: dict[str, tuple[str, str, float | None]] = {  # measure: (Results header, expected key, tolerance)
    "E*": ("E* (EAD)", "e_star", 0.01), "RWA": ("RWA (illustrative)", "rwa", 0.01),
    "Own funds": ("Own funds requirement (illustrative)", "own_funds", 0.01), "Status": ("Status", "status", None),
    "Holding period": ("Holding period T_M (BD)", "holding_bd", 1e-9), "N": ("N (issues)", "n", 0),
    "Net exposure": ("Net exposure", "net", 0.01), "Gross exposure": ("Gross exposure", "gross", 0.01),
    "FX term": ("FX term", "fx_term", 0.01), "Risk weight": ("Risk weight (illustrative)", "rw", 1e-12),
    "Risk weight key": ("Risk weight key", "rw_key", None),
}
assert all(header in [h for h, _ in RS_COLS] for header, _, _ in MEASURES.values())
tc = SHEETS["TestCatalogue"]
tc.set_tab_color(TAB_TEST)
banner(tc, "Test catalogue", 10)
for c, w in enumerate([12, 20.57, 8, 18.71, 23.57, 18, 12.57, 14.86, 64.86]):
    tc.set_column(2 + c, 2 + c, w)
tc.write(2, 2, "Expected values from tests/derivations/sft_reference.py (an independent implementation of the "
         "same specification) against Results after Run SFT. Class ILLUSTRATIVE: no published worked example "
         "exists for these portfolios.", F["note"])
tc.set_row(2, 30)
tc.set_row(5, 33.95)
HEAD = ["TestID", "NettingSetID", "Regime", "Measure", "Expected", "Calculated", "Tolerance", "Result", "Source"]
for c, h in enumerate(HEAD):
    tc.write(5, 2 + c, h, F["hdr_out_l"] if c < 2 else F["hdr_out"])
rows: list[tuple[str, str, str, Any]] = []
for nsid, res_ in EXPECTED.items():
    if "e_star" not in res_:
        rows.append((nsid, res_["regime"], "Status", res_["status"]))
        continue
    for m in ["E*", "RWA", "Own funds", "Status", "Holding period", "Risk weight", "Risk weight key"]:
        rows.append((nsid, res_["regime"], m, res_[MEASURES[m][1]]))
    if "n" in res_:
        for m in ["Net exposure", "Gross exposure", "N", "FX term"]:
            rows.append((nsid, res_["regime"], m, res_[MEASURES[m][1]]))
r = 6
num = fmt(font_size=10, num_format="#,##0.00", align="center")
# Tolerances down to 1E-12: General shows them as written, not as 0.00.
tol_fmt = fmt(font_size=10, num_format="General", align="center")
# A long expected text, such as an INCOMPLETE status, wraps on two lines.
txt_wrap = fmt(font_size=10, num_format="@", align="center", text_wrap=True)
for k, (nsid, regime, measure, expected) in enumerate(rows, 1):
    header, _, tol = MEASURES[measure]
    tc.write(r, 2, f"SFT-{k:03d}", F["out_txt"])
    tc.write(r, 3, nsid, F["out_txt"])
    tc.write(r, 4, regime, F["out_txt_c"])
    tc.write(r, 5, measure, F["out_txt"])
    long_text = isinstance(expected, str) and len(expected) > 20
    if long_text:
        tc.set_row(r, 26.1)
    tc.write(r, 6, expected, num if isinstance(expected, (int, float)) else txt_wrap if long_text else F["out_txt_c"])
    # Row by netting-set ID in the first column, column by header text, both
    # from Results_Header; "~" keeps * and ? of a header literal for MATCH.
    pattern = header.replace("~", "~~").replace("*", "~*").replace("?", "~?")
    calc = (f'=IFERROR(INDEX(Results!$A:$XFD,MATCH($D{r + 1},INDEX(Results!$A:$XFD,0,COLUMN(Results_Header)),0),'
            f'MATCH("{pattern}",INDEX(Results!$A:$XFD,ROW(Results_Header),0),0)),"")')
    tc.write_formula(r, 7, calc, num if tol is not None else txt_wrap if long_text else F["out_txt_c"], "")
    if tol is None:
        tc.write(r, 8, "exact", F["out_txt_c"])
        res_f = f'=IF(H{r + 1}="","NOT RUN",IF(H{r + 1}=G{r + 1},"PASS","FAIL"))'
    else:
        tc.write(r, 8, tol, tol_fmt)
        res_f = (f'=IF(H{r + 1}="","NOT RUN",IF(ISNUMBER(H{r + 1}),IF(ABS(H{r + 1}-G{r + 1})<=I{r + 1},'
                 f'"PASS","FAIL"),"FAIL"))')
    tc.write_formula(r, 9, res_f, F["out_txt"], "NOT RUN")
    tc.write(r, 10, "tests/derivations/prototype/demo-portfolio.expected.json", F["ref"])
    r += 1
last_tc = r
tc.write_formula(3, 2, f'=COUNTIF(J7:J{last_tc},"PASS")&" of "&COUNTA(C7:C{last_tc})&" tests PASS; "&'
                       f'COUNTIF(J7:J{last_tc},"FAIL")&" FAIL; "&COUNTIF(J7:J{last_tc},"NOT RUN")&" NOT RUN"',
                 fmt(font_size=11, bold=True, font_color=NAVY), "")
tc.conditional_format(f"J7:J{last_tc}", {"type": "cell", "criteria": "==", "value": '"PASS"', "format": F["cf_pass"]})
tc.conditional_format(f"J7:J{last_tc}", {"type": "cell", "criteria": "==", "value": '"FAIL"', "format": F["cf_fail"]})
tc.freeze_panes(6, max(4, FROZEN_COLS))

# ----------------------------------------------------------------------------
# FORMULA TEST
# ----------------------------------------------------------------------------
ft = SHEETS["FormulaTest"]
ft.set_tab_color(TAB_TEST)
banner(ft, "Formula tests", 7)
for c, w in enumerate([10, 60, 20, 20, 15, 72.29]):
    ft.set_column(2 + c, 2 + c, w)
ft.write(2, 2, "Each row calls one SFT_* function; Result compares it with a hand-calculated value within the "
         "tolerance. The cells show #NAME? until the VBA modules are imported.", F["note"])
ft.set_row(2, 30)
ft.write(3, 2, "Tolerance", F["code"])
ft.write(3, 3, 1e-9, fmt(font_size=9, bg_color=INPUT, border=1, border_color=GREY, num_format="0.0E+00"))
validate(ft, "D4", "Tolerance", "Largest difference between Value and Expected for which a test passes.",
         {"validate": "decimal", "criteria": ">=", "value": 0}, ("Invalid tolerance", "Enter a number of 0 or more."))
wb.define_name("FormulaTest_Tolerance", "='FormulaTest'!$D$4")
ft.set_row(5, 30)
for c, h in enumerate(["TestID", "Formula", "Value", "Expected", "Result", "Hand calculation"]):
    ft.write(5, 2 + c, h, F["hdr_out_l"] if c < 2 else F["hdr_out"])
TESTS = [
    ("SFT_HoldingPeriod(5)", 5, "repo-style minimum"),
    ("SFT_HoldingPeriod(5,TRUE)", 20, "large or illiquid netting set"),
    ("SFT_HoldingPeriod(5,TRUE,TRUE)", 40, "20 doubled for disputes"),
    ("SFT_HoldingPeriod(10,FALSE,FALSE,15)", 15, "override lengthens"),
    ("SFT_HoldingPeriod(10,FALSE,FALSE,7)", 10, "override never shortens"),
    ("SFT_HoldingPeriod(0)", "#NUM!", "minimum below 1"),
    ("SFT_HoldingPeriod(9E+307,FALSE,TRUE)", "#NUM!", "doubled beyond the range of a number"),
    ("SFT_ScaledHaircut(0.02,5)", 0.02 * (5 / 10) ** 0.5, "0.02 x sqrt(5/10): Art. 224 5-day column 1.414%"),
    ("SFT_ScaledHaircut(0.04,20,3)", 0.04 * (22 / 10) ** 0.5, "0.04 x sqrt((3+20-1)/10)"),
    ("SFT_ScaledHaircut(0.08,10)", 0.08, "Hfx at 10 days"),
    ("SFT_ScaledHaircut(0.02,0)", "#NUM!", "holding period below 1"),
    ("SFT_ExposureSingle(100,0,102,0.02)", 100 - 102 * 0.98, "100 - 102 x 0.98"),
    ("SFT_ExposureSingle(100,0,102,0.02,0.08)", 100 - 102 * 0.90, "100 - 102 x (1 - 0.02 - 0.08)"),
    ("SFT_ExposureSingle(100,0,120,0.02)", 0, "over-collateralised: floored at 0"),
    ("SFT_ExposureSingle(-1,0,1,0)", "#NUM!", "negative E"),
    ("SFT_NetExposure({100,-50},{0.02,0.04})", 0, "|100 x 0.02 - 50 x 0.04|"),
    ("SFT_GrossExposure({100,-50},{0.02,0.04})", 4, "100 x 0.02 + 50 x 0.04"),
    ("SFT_GrossExposure({TRUE},{0.1})", "#VALUE!", "TRUE is not a number"),
    ("SFT_IssueCount({100,-50,5})", 2, "5 < 100 / 10 is not counted"),
    ("SFT_IssueCount({100,-50,10})", 3, "10 = 100 / 10 is counted"),
    ("SFT_IssueCount({0,0})", 0, "no position"),
    ("SFT_IssueCount({TRUE,5})", "#VALUE!", "TRUE is not a number"),
    ("SFT_ExposureNetted(100,102,2.04,2.04,1)", 100 - 102 + 2.04, "N = 1: equals the single formula"),
    ("SFT_ExposureNetted(0,0,1,4,4,0.5)", 0.4 + 0.6 * 4 / 2 + 0.5, "0.4 x 1 + 0.6 x 4 / sqrt(4) + 0.5"),
    ("SFT_ExposureNetted(0,0,0,1,0)", "#NUM!", "gross > 0 with N = 0"),
    ("SFT_CapitalRequirement(1000000,0.2)", 16000, "1,000,000 x 20% x 8%"),
    ("SFT_CapitalRequirement(1000000,0.2,1)", 200000, "RWA"),
    ("SFT_CapitalRequirement(1,13)", "#NUM!", "risk weight above 1250%"),
]
r = 6
for k, (formula, expected, note) in enumerate(TESTS, 1):
    ft.write(r, 2, f"F-{k:02d}", F["out_txt"])
    ft.write_string(r, 3, "=" + formula, F["out_txt"])
    # A dynamic-array formula: Excel shows a plain formula calling a UDF as
    # =@SFT_..., since the function might return an array.
    ft.write_dynamic_array_formula(r, 4, r, 4, "=" + formula, fmt(font_size=10, num_format="0.000000000"), "")
    ft.write(r, 5, expected, fmt(font_size=10, num_format="0.000000000", align="right") if not isinstance(expected, str)
             else F["out_txt_r"])
    rr = r + 1
    ft.write_formula(r, 6, f'=IF(ISERROR(E{rr}),IF(F{rr}="#NUM!",IF(ERROR.TYPE(E{rr})=6,"PASS","FAIL"),'
                           f'IF(F{rr}="#VALUE!",IF(ERROR.TYPE(E{rr})=3,"PASS","FAIL"),"FAIL")),'
                           f'IF(ISNUMBER(F{rr}),IF(ABS(E{rr}-F{rr})<=FormulaTest_Tolerance,"PASS","FAIL"),"FAIL"))',
                     F["out_txt_c"], "")
    ft.write(r, 7, note, F["ref"])
    r += 1
ft.write_formula(3, 5, f'=COUNTIF(G7:G{r},"PASS")&" of "&COUNTA(C7:C{r})&" PASS"',
                 fmt(font_size=11, bold=True, font_color=NAVY, align="left"), "")
ft.conditional_format(f"G7:G{r}", {"type": "cell", "criteria": "==", "value": '"PASS"', "format": F["cf_pass"]})
ft.conditional_format(f"G7:G{r}", {"type": "cell", "criteria": "==", "value": '"FAIL"', "format": F["cf_fail"]})
ft.freeze_panes(6, FROZEN_COLS)

# ----------------------------------------------------------------------------
# BASEL VS CRR
# ----------------------------------------------------------------------------
bc = SHEETS["Basel_vs_CRR"]
bc.set_tab_color(TAB_DOC)
banner(bc, "Basel vs CRR", 7)
BVC_WIDTHS = [22, 46, 46, 30, 46, 26]
for c, w in enumerate(BVC_WIDTHS):
    bc.set_column(2 + c, 2 + c, w)
bc.merge_range(2, 2, 2, 7, "Basel CRE22 (effective 1 January 2023), CRE20 and CRE54 against the consolidated CRR of "
         "26.06.2026. Checked against the registered copies (#197, #173, #371): CRE22, CRE54, CRE56 and CRR Art. 120, "
         "192-227 and 285 only; CRE20 and CRR Art. 92, 114, 121, 122, 271 and 306 are not registered.", F["note_wrap"])
bc.set_row(2, 30)
bc.set_row(4, 33.95)
for c, h in enumerate(["Topic", "BCBS (Basel framework)", "EU CRR", "Same in both?", "Workbook treatment",
                       "References"]):
    bc.write(4, 2 + c, h, F["hdr_in_c" if c == 3 else "hdr_in"])
BVC = [
    ("Exposure method", "Comprehensive approach with supervisory haircuts; VaR models and IMM as alternatives; "
     "SA-CCR does not apply to SFTs.", "Financial collateral comprehensive method with supervisory volatility "
     "adjustments (Art. 223(6); Art. 225, own estimates, is deleted); VaR and IMM as alternatives.", "Yes",
     "Supervisory haircuts only.", "CRE22.40-22.65, CRE51.8; CRR Art. 220-227 (Art. 271(1) not registered)"),
    ("Haircut table", "10-day haircuts by rating, residual maturity and issuer (sovereign, other, "
     "securitisation).", "Art. 224 Table 1 with 20-, 10- and 5-day columns; the 10-day column equals CRE22.49 "
     "since CRR3. The 20- and 5-day columns are the 10-day values times sqrt(2) and sqrt(1/2), rounded to "
     "three decimals.", "Yes", "One H10 table on Params, scaled by the holding period.", "CRE22.49; Art. 224 Table 1"),
    ("Equities and gold", "Main index 20%, other listed 30%, gold 20%.", "Table 3: main index 20%, other "
     "listed 30%, gold 20% (10-day).", "Yes", "Rows EQUITY_MAIN, EQUITY_LISTED, GOLD.",
     "CRE22.45, 22.49; Art. 197(1)(f)-(g), 198(1)(a), 224 Table 3"),
    ("Currency mismatch", "Hfx 8% at 10 days.", "Table 4: 8% at 10 days.", "Yes", "FXHaircut, scaled; "
     "netting uses the settlement currency of the agreement.", "CRE22.52, 22.65; Art. 220(3), 224 Table 4"),
    ("Holding periods", "5 BD repo-style, 10 BD other capital market, 20 BD secured lending; 10 BD when a "
     "netting set mixes repo-style and other capital market transactions.", "5, 10 and 20 BD; aligned with "
     "the margin period of risk of Art. 285(2)-(4) for large or illiquid netting sets.", "Yes, except the "
     "mixed rule", "The longer minimum (10) for a mixed netting set with an eligible MNA; "
     "without one, each transaction takes its own. Secured lending out of scope.", "CRE22.57-22.58; Art. 192(3), 224(2)"),
    ("20-day holding period and disputes", "More than 5,000 trades, illiquid collateral; doubled after more "
     "than two disputes.", "Through Art. 224(2) and 285(3)-(4): 20 BD after more than 5,000 trades during a quarter (for the "
     "following quarter) or with illiquid collateral; at least double after more than two disputes over the "
     "two preceding quarters lasting longer than the applicable margin period of risk.", "Yes, except the "
     "period against which disputes are measured", "Flags on NettingSets.",
     "CRE22.58; Art. 224(2), 285(3)-(4)"),
    ("Scaling", "H = H10 x sqrt((N_R + T_M - 1) / 10).", "H = H_M x sqrt((N_R + T_M - 1) / T_M), with H_M "
     "the T_M column.", "Yes, to the rounding of the printed 5- and 20-day columns (at most 0.000447 percentage points)", "SFT_ScaledHaircut.", "CRE22.59; Art. 226"),
    ("Netting formula", "E* = max(0, sum E - sum C + 0.4 net + 0.6 gross / sqrt(N) + FX), N excluding issues "
     "below one tenth of the largest.", "Same formula since CRR3; a group of securities also shares its liquidation period, and the sums run "
     "to N.", "Yes, except the groups by liquidation period and the range of the sums (assumptions 10 and 12 of "
     "PROTOTYPE.md)", "SFT_ExposureNetted; commodities out of scope.", "CRE22.64-22.65; Art. 220(3), (5)"),
    ("Non-eligible securities lent", "Haircut 30%.", "Haircut of non-main-index listed equities (30%).", "Yes",
     "NonEligibleHaircut; non-eligible collateral received is not recognised.", "CRE22.54; Art. 224(4)"),
    ("Funds", "Highest haircut of any security the fund can invest in, or look-through.", "Weighted average "
     "of the underlying, or the highest when unknown.", "Yes", "Entered as Fund haircut H10; the conditions of Art. 198(1)(b) are taken as met.",
     "CRE22.45, 22.49; Art. 198(1)(b), 224(5)"),
    ("0% haircut", "Repo-style transactions with core market participants meeting the conditions.",
     "Art. 227 conditions.", "No: CRE22.36(8) has no counterpart in Art. 227(2), and Art. 227(3) lists the core "
     "market participants that CRE22.37 leaves to the national supervisor", "Declared per netting set; "
     "observable conditions checked, with daily remargining and one currency over the netting set, stricter "
     "than Art. 227(2)(b)-(c) (assumption 6 of PROTOTYPE.md).",
     "CRE22.60, 22.36-22.37; Art. 227"),
    ("Haircut floors", "Minimum haircut floors for non-centrally cleared SFTs with some counterparties.",
     "Not in the consolidated text.", "No", "Not implemented.", "CRE56"),
    ("Institution risk weights", "ECRA 20/30/50/100/150; short-term 20/20/20/50/150; SCRA 40 (30) / 75 / "
     "150, short-term 20/50/150; original maturity of 3 months or less.", "Art. 120: 20/30/50/100/100/150; "
     "original maturity of 3 months or less 20/20/20/50/50/150. Art. 121, not registered.", "Not checked: CRE20 "
     "is not registered", "Illustrative RW_Table, rated weights equal to Art. 120; short-term only when every "
     "transaction qualifies; no short-term credit assessment (Art. 120(3)); the SCRA sovereign floor is not applied.",
     "CRE20.18-20.21 (not registered); Art. 120; Art. 121 (not registered)"),
    ("Corporate and sovereign risk weights", "Sovereigns 0/20/50/100/150; corporates 20/50/75/100/150, "
     "unrated 100%.", "Art. 114, 122, not registered.", "Not checked", "Illustrative RW_Table; transitional and "
     "output-floor treatments not modelled.", "CRE20.7, CRE20 corporates; Art. 114, 122 (not registered)"),
    ("QCCP", "2% on trade exposures of a clearing member.", "Art. 306(1)(a), not registered.", "Not checked", "Refused: "
     "exposures to CCPs are out of scope.", "CRE54.7; Art. 306(1)(a) (not registered)"),
    ("Capital requirement", "Total capital at least 8% of RWA.", "Art. 92(1)(c), not registered.", "Not checked", "CapitalRatio, "
     "illustrative; buffers and Pillar 2 not included.", "RBC20.1; Art. 92(1)(c) (not registered)"),
]
r = 5
for row in BVC:
    # Three lines of 9 points as before; more where a cell needs them (about 1.2 characters per width unit).
    lines = max(-(-len(v) // int(w * 1.2)) for v, w in zip(row, BVC_WIDTHS, strict=True))
    bc.set_row(r, max(39.95, 12.5 * lines + 2.45))
    for c, v in enumerate(row):
        bc.write(r, 2 + c, v, F["rd_k"] if c == 0 else F["rd_v_c"] if c == 3 else F["rd_v"])
    r += 1
bc.freeze_panes(5, FROZEN_COLS)

# ----------------------------------------------------------------------------
# BANK SHEETS AND RECONCILIATION
# ----------------------------------------------------------------------------
# Figures supplied from outside, compared after each completed run by
# M_Reconcile and CORE_Reconcile (src/core/CORE_Config.bas, RECONCILIATION):
# one input sheet per level, with its amount scale and tolerances in three
# named cells above the table, one output sheet per level and a summary of
# formulas that follows the filters of the two output sheets.
F["in_fig"] = fmt(font_size=9, bg_color=INPUT, border=1, border_color=GREY, num_format="#,##0.00")
# General, not a format with optional decimals such as 0.####, which Excel shows with a trailing separator ("1,")
# for a whole number; the tolerances centred, as the scale.
F["in_scale"] = fmt(font_size=9, bg_color=INPUT, border=1, border_color=GREY, num_format="General", align="center")
F["in_tol"] = fmt(font_size=9, bg_color=INPUT, border=1, border_color=GREY, num_format="#,##0.00", align="center")
F["set_label"] = fmt(font_size=9, font_color="#595959")
F["rows"] = fmt(font_size=10, italic=True, font_color="#7F6000", num_format='0 "row(s)"', align="right")
HDR_BANK = 7
BANK_SETTINGS = [
    ("Scale", 1, "in_scale", "Amount scale: units of the reporting currency per bank amount (1 = units, 1,000 = "
     "thousands, 1,000,000 = millions). N, a count, is not scaled.",
     {"validate": "decimal", "criteria": ">", "value": 0}, ("Invalid scale", "Enter a number above 0.")),
    ("AbsTol", 1, "in_tol", "Absolute tolerance, in units of the reporting currency.",
     {"validate": "decimal", "criteria": ">=", "value": 0}, ("Invalid tolerance", "Enter a number of 0 or more.")),
    ("RelTol", 0.01, "in_pct", "Relative tolerance, as a share of the bank figure. A figure matches when its "
     "difference is within the absolute or the relative tolerance.",
     {"validate": "decimal", "criteria": ">=", "value": 0}, ("Invalid tolerance", "Enter a percentage of 0 or more.")),
]
BANK_NS_COLS = [("NettingSetID", 16, "in_txt"), ("Sum E (lent)", 15, "in_fig"), ("Sum C (received)", 15, "in_fig"),
                ("Net exposure", 13, "in_fig"), ("Gross exposure", 13, "in_fig"), ("N (issues)", 8, "in_gen"),
                ("0.4 x net", 13, "in_fig"), ("0.6 x gross / sqrt(N)", 13, "in_fig"), ("FX term", 13, "in_fig"),
                ("E* (EAD)", 15, "in_fig"), ("Comment", 44, "in_txt")]
BANK_TX_COLS = [("TransactionID", 14, "in_txt"), ("NettingSetID", 16, "in_txt"),
                ("Lent / posted (E)", 15, "in_fig"), ("Received / held (C)", 15, "in_fig"),
                ("E x (1 + H)", 15, "in_fig"), ("C x (1 - H - Hfx)", 15, "in_fig"), ("E* (transaction)", 15, "in_fig"),
                ("Comment", 44, "in_txt")]


def reach_help(ws: Any, last_col: int, widths: Sequence[float]) -> int:
    """The last column of the title bands of a sheet whose columns C onwards have these widths: spare
    columns of width 12 past them until the bands reach 210 units (1,470 px at 7 px a unit, the
    narrowest a column comes out), so that every sheet shows the same bands."""
    units = NAV_COL_WIDTH + GUTTER_WIDTH + sum(widths)
    while units < 210:
        last_col += 1
        units += 12
        ws.set_column(last_col, last_col, 12)
    return last_col


def bank_sheet(tab: str, title: str, prefix: str, columns: Sequence[tuple[str, float, str]], rows: int,
               note: str, id_prompt: str) -> None:
    """An input sheet of external figures: its three settings above a table of rows rows."""
    ws = SHEETS[tab]
    ws.set_tab_color(TAB_IN)
    banner(ws, title, reach_help(ws, 2 + len(columns) - 1, [w for _, w, _ in columns]))
    ws.write(2, 2, note, F["note"])
    ws.set_row(2, 30)
    for k, (key, value, style, prompt, rule, error) in enumerate(BANK_SETTINGS):
        ws.write(3 + k, 2, value, F[style])
        ws.write(3 + k, 3, prompt, F["set_label"])
        name(f"{prefix}_{key}", tab, 3 + k, 2)
        validate(ws, xl_rowcol_to_cell(3 + k, 2), {"Scale": "Amount scale", "AbsTol": "Absolute tolerance",
                                                    "RelTol": "Relative tolerance"}[key], prompt, rule, error)
    # The load cell: what the last Import file loaded (#366); empty until then, and after Clear bank figures.
    ws.write_blank(HDR_BANK - 1, 2, None, F["note"])
    name(f"{prefix}_LoadInfo", tab, HDR_BANK - 1, 2)
    ws.set_row(HDR_BANK, 44.1)
    for c, (h, w, style) in enumerate(columns):
        ws.set_column(2 + c, 2 + c, w)
        ws.write(HDR_BANK, 2 + c, h, F["hdr_in" if style == "in_txt" else "hdr_in_c"])
    name(f"{tab}_Header", tab, HDR_BANK, 2)
    for i in range(rows):
        for c, (_, _, style) in enumerate(columns):
            ws.write_blank(HDR_BANK + 1 + i, 2 + c, None, F[style])
    first = HDR_BANK + 2
    last = HDR_BANK + 1 + rows
    validate(ws, f"C{first}:C{last}", columns[0][0], id_prompt)
    figures = f"{xl_col_to_name(2 + (2 if prefix == 'BankTX' else 1))}{first}:{xl_col_to_name(2 + len(columns) - 2)}{last}"
    validate(ws, figures, "Bank figure", "A number, in units of the reporting currency times the amount scale. "
             "Leave it blank when the bank does not supply it: a blank is not compared, never read as zero.")
    ws.autofilter(HDR_BANK, 2, HDR_BANK + rows, 2 + len(columns) - 1)
    ws.freeze_panes(HDR_BANK + 1, max(3, FROZEN_COLS))


bank_sheet("BankNettingSets", "Bank netting-set figures", "BankNS", BANK_NS_COLS, 200,
           "The bank's own figures per netting set, compared with Results after each Run SFT on Reconciliation. "
           "A comparison is a reference, not a validation: agreement does not show that either side is right.",
           "NettingSetID of the netting set, as on NettingSets. Each ID once: an ID on two rows is not compared.")
bank_sheet("BankTransactions", "Bank transaction figures", "BankTX", BANK_TX_COLS, 5000,
           "The bank's own figures per transaction, compared with LegCalc and Positions after each Run SFT on "
           "TransactionReconciliation. E x (1 + H), C x (1 - H - Hfx) and E* exist per transaction only without "
           "netting.",
           "TransactionID, as on Transactions. Each ID once: an ID on two rows is not compared.")
validate(SHEETS["BankTransactions"], f"D{HDR_BANK + 2}:D{HDR_BANK + 5001}", "Netting set",
         "Optional. When given, it must be the netting set of the transaction's legs; otherwise the row is "
         "INVALID INPUT.")

HDR_RC = 5
RC_LIMIT = 50000  # rows the filter and the shading cover
RC_TAIL = [("Bank row", 8), ("Calculator status", 30), ("Figure", 20), ("Bank figure (units)", 16),
           ("Calculator figure", 16), ("Absolute difference", 15), ("Relative difference", 11), ("Result", 22),
           ("Note", 90)]
RC_NS_COLS = [("NettingSetID", 16)] + RC_TAIL[:1] + [("MNA", 6)] + RC_TAIL[1:]
RC_TX_COLS = [("TransactionID", 14)] + RC_TAIL[:1] + [("NettingSetID", 16)] + RC_TAIL[1:]
RESULT_CLASSES = ["MATCH", "DIFFERENCE", "NOT APPLICABLE", "MISSING IN CALCULATOR", "NOT IN BANK FILE",
                  "DUPLICATE", "WITHHELD", "EXCLUDED", "INVALID INPUT"]


def recon_sheet(tab: str, title: str, columns: Sequence[tuple[str, float]], bank_tab: str, note: str) -> None:
    """An output sheet of the comparison: its summary line, its row count, a filter and shading by class."""
    ws = output_sheet(title, tab, HDR_RC, columns, note, f"{tab}_Header")
    ws.write(3, 2, f"No reconciliation yet: enter figures on {bank_tab} and press Run SFT.", F["runinfo"])
    name(f"{tab}_RunInfo", tab, 3, 2)
    ws.write(3, 2 + len(columns) - 1, 0, F["rows"])
    name(f"{tab}_Rows", tab, 3, 2 + len(columns) - 1)
    ws.write(4, 2, "MATCH: within the absolute or the relative tolerance. DIFFERENCE: outside both. A blank bank "
             "figure is not compared. The other classes say why an item is not compared: see Note.", F["runinfo"])
    area = f"C{HDR_RC + 2}:{xl_col_to_name(2 + len(columns) - 1)}{HDR_RC + 1 + RC_LIMIT}"
    result = f"$L{HDR_RC + 2}"
    for criteria, style in ((f'={result}="MATCH"', "cf_pass"), (f'={result}="DIFFERENCE"', "cf_fail"),
                            (f'=AND({result}<>"",{result}<>"MATCH",{result}<>"DIFFERENCE")', "cf_warn")):
        ws.conditional_format(area, {"type": "formula", "criteria": criteria, "format": F[style]})
    ws.autofilter(HDR_RC, 2, HDR_RC + RC_LIMIT, 2 + len(columns) - 1)


assert [h for h, _ in RC_NS_COLS][9] == "Result"  # column L, which the shading tests
recon_sheet("Reconciliation", "Reconciliation", RC_NS_COLS, "BankNettingSets",
            "The bank netting sets against Results: one row per figure compared, and one per netting set not "
            "compared, with the reason. Written by Run SFT; every operation empties it first.")
recon_sheet("TransactionReconciliation", "Transaction reconciliation", RC_TX_COLS, "BankTransactions",
            "The bank transactions against the calculator: E and C from the OK legs on LegCalc, the other figures "
            "from Positions. Written by Run SFT; every operation empties it first.")

# The summary: formulas only, over the rows each reconciliation sheet shows.
# Every range is sized by the sheet's row count (its _Rows name), and
# SUBTOTAL(103, ...) of each cell is 1 only for a row that a filter leaves
# visible.
rsum = SHEETS["ReconSummary"]
rsum.set_tab_color(TAB_OUT)
RSUM_WIDTHS = [30, 12, 18, 18, 22, 18, 14]
for c, w in enumerate(RSUM_WIDTHS):
    rsum.set_column(2 + c, 2 + c, w)
banner(rsum, "Reconciliation summary", reach_help(rsum, 8, RSUM_WIDTHS))
rsum.write(2, 2, "Counts and differences of the rows each reconciliation sheet shows: a filter on Reconciliation or "
           "TransactionReconciliation changes them. Formulas only.", F["note"])
rsum.set_row(2, 30)
F["sum_num"] = fmt(font_size=10, num_format="#,##0", align="center")
F["sum_amt"] = fmt(font_size=10, num_format="#,##0.00", align="center")
F["sum_pct"] = fmt(font_size=10, num_format="0.00%", align="center")
F["sum_txt"] = fmt(font_size=10)
F["sum_tot"] = fmt(font_size=10, bold=True, top=1, top_color=GREY)
F["sum_tot_n"] = fmt(font_size=10, bold=True, num_format="#,##0", align="center", top=1, top_color=GREY)


def recon_summary(top: int, tab: str, label: str, measures: Sequence[str]) -> int:
    """One block of the summary for one reconciliation sheet, from row top; returns the next free row."""
    first = HDR_RC + 1  # 0-based first data row

    def col(header_index: int) -> str:
        return f"'{tab}'!${xl_col_to_name(2 + header_index)}${first + 1}"

    n = f"MAX(1,{tab}_Rows)"
    ident, measure, diff, rel, result = col(0), col(4), col(7), col(8), col(9)
    # The Result cell is filled on every row (an INVALID INPUT row may have no ID), so it marks the rows shown.
    vis = f"SUBTOTAL(103,OFFSET({result},ROW(OFFSET({result},0,0,{n}))-ROW({result}),0))"

    def rng(cell: str) -> str:
        return f"OFFSET({cell},0,0,{n})"

    rsum.write(top, 2, label, F["section"])
    for c in range(3, 9):
        rsum.write_blank(top, c, None, F["section"])
    rsum.write_formula(top + 1, 2, f"={tab}_RunInfo", F["runinfo"], "")
    head = top + 3
    for c, h in enumerate(["Result", "Rows shown", "Sum of absolute differences", "Largest absolute difference"]):
        rsum.write(head, 2 + c, h, F["hdr_out_l"] if c == 0 else F["hdr_out"])
    rsum.set_row(head, 30)
    for k, cls in enumerate(RESULT_CLASSES):
        r = head + 1 + k
        rsum.write(r, 2, cls, F["sum_txt"])
        rsum.write_formula(r, 3, f'=SUMPRODUCT({vis},--({rng(result)}="{cls}"))', F["sum_num"], 0)
        if cls in ("MATCH", "DIFFERENCE"):
            rsum.write_formula(r, 4, f'=SUMPRODUCT({vis},--({rng(result)}="{cls}"),{rng(diff)})', F["sum_amt"], 0)
            rsum.write_formula(r, 5, f'=SUMPRODUCT(MAX({vis}*({rng(result)}="{cls}")*{rng(diff)}))',
                               F["sum_amt"], 0)
    total = head + 1 + len(RESULT_CLASSES)
    rsum.write(total, 2, "All rows shown", F["sum_tot"])
    rsum.write_formula(total, 3, f"=SUM({xl_rowcol_to_cell(head + 1, 3)}:{xl_rowcol_to_cell(total - 1, 3)})",
                       F["sum_tot_n"], 0)
    for c in (4, 5):
        rsum.write_blank(total, c, None, F["sum_tot"])
    # The five largest differences, ties in the order of the sheet.
    top5 = total + 2
    for c, h in enumerate(["Largest differences", "Sheet row", "ID", "Figure", "Absolute difference",
                           "Relative difference"]):
        rsum.write(top5, 2 + c, h, F["hdr_out_l"] if c == 0 else F["hdr_out"])
    rsum.set_row(top5, 30)
    key = f'{vis}*({rng(result)}="DIFFERENCE")*{rng(diff)}'
    for k in range(1, 6):
        r = top5 + k
        value = xl_rowcol_to_cell(r, 6)
        above = f"{xl_rowcol_to_cell(top5 + 1, 6, row_abs=True, col_abs=True)}:{value}"
        rsum.write(r, 2, k, F["sum_num"])
        rsum.write_formula(r, 6, f"=IFERROR(SUMPRODUCT(LARGE({key},{k})),0)", F["sum_amt"], 0)
        position = f"SMALL(IF({key}={value},ROW({rng(ident)})-ROW({ident})+1),COUNTIF({above},{value}))"
        rsum.write_array_formula(r, 3, r, 3, f'{{=IF({value}>0,{position}+{first},"")}}', F["sum_num"], "")
        where = xl_rowcol_to_cell(r, 3)
        for c, source in ((4, ident), (5, measure), (7, rel)):
            rsum.write_formula(r, c, f'=IF(ISNUMBER({where}),INDEX({rng(source)},{where}-{first}),"")',
                               F["sum_pct"] if c == 7 else F["sum_txt"], "")
    # Each figure: how many rows of each class.
    by = top5 + 7
    for c, h in enumerate(["Figure", "MATCH", "DIFFERENCE", "NOT APPLICABLE", "INVALID INPUT"]):
        rsum.write(by, 2 + c, h, F["hdr_out_l"] if c == 0 else F["hdr_out"])
    rsum.set_row(by, 30)
    for k, m in enumerate(measures):
        r = by + 1 + k
        rsum.write(r, 2, m, F["sum_txt"])
        for c, cls in enumerate(["MATCH", "DIFFERENCE", "NOT APPLICABLE", "INVALID INPUT"]):
            rsum.write_formula(r, 3 + c, f'=SUMPRODUCT({vis},--({rng(result)}="{cls}"),--({rng(measure)}="{m}"))',
                               F["sum_num"], 0)
    return by + 1 + len(measures) + 1


NS_FIGURES = [h for h, _, _ in BANK_NS_COLS[1:-1]]
TX_FIGURES = [h for h, _, _ in BANK_TX_COLS[2:-1]]
after = recon_summary(3, "Reconciliation", "Netting sets (Reconciliation)", NS_FIGURES)
recon_summary(after + 1, "TransactionReconciliation", "Transactions (TransactionReconciliation)", TX_FIGURES)
rsum.freeze_panes(3, FROZEN_COLS)

# ----------------------------------------------------------------------------
# HOME AND DASHBOARD
# ----------------------------------------------------------------------------
# Formulas only (#367): every figure reads a cell that the engine, Checks or
# the reconciliation already wrote; nothing is calculated anew and no macro
# writes these sheets. Without a completed run (not run, stopped, validated,
# cleared) no figure shows and the state line says why. A run or a validation
# stopped by a blocking error is STOPPED (#411). A withheld netting set
# (INVALID, INCOMPLETE) is counted beside a total, never added to it.
RUN_STATE = ('=IF(LEFT(Results_RunInfo,8)="Last run",IF(ISNUMBER(SEARCH("FAILED",Results_RunInfo)),"STOPPED",'
             '"COMPLETED"),IF(LEFT(Results_RunInfo,15)="Last validation",IF(ISNUMBER(SEARCH("STOPPED",'
             'Results_RunInfo)),"STOPPED","VALIDATED"),'
             'IF(LEFT(Results_RunInfo,15)="Outputs cleared","CLEARED","NOT RUN")))')
STATE_WHY = [("COMPLETED", "Figures of the last completed run. Withheld netting sets (INVALID, INCOMPLETE) are "
                           "counted beside the totals, never added to them."),
             ("STOPPED", "No figures: the last Run SFT or Validate inputs stopped. Checks says why."),
             ("VALIDATED", "No figures: Validate inputs checked the inputs and cleared the outputs. Press Run SFT."),
             ("CLEARED", "No figures: the outputs were cleared. Press Run SFT."),
             ("NOT RUN", "No figures yet: press Run SFT.")]
FIRST_RS = HDR_RS + 2  # 1-based first data row of Results
RS_ROWS = f"MAX(1,COUNTA(Results!$C${FIRST_RS}:$C$100000))"


def rs_range(header: str) -> str:
    """A Results column, from its first data row over as many rows as Results holds."""
    letter = xl_col_to_name(2 + [h for h, _ in RS_COLS].index(header))
    return f"OFFSET(Results!${letter}${FIRST_RS},0,0,{RS_ROWS})"


RS_STATUS, RS_ESTAR = rs_range("Status"), rs_range("E* (EAD)")
RS_REGIME, RS_CLASS, RS_ID = rs_range("Regime"), rs_range("Exposure class"), rs_range("NettingSetID")
# 1 for a netting-set row, 0 for a total row: an ID starting "TOTAL " and no MNA flag, as
# CORE_Reconcile.IsTotalRow tells them, so that a netting set named "TOTAL ..." still counts.
NOT_TOTAL = f'(1-(LEFT({RS_ID},6)="TOTAL ")*({rs_range("MNA")}=""))'
STATUS_TESTS = {  # what a status row counts, as a condition on the Status column
    "VALID": f'{RS_STATUS}="VALID"',
    "INCOMPLETE": f'LEFT({RS_STATUS},10)="INCOMPLETE"',
    "INVALID": f'LEFT({RS_STATUS},7)="INVALID"',
    "NO TRANSACTIONS": f'{RS_STATUS}="NO TRANSACTIONS"',
}
WITHHELD = f'(LEFT({RS_STATUS},10)="INCOMPLETE")+(LEFT({RS_STATUS},7)="INVALID")'
CHECKS_SEVERITY = f"Checks!$C${HDR_CK + 2}:$C$100000"
F["dash_k"] = fmt(font_size=10, bold=True)
F["dash_state"] = fmt(font_size=12, bold=True, font_color=NAVY, align="center", border=1, border_color=NAVY)
F["dash_amt"] = fmt(font_size=10, num_format="#,##0", align="center")
F["dash_tot"] = fmt(font_size=10, bold=True, num_format="#,##0", align="center", top=1, top_color=GREY)
F["dash_pct"] = fmt(font_size=10, num_format="0.0%", align="center")
F["link"] = fmt(font_size=10, font_color="#0563C1", underline=1)
F["home_v"] = fmt(font_size=10, text_wrap=True, valign="top")


def shown(state: str, expression: str, blank_unless: Sequence[str] = ("COMPLETED",)) -> str:
    """An expression shown only in the given run states, blank otherwise."""
    test = ",".join(f'{state}="{s}"' for s in blank_unless)
    return f'=IF(OR({test}),{expression},"")'


def section(ws: Any, row: int, first: int, last: int, title: str) -> None:
    ws.write(row, first, title, F["section"])
    for c in range(first + 1, last + 1):
        ws.write_blank(row, c, None, F["section"])


def headers(ws: Any, row: int, first: int, titles: Sequence[str]) -> None:
    for c, h in enumerate(titles):
        ws.write(row, first + c, h, F["hdr_out_l"] if c == 0 else F["hdr_out"])
    ws.set_row(row, 30)


dash = SHEETS["Dashboard"]
dash.set_tab_color(TAB_OUT)
DASH_WIDTHS = [30, 14, 18, 14, 3, 30, 14, 18, 14]
for c, w in enumerate(DASH_WIDTHS):
    dash.set_column(2 + c, 2 + c, w)
banner(dash, "Dashboard", reach_help(dash, 2 + len(DASH_WIDTHS) - 1, DASH_WIDTHS))
dash.write(2, 2, "The last run on one page. Formulas only: every figure is read from Results, Checks and the "
           "reconciliation sheets; nothing is calculated here.", F["note"])
dash.set_row(2, 30)
dash.write(3, 2, "State of the last run", F["dash_k"])
dash.write_formula(3, 3, RUN_STATE, F["dash_state"], "NOT RUN")
name("Dashboard_State", "Dashboard", 3, 3)
STATE = "Dashboard_State"
dash.write_formula(3, 4, "=Results_RunInfo", F["runinfo"], "No results yet: press Run SFT.")
why = "".join(f'IF({STATE}="{s}","{text}",' for s, text in STATE_WHY) + '""' + ")" * len(STATE_WHY)
dash.write_formula(4, 2, "=" + why, F["note"], STATE_WHY[-1][1])

# Netting sets by status (left) and the exposure of the VALID ones (right).
section(dash, 6, 2, 5, "Netting sets by status")
section(dash, 6, 7, 10, "Exposure of the VALID netting sets")
headers(dash, 7, 2, ["Status", "Netting sets"])
status_rows = [("VALID", STATUS_TESTS["VALID"]),
               ("INCOMPLETE (withheld)", STATUS_TESTS["INCOMPLETE"]),
               ("INVALID (withheld)", STATUS_TESTS["INVALID"]),
               ("  of which refused: regime BCBS or class QCCP",
                f'({RS_STATUS}<>"VALID")*(({RS_REGIME}="BCBS")+({RS_CLASS}="QCCP")>0)*{NOT_TOTAL}'),
               ("NO TRANSACTIONS", STATUS_TESTS["NO TRANSACTIONS"])]
for k, (label, test) in enumerate(status_rows):
    dash.write(8 + k, 2, label, F["sum_txt"])
    dash.write_formula(8 + k, 3, shown(STATE, f"SUMPRODUCT(--({test}))"), F["dash_amt"], "")
dash.write(13, 2, "All netting sets", F["sum_tot"])
dash.write_formula(13, 3, shown(STATE, "D9+D10+D11+D13"), F["dash_tot"], "")
headers(dash, 7, 7, ["Figure", "Amount"])
exposure_rows = [("E* (EAD)", f'SUMPRODUCT(--({STATUS_TESTS["VALID"]}),{RS_ESTAR})', "dash_amt"),
                 ("Netting sets withheld: counted, not in E*", f"SUMPRODUCT({WITHHELD})", "dash_amt"),
                 ("RWA (illustrative)",
                  f'SUMPRODUCT(--({STATUS_TESTS["VALID"]}),{rs_range("RWA (illustrative)")})', "dash_amt"),
                 ("Own funds requirement (illustrative)",
                  f'SUMPRODUCT(--({STATUS_TESTS["VALID"]}),{rs_range("Own funds requirement (illustrative)")})',
                  "dash_amt")]
for k, (label, expression, style) in enumerate(exposure_rows):
    dash.write(8 + k, 7, label, F["sum_txt"])
    dash.write_formula(8 + k, 8, shown(STATE, expression), F[style], "")
name("Dashboard_EStar", "Dashboard", 8, 8)
name("Dashboard_Valid", "Dashboard", 8, 3)  # read by the Cover (#423)
name("Dashboard_NettingSets", "Dashboard", 13, 3)
name("Dashboard_Withheld", "Dashboard", 9, 8)

# E* by regime (left) and by counterparty class (right).
section(dash, 15, 2, 5, "E* by regime")
section(dash, 15, 7, 10, "E* by counterparty class")
SPLITS = ((2, "Regime", RS_REGIME, ["CRR", "BCBS (refused)"]),
          (7, "Counterparty class", RS_CLASS, ["SOV", "INST", "CORP", "QCCP (refused)"]))
for block_first, block_label, block_column, block_keys in SPLITS:
    headers(dash, 16, block_first, [block_label, "VALID netting sets", "E* (EAD)", "Withheld"])
    for k, key in enumerate(block_keys):
        code = key.split(" ")[0]
        match = f'({block_column}="{code}")*{NOT_TOTAL}'
        dash.write(17 + k, block_first, key, F["sum_txt"])
        dash.write_formula(17 + k, block_first + 1, shown(STATE, f'SUMPRODUCT({match}*({STATUS_TESTS["VALID"]}))'),
                           F["dash_amt"], "")
        dash.write_formula(17 + k, block_first + 2,
                           shown(STATE, f'SUMPRODUCT({match}*({STATUS_TESTS["VALID"]}),{RS_ESTAR})'),
                           F["dash_amt"], "")
        dash.write_formula(17 + k, block_first + 3, shown(STATE, f"SUMPRODUCT({match}*({WITHHELD}))"),
                           F["dash_amt"], "")

# Checks by severity and the reconciliation (left); the ten largest netting sets (right).
section(dash, 22, 2, 5, "Checks by severity")
headers(dash, 23, 2, ["Severity", "Rows on Checks"])
for k, severity in enumerate(["ERROR", "WARNING", "INFO"]):
    dash.write(24 + k, 2, severity, F["sum_txt"])
    dash.write_formula(24 + k, 3, shown(STATE, f'COUNTIF({CHECKS_SEVERITY},"{severity}")',
                                        ("COMPLETED", "STOPPED", "VALIDATED")), F["dash_amt"], "")
section(dash, 28, 2, 5, "Reconciliation with the bank's figures")
headers(dash, 29, 2, ["Sheet", "MATCH", "DIFFERENCE", "Rows not compared"])
for k, (label, tab) in enumerate((("Netting sets", "Reconciliation"), ("Transactions", "TransactionReconciliation"))):
    result = f"'{tab}'!${xl_col_to_name(2 + 9)}${HDR_RC + 2}:${xl_col_to_name(2 + 9)}$100000"
    dash.write(30 + k, 2, label, F["sum_txt"])
    dash.write_formula(30 + k, 3, shown(STATE, f'COUNTIF({result},"MATCH")'), F["dash_amt"], "")
    dash.write_formula(30 + k, 4, shown(STATE, f'COUNTIF({result},"DIFFERENCE")'), F["dash_amt"], "")
    dash.write_formula(30 + k, 5, shown(STATE, f'{tab}_Rows-D{31 + k}-E{31 + k}'), F["dash_amt"], "")
    dash.write_formula(33 + k, 2, f"={tab}_RunInfo", F["runinfo"], "")
section(dash, 22, 7, 10, "Ten largest VALID netting sets by E*")
headers(dash, 23, 7, ["NettingSetID", "Counterparty class", "E* (EAD)", "Share of E*"])
key = f'IF({STATUS_TESTS["VALID"]},{RS_ESTAR},-1)'
valid = f'SUMPRODUCT(--({STATUS_TESTS["VALID"]}))'
for k in range(1, 11):
    r = 23 + k
    value = xl_rowcol_to_cell(r, 9)
    above = f"{xl_rowcol_to_cell(24, 9, row_abs=True, col_abs=True)}:{value}"
    dash.write_array_formula(r, 9, r, 9, f'{{=IF({STATE}<>"COMPLETED","",IF({valid}<{k},"",LARGE({key},{k})))}}',
                             F["dash_amt"], "")
    position = f"SMALL(IF({key}={value},ROW({RS_ID})-ROW(Results!$C${FIRST_RS})+1),COUNTIF({above},{value}))"
    for c, source in ((7, RS_ID), (8, RS_CLASS)):
        dash.write_array_formula(r, c, r, c, f'{{=IF(ISNUMBER({value}),INDEX({source},{position}),"")}}',
                                 F["sum_txt"] if c == 7 else F["out_txt_c"], "")
    dash.write_formula(r, 10, f'=IF(AND(ISNUMBER({value}),N(Dashboard_EStar)>0),{value}/Dashboard_EStar,"")',
                       F["dash_pct"], "")
dash.freeze_panes(3, FROZEN_COLS)

# Home: what the workbook calculates, the steps of a run, each linked to its
# sheet, and the state of the workbook, by formula as on the Dashboard.
home = SHEETS["Home"]
home.set_tab_color(TAB_DOC)
# D is wide enough for the longest step (row 18) on one line; E to H are the
# spare columns of the bands, and I, the spare column past them, is narrow.
HOME_WIDTHS = [30, 155, 12, 12, 12, 12]
for c, w in enumerate(HOME_WIDTHS):
    home.set_column(2 + c, 2 + c, w)
banner(home, "Home", 2 + len(HOME_WIDTHS) - 1)
home.set_column(2 + len(HOME_WIDTHS), 2 + len(HOME_WIDTHS), 4)
home.write(2, 2, "K-SFTs calculates the exposure value E* of securities financing transactions under the CRR "
           "Financial Collateral Comprehensive Method. Start here: the steps of a run, and the state of this "
           "workbook.", F["note"])
home.set_row(2, 30)
HOME_SCOPE = [
    ("Calculates", "E* per netting set: with an eligible master netting agreement netted over the netting set "
     "(CRR Article 220(3)), without one per transaction and summed (Article 223(2) to (5)); with the positions, "
     "haircuts and holding periods behind it."),
    ("Regulation", "CRR only: Regulation (EU) No 575/2013 as amended by Regulation (EU) 2024/1623. The Basel "
     "Framework is the methodological reference, not a regime."),
    ("Illustrative", "The risk weight, RWA and own funds requirement are shown labelled illustrative: only E* is "
     "supported."),
    ("Refused", "Regime BCBS and the QCCP counterparty class: the netting set is INVALID. Exposures to CCPs, "
     "internal models and the Financial Collateral Simple Method are out of scope."),
]
section(home, 4, 2, 3, "What the workbook calculates")
for k, (label, text) in enumerate(HOME_SCOPE):
    home.write(5 + k, 2, label, F["dash_k"])
    home.write(5 + k, 3, text, F["home_v"])
    home.set_row(5 + k, 27)
HOME_STEPS = [
    ("Params", "1. Params: the reporting date, the reporting currency and the parameters; the haircut, risk-weight "
     "and FX tables."),
    ("NettingSets", "2. NettingSets: one row per netting set, with its counterparty class and master netting "
     "agreement."),
    ("Transactions", "3. Transactions: one row per leg, lent (E) or received (C)."),
    ("Results", "4. Run SFT, on the K-SFTs tab or a sheet button: E* per netting set on Results, with Positions "
     "and LegCalc behind it."),
    ("Checks", "5. Checks: every error, warning and note of the run; a netting set with an error is withheld."),
    ("Dashboard", "6. Dashboard: the last run on one page."),
    ("BankNettingSets", "7. Optional: a bank's figures on BankNettingSets and BankTransactions, typed or imported "
     "from a file, compared after the run on Reconciliation, TransactionReconciliation and ReconSummary."),
    ("README", "8. README: the method, every sheet and every button."),
]
section(home, 10, 2, 3, "Steps of a run")
for k, (tab, text) in enumerate(HOME_STEPS):
    home.write_url(11 + k, 2, f"internal:'{tab}'!A1", F["link"], f"Go to {tab}")
    home.write(11 + k, 3, text, F["home_v"])
    # One line each, set as a height of its own (xlsxwriter leaves out one equal to the default, 15),
    # or Excel sizes the wrapped step 7 for two lines
    home.set_row(11 + k, 15.75)
section(home, 20, 2, 3, "State of the workbook")
home.write(21, 2, "Version", F["dash_k"])
home.write(21, 3, f"K-SFTs {(ROOT / 'VERSION').read_text(encoding='utf-8').strip()}, the version of this template "
           "(VERSION)", F["home_v"])
home.write(22, 2, "Last run", F["dash_k"])
home.write_formula(22, 3, RUN_STATE, F["dash_k"], "NOT RUN")
name("Home_State", "Home", 22, 3)
home.write_formula(23, 3, "=Results_RunInfo", F["runinfo"], "No results yet: press Run SFT.")
home.write(24, 2, "Netting sets", F["dash_k"])
home.write_formula(24, 3, '=IF(Home_State="COMPLETED","VALID "&' + f'SUMPRODUCT(--({STATUS_TESTS["VALID"]}))'
                   + '&", INCOMPLETE "&' + f'SUMPRODUCT(--({STATUS_TESTS["INCOMPLETE"]}))'
                   + '&", INVALID "&' + f'SUMPRODUCT(--({STATUS_TESTS["INVALID"]}))'
                   + '&", NO TRANSACTIONS "&' + f'SUMPRODUCT(--({STATUS_TESTS["NO TRANSACTIONS"]}))'
                   + ',"No figures: see the last run above.")', F["home_v"], "")
home.write(25, 2, "Checks", F["dash_k"])
home.write_formula(25, 3, '=IF(OR(Home_State="COMPLETED",Home_State="STOPPED",Home_State="VALIDATED"),'
                   f'"errors "&COUNTIF({CHECKS_SEVERITY},"ERROR")&", warnings "&COUNTIF({CHECKS_SEVERITY},'
                   '"WARNING"),"No checks: no run since the outputs were last cleared.")', F["home_v"], "")
home.freeze_panes(3, FROZEN_COLS)

# Cover (#423): the first sheet, the one the template opens on; written by
# tools/cover_sheet.py. Its key facts are formulas of the names above, with the
# values Excel shows for the template, before any run, cached.
COVER_CACHED: dict[str, object] = {
    "Reporting date": (dt.datetime.fromisoformat(P["AsOfDate"]) - dt.datetime(1899, 12, 30)).days,
    "Reporting currency": P["ReportingCcy"], "Regime": P["Regime"], "Last run": "No run yet",
    "E* of the VALID netting sets": "-", "VALID netting sets": "-"}
cover_sheet.write(wb, SHEETS["Cover"], fmt, (ROOT / "VERSION").read_text(encoding="utf-8").strip(), COVER_CACHED)

# Code names, sh + noun (docs/VBA_HOUSE_STYLE.md). Without them Excel assigns
# defaults when the VBA project is first opened, which the import script
# reports as a changed sheet structure.
CODE_NAMES = {"Cover": "shCover", "Home": "shHome", "Params": "shParams", "NettingSets": "shNettingSets",
              "Transactions": "shTransactions", "Dashboard": "shDashboard", "Results": "shResults",
              "Positions": "shPositions", "LegCalc": "shLegCalc", "Checks": "shChecks",
              "BankNettingSets": "shBankNettingSets", "Reconciliation": "shReconciliation",
              "BankTransactions": "shBankTransactions",
              "TransactionReconciliation": "shTransactionReconciliation", "ReconSummary": "shReconSummary",
              "TestCatalogue": "shTestCatalogue", "FormulaTest": "shFormulaTest", "Basel_vs_CRR": "shBaselVsCRR",
              "README": "shReadme"}
assert list(CODE_NAMES) == TAB_ORDER
wb.set_vba_name("ThisWorkbook")
for sheet in wb.worksheets():
    sheet.set_vba_name(CODE_NAMES[sheet.get_name()])

def filled_extent(ws: Any) -> tuple[int, int]:
    """The last row and column (zero-based) of a cell with a value or a formula, below the banner, or of
    an image, such as the calculation reference of README; a formatted empty cell, such as an empty input
    row, does not count."""
    cells = [(row, col) for row, columns in ws.table.items() if row >= layout.BANNER_ROWS
             for col, cell in columns.items() if type(cell).__name__ != "Blank"]
    for image in ws.images:
        # The cell under the bottom-right corner, placed as xlsxwriter places the image when it writes it.
        width = image._width * image._x_scale * 96.0 / image._x_dpi
        height = image._height * image._y_scale * 96.0 / image._y_dpi
        corner = ws._position_object_emus(image._col, image._row, image._x_offset, image._y_offset, width,
                                          height, image._anchor)
        cells.append((corner[5], corner[4]))
    return max(row for row, _ in cells), max(col for _, col in cells)


# Every sheet prints landscape, one page wide; the three summary sheets
# print on one page. The print area starts in column C, without the
# navigation bar, and ends at the last filled row and column; a sheet that
# prints on several pages repeats its rows down to its table header, or its
# banner (docs/LAYOUT.md, Printing). Every page has the standard's footer:
# file and sheet, page of the total, print date (#402). With macros,
# M_Main.FitPrintAreas moves the end of the area to the last filled row and
# writes the header of the last run when the sheet prints. The Cover sets its
# own page: one page from A1, without header or footer (cover_sheet.py).
for sheet in wb.worksheets():
    sheet_name = sheet.get_name()
    if sheet_name == cover_sheet.SHEET:
        continue
    sheet.set_landscape()
    sheet.fit_to_pages(1, 1 if sheet_name in layout.ONE_PAGE else 0)
    last_row, last_col = filled_extent(sheet)
    sheet.print_area(0, FROZEN_COLS, last_row, last_col)
    sheet.set_footer(layout.FOOTER)
    if sheet_name not in layout.ONE_PAGE:
        sheet.repeat_rows(0, layout.TITLE_ROWS[sheet_name] - 1)

# Every sheet is protected without a password; only the input cells are
# unlocked (fmt). The input sheets can still be filtered, sorted and extended
# by inserted rows; the sheets with a filter on their header can be filtered
# (Checks since #373). M_Main.ProtectSheets applies the same options again, for
# the user interface only, so that the macros can write the outputs.
INPUT_SHEETS = {"Params", "NettingSets", "Transactions", "BankNettingSets", "BankTransactions"}
FILTER_SHEETS = {"Reconciliation", "TransactionReconciliation", "Checks"}
for sheet in wb.worksheets():
    if sheet.get_name() in INPUT_SHEETS:
        sheet.protect("", {"autofilter": True, "sort": True, "insert_rows": True})
    elif sheet.get_name() in FILTER_SHEETS:
        sheet.protect("", {"autofilter": True})
    else:
        sheet.protect()

wb.close()

# ----------------------------------------------------------------------------
# BUTTONS: SHAPES WITH A MACRO
# ----------------------------------------------------------------------------
# Every command is a rounded-rectangle shape with its macro assigned, in the
# title row (row 2); the template holds no form control. The commands of a
# sheet form one group (btn_Group), anchored to a cell, right of the title and
# of the frozen columns, ending before the right end of the title bands. The
# help of a sheet is the Ribbon's Sheet help, so no sheet has a Help button.
# xlsxwriter cannot write a shape with a macro or a group, so the package is
# edited as XML after it is written.
COMMANDS = [("btn_RunSFT", "RunSFT", "Run SFT", NAVY), ("btn_ValidateInputs", "ValidateInputs", "Validate inputs", NAVY),
            ("btn_ClearOutputs", "ClearOutputs", "Clear outputs", "#DDEBF7")]
BUTTONS = {"NettingSets": COMMANDS, "Transactions": COMMANDS, "Results": COMMANDS} | {
    sheet: [("btn_ImportFile", f"Load{sheet}", "Import file", NAVY),
            ("btn_ClearBank", f"Clear{sheet}", "Clear bank figures", "#DDEBF7")]
    for sheet in ("BankNettingSets", "BankTransactions")}  # #366
EMU, GAP_PX, HEIGHT_PX = 9525, 8, 26
COMMANDS_RIGHT_PX, TOP_PX = 1368, 33  # the commands end left of 1,368 px; TOP_PX: 1 px into row 2
PX_PER_UNIT = 8  # width of a column unit, in the 11 pt metrics the layout is checked with
TITLE_PX_PER_CHARACTER = 16  # the 18 pt bold title, rounded up
TITLE_CLEARANCE_PX = 64
NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
DRAWING_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
DRAWING_CT = "application/vnd.openxmlformats-officedocument.drawing+xml"


def button_width_px(label: str) -> int:
    return max(80, 9 * len(label) + 36)


def shape_xml(shape_id: int, name_: str, macro: str, label: str, fill: str, x: int, width_px: int) -> str:
    """One button: a rounded rectangle at x EMU in its group."""
    dark = fill == NAVY
    line = "172B4D" if dark else NAVY.lstrip("#")
    text = "FFFFFF" if dark else NAVY.lstrip("#")
    return (f'<xdr:sp macro="[0]!{macro}" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{shape_id}" name="{name_}"/>'
            f'<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="{x}" y="0"/><a:ext cx="{width_px * EMU}" '
            f'cy="{HEIGHT_PX * EMU}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" '
            f'fmla="val 28000"/></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="{fill.lstrip("#")}"/>'
            f'</a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="{line}"/></a:solidFill></a:ln></xdr:spPr>'
            f'<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="none" lIns="72000" tIns="0" '
            f'rIns="72000" bIns="0" rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r>'
            f'<a:rPr lang="en-US" sz="1100" b="1"><a:solidFill><a:srgbClr val="{text}"/></a:solidFill>'
            f'<a:latin typeface="{FONT}"/></a:rPr><a:t>{label}</a:t></a:r></a:p></xdr:txBody></xdr:sp>')


def column_lefts(sheet_xml: str, count: int = 60) -> list[int]:
    """Left edge in pixels of columns 1 to count (index 0 is column A), at 8 px a width unit."""
    match = re.search(r'<sheetFormatPr[^>]*defaultColWidth="([\d.]+)"', sheet_xml)
    default = int(float(match.group(1)) * PX_PER_UNIT) if match else 72
    widths: dict[int, int] = {}
    for low, high, attributes in re.findall(r'<col min="(\d+)" max="(\d+)"([^>]*)/>', sheet_xml):
        width = re.search(r'width="([\d.]+)"', attributes)
        pixels = 0 if 'hidden="1"' in attributes or width is None else int(float(width.group(1)) * PX_PER_UNIT)
        for column in range(int(low), min(int(high), count) + 1):
            widths[column] = pixels
    lefts = [0]
    for column in range(1, count):
        lefts.append(lefts[-1] + widths.get(column, default))
    return lefts


def group_xml(column: int, offset_px: int, row: int, row_offset_px: int, first_id: int,
              commands: list[tuple[str, str, str, str]], left_px: int, top_px: int) -> str:
    """A group of buttons anchored to one cell, the buttons side by side from its left edge."""
    widths = [button_width_px(label) for _, _, label, _ in commands]
    total = sum(widths) + GAP_PX * (len(widths) - 1)
    shapes, x = "", 0
    for i, ((name_, macro, label, fill), width) in enumerate(zip(commands, widths, strict=True)):
        shapes += shape_xml(first_id + 1 + i, name_, macro, label, fill, x * EMU, width)
        x += width + GAP_PX
    return (f'<xdr:oneCellAnchor><xdr:from><xdr:col>{column}</xdr:col><xdr:colOff>{offset_px * EMU}</xdr:colOff>'
            f'<xdr:row>{row}</xdr:row><xdr:rowOff>{row_offset_px * EMU}</xdr:rowOff></xdr:from><xdr:ext '
            f'cx="{total * EMU}" cy="{HEIGHT_PX * EMU}"/><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="{first_id}" '
            f'name="btn_Group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="{left_px * EMU}" '
            f'y="{top_px * EMU}"/><a:ext cx="{total * EMU}" cy="{HEIGHT_PX * EMU}"/><a:chOff x="0" y="0"/>'
            f'<a:chExt cx="{total * EMU}" cy="{HEIGHT_PX * EMU}"/></a:xfrm></xdr:grpSpPr>{shapes}</xdr:grpSp>'
            f'<xdr:clientData fPrintsWithSheet="0"/></xdr:oneCellAnchor>')


# The Download prices button of Params (#397) sits beside the FX table, on the row of its title, from column E and
# clear of the date stamp in G; no other button of the template leaves the title row.
PRICE_BUTTON = ("btn_DownloadClosingPrices", "DownloadClosingPrices", "Download prices", NAVY)
PRICE_BUTTON_OFFSET_PX = 4


def row_tops(sheet_xml: str, count: int) -> list[int]:
    """Top edge in pixels of rows 1 to count (index 0 is row 1), at 4/3 px a point."""
    match = re.search(r'<sheetFormatPr[^>]*defaultRowHeight="([\d.]+)"', sheet_xml)
    default = float(match.group(1)) if match else 15.0
    heights = {int(row): float(height) for row, height in re.findall(r'<row r="(\d+)"[^>]*\bht="([\d.]+)"', sheet_xml)}
    tops = [0]
    for row in range(1, count):
        tops.append(tops[-1] + round(heights.get(row, default) * 4 / 3))
    return tops


def anchors_xml(sheet_name: str, sheet_xml: str, first_id: int) -> str:
    """The anchors of a sheet: its group of commands, if any."""
    out = ""
    if sheet_name == "Params":
        lefts = column_lefts(sheet_xml)
        tops = row_tops(sheet_xml, FX_TITLE_ROW + 2)
        row_offset = (tops[FX_TITLE_ROW + 1] - tops[FX_TITLE_ROW] - HEIGHT_PX) // 2
        out += group_xml(4, PRICE_BUTTON_OFFSET_PX, FX_TITLE_ROW, row_offset, first_id, [PRICE_BUTTON],
                         lefts[4] + PRICE_BUTTON_OFFSET_PX, tops[FX_TITLE_ROW] + row_offset)
    commands = BUTTONS.get(sheet_name, [])
    if commands:
        lefts = column_lefts(sheet_xml)
        frozen = re.search(r'<pane xSplit="(\d+)"', sheet_xml)
        after_frozen = lefts[int(frozen.group(1))] if frozen else 0
        start = max(after_frozen, lefts[2] + TITLE_PX_PER_CHARACTER * len(TITLES[sheet_name]) + TITLE_CLEARANCE_PX)
        column = max(i for i, left in enumerate(lefts) if left <= start)
        offset = start - lefts[column]
        widths = [button_width_px(label) for _, _, label, _ in commands]
        total = sum(widths) + GAP_PX * (len(widths) - 1)
        if start + total + GAP_PX > COMMANDS_RIGHT_PX:
            raise ValueError(f"the commands of {sheet_name} reach past {COMMANDS_RIGHT_PX} px")
        shapes, x = "", 0
        for i, ((name_, macro, label, fill), width) in enumerate(zip(commands, widths, strict=True)):
            shapes += shape_xml(first_id + 1 + i, name_, macro, label, fill, x * EMU, width)
            x += width + GAP_PX
        out += (f'<xdr:oneCellAnchor><xdr:from><xdr:col>{column}</xdr:col><xdr:colOff>{offset * EMU}</xdr:colOff>'
                f'<xdr:row>1</xdr:row><xdr:rowOff>{EMU}</xdr:rowOff></xdr:from><xdr:ext cx="{total * EMU}" '
                f'cy="{HEIGHT_PX * EMU}"/><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="{first_id}" name="btn_Group"/>'
                f'<xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="{start * EMU}" '
                f'y="{TOP_PX * EMU}"/><a:ext cx="{total * EMU}" cy="{HEIGHT_PX * EMU}"/><a:chOff x="0" y="0"/>'
                f'<a:chExt cx="{total * EMU}" cy="{HEIGHT_PX * EMU}"/></a:xfrm></xdr:grpSpPr>{shapes}</xdr:grpSp>'
                f'<xdr:clientData fPrintsWithSheet="0"/></xdr:oneCellAnchor>')
    return out


def add_shapes(path: Path) -> None:
    """Add the shapes of the title row to every sheet of the written package, keeping every other part."""
    with zipfile.ZipFile(path) as package:
        parts = {info.filename: package.read(info.filename) for info in package.infolist()}
        order = [info.filename for info in package.infolist()]
    workbook_xml = parts["xl/workbook.xml"].decode("utf-8")
    book_rels = parts["xl/_rels/workbook.xml.rels"].decode("utf-8")
    targets = dict(re.findall(r'<Relationship Id="(rId\d+)"[^>]*Target="([^"]+)"', book_rels)) | {
        rid: target for target, rid in re.findall(r'<Relationship [^>]*Target="([^"]+)"[^>]*Id="(rId\d+)"', book_rels)}
    sheets = re.findall(r'<sheet name="([^"]+)" sheetId="\d+" r:id="(rId\d+)"', workbook_xml)
    assert [name_ for name_, _ in sheets] == TAB_ORDER, sheets
    content_types = parts["[Content_Types].xml"].decode("utf-8")
    drawing_count = len([n for n in order if re.fullmatch(r"xl/drawings/drawing\d+\.xml", n)])
    for index, (sheet_name, rid) in enumerate(sheets):
        sheet_part = "xl/" + targets[rid].lstrip("/").removeprefix("xl/")
        sheet_xml = parts[sheet_part].decode("utf-8")
        rels_part = posixpath.join(posixpath.dirname(sheet_part), "_rels", posixpath.basename(sheet_part) + ".rels")
        if sheet_name == cover_sheet.SHEET:
            continue  # no button and no navigation bar
        first_id = 20000 + 100 * index
        anchors = anchors_xml(sheet_name, sheet_xml, first_id)
        existing = re.search(r'<drawing r:id="(rId\d+)"/>', sheet_xml)
        if existing:  # the README sheet: its picture's drawing takes the anchors too
            rels = parts[rels_part].decode("utf-8")
            target = re.search(rf'<Relationship Id="{existing.group(1)}"[^>]*Target="([^"]+)"', rels) or \
                re.search(rf'<Relationship [^>]*Target="([^"]+)"[^>]*Id="{existing.group(1)}"', rels)
            assert target is not None
            drawing_part = posixpath.normpath(posixpath.join(posixpath.dirname(sheet_part), target.group(1)))
            drawing = parts[drawing_part].decode("utf-8")
            parts[drawing_part] = drawing.replace("</xdr:wsDr>", anchors + "</xdr:wsDr>").encode("utf-8")
            continue
        drawing_count += 1
        drawing_part = f"xl/drawings/drawing{drawing_count}.xml"
        parts[drawing_part] = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr '
                               f'xmlns:xdr="{NS_DRAWING}" xmlns:a="{NS_A}">{anchors}</xdr:wsDr>').encode("utf-8")
        order.append(drawing_part)
        content_types = content_types.replace("</Types>", f'<Override PartName="/{drawing_part}" '
                                              f'ContentType="{DRAWING_CT}"/></Types>')
        link = f'<Relationship Id="rId900" Type="{DRAWING_TYPE}" Target="../drawings/drawing{drawing_count}.xml"/>'
        if rels_part in parts:
            parts[rels_part] = parts[rels_part].decode("utf-8").replace("</Relationships>", link + "</Relationships>"
                                                                       ).encode("utf-8")
        else:
            parts[rels_part] = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships '
                                f'xmlns="{NS_PKG_REL}">{link}</Relationships>').encode("utf-8")
            order.append(rels_part)
        # The drawing element follows the page setup and precedes the legacy drawing, the tables and the extensions.
        element = '<drawing r:id="rId900"/>'
        match = re.search(r"<legacyDrawing |<tableParts |<extLst>|</worksheet>", sheet_xml)
        assert match is not None
        parts[sheet_part] = (sheet_xml[:match.start()] + element + sheet_xml[match.start():]).encode("utf-8")
    parts["[Content_Types].xml"] = content_types.encode("utf-8")
    temporary = path.with_suffix(".tmp")
    with zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as package:
        for filename in order:
            package.writestr(zipfile.ZipInfo(filename, (1980, 1, 1, 0, 0, 0)), parts[filename],
                             compress_type=zipfile.ZIP_DEFLATED)
    temporary.replace(path)


add_shapes(OUT)
navigation_bar.draw(OUT, TITLES)
ribbon_template.write(ROOT)
print("written", OUT.relative_to(ROOT), "-", len(rows), "catalogue tests,", len(TESTS), "formula tests")
