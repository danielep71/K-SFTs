# 🔎 Parameter check

This document compares **every parameter the template defines** with the
registered copy of the controlling text, the CRR consolidated text of
26.06.2026 in its three extracts ([sources/](sources/README.md)), for #173. The rules these
parameters feed are transcribed in [RULES.md](RULES.md); the differences
found are listed there under [Differences found](RULES.md#differences-found).
Nothing in the code, the template or its data was changed.

> [!IMPORTANT]
> **Checked on 2026-12-01** against `src/workbook/SFT_Template.xlsx` (the
> Params sheet, read from the file), its source data
> `tests/derivations/prototype/regulatory-tables.json` and
> `demo-portfolio.json`, `tools/build_template.py`, and the constants of
> `src/core/CORE_Config.bas`, `src/core/CORE_Engine.bas` and
> `src/modules/SFT_Formulas.bas`. The template, its data and the `REF_*`
> constants hold the same values. The rows that rest on Article 285 (P08,
> K01, I04, I05) were checked again the same day, once its extract was
> registered. The rows that rest on Article 120 (K14, W08 to W19) were
> checked on 2026-12-17, once its extract was registered (#371); the
> `INST_*` weights of `CORE_Config.REF_RISKWEIGHTS` and of the template are
> the same.

## Contents

- [Summary](#summary)
- [How to read the tables](#how-to-read)
- [Params](#params)
- [Haircut table](#haircut-table)
- [Derived columns](#derived-columns)
- [Constants in the code](#constants-in-the-code)
- [Inputs per netting set and leg](#inputs)
- [Regimes column](#regimes-column)
- [Risk-weight table](#risk-weight-table)
- [FX rates](#fx-rates)

<a id="summary"></a>

## 📋 Summary

| Group | Rows | Match | Differs | Not in registered source | User-input assumption |
| --- | ---: | ---: | ---: | ---: | ---: |
| [Params](#params) | 14 | 8 | 1 | 2 | 3 |
| [Haircut table](#haircut-table) | 35 | 35 | 0 | 0 | 0 |
| [Constants in the code](#constants-in-the-code) | 14 | 8 | 3 | 2 | 1 |
| [Inputs per netting set and leg](#inputs) | 16 | 0 | 0 | 0 | 16 |
| [Regimes column](#regimes-column) | 1 | 0 | 0 | 1 | 0 |
| [Risk-weight table](#risk-weight-table) | 34 | 12 | 0 | 22 | 0 |
| [FX rates](#fx-rates) | 30 | 0 | 0 | 0 | 30 |
| **Total** | **144** | **63** | **4** | **27** | **50** |

The 36 rows of Tables 1, 3 and 4 that the code scales also have a 5-day and
a 20-day value in the CRR: the 72 values derived by the code differ from the
printed ones by the rounding of the tables only, at most 0.000447 percentage
points ([derived columns](#derived-columns); [DIFF-03](RULES.md#diff-03)).

<a id="how-to-read"></a>

## 📖 How to read the tables

- **Template value** as stored: decimals for haircuts and weights, business
  days (BD) for periods.
- **CRR value** as printed: percentages with the CRR's decimal comma.
- **Locator**: the page printed on the consolidated text, then the page of
  the registered extract (*p. 319 (PDF page 40)*; for Article 285, *p. 421
  (Art. 285 extract, PDF page 2)*; for Article 120, *p. 173 (Art. 120
  extract, PDF page 2)*), and the table, row and column or the paragraph.
- **Result**: *match* (equal to the registered CRR text); *differs* (the
  value or its rule is not the CRR's; the difference is in
  [RULES.md](RULES.md#differences-found), and each one here is kept as an
  assumption of [PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)); *not in registered source* (the
  CRR provision is not in the registered extract, or the value is a
  repository decision); *user-input assumption* (an input or convention the
  user is responsible for; the CRR gives no value).

<a id="params"></a>

## ⚙️ Params

| Row | Template value | CRR value | Locator | Result |
| --- | --- | --- | --- | --- |
| P01 `AsOfDate` | 2026-09-30 (demo); refused before 2025-01-01 | None: the calculation date | [Version applicability](README.md#version-applicability) (D2) | user-input assumption |
| P02 `ReportingCcy` | EUR (demo) | None | — | user-input assumption |
| P03 `Regime` | CRR; BCBS refused | None: a repository decision (D1) | [Regulatory basis](README.md#regulatory-basis) | not in registered source |
| P04 `DaysPerYear` | 365 (one of 366, 365, 364, 360; #420) | None: Table 1 states residual maturity *"expressed in years"* without a day count | p. 318 (PDF page 39), Table 1, column heading | user-input assumption |
| P05 `HaircutBaseBD` | 10 | No base period: Art. 226 divides by `T_M` and takes `H_M` from the column for `T_M` (20, 10 or 5 days); 10 is the 10-day column | p. 321 (PDF page 42), Art. 226; p. 318 (PDF page 39), Table 1 | differs ([DIFF-03](RULES.md#diff-03), [assumption 9 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)); the same figure at `T_M` = 10 |
| P06 `HoldingRepoBD` | 5 | 5 business days | p. 320 (PDF page 41), Art. 224(2)(b) | match |
| P07 `HoldingCapitalMarketBD` | 10 | 10 business days | p. 320 (PDF page 41), Art. 224(2)(c); p. 281 (PDF page 2), Art. 192(3) | match ([DIFF-11](RULES.md#diff-11) for margin lending) |
| P08 `HoldingLargeBD` | 20 | *"shall not be less than 20 business days"*, for more than 5 000 trades during a quarter (the following quarter) and for illiquid collateral, applied to the holding period through Art. 224(2) | p. 421 (Art. 285 extract, PDF page 2), Art. 285(3)(a); p. 422 (Art. 285 extract, PDF page 3), Art. 285(3)(b); p. 320 (PDF page 41), Art. 224(2), last subparagraph | match ([CRR.285.3](RULES.md#crr-285-3); [DIFF-01](RULES.md#diff-01) resolved) |
| P09 `FXHaircut` | 0.08 | 8 % | p. 320 (PDF page 41), Table 4, 10-day | match |
| P10 `NonEligibleHaircut` | 0.30 | 30 %: *"the same as for non-main index equities listed on a recognised exchange"* | p. 321 (PDF page 42), Art. 224(4); p. 320 (PDF page 41), Table 3, other listed equities, 10-day | match ([DIFF-05](RULES.md#diff-05) for its scope, [assumption 7 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)) |
| P11 `NetWeight` | 0.4 | 0,4 | p. 310 (PDF page 31), Art. 220(3), formula | match |
| P12 `GrossWeight` | 0.6 | 0,6 | p. 310 (PDF page 31), Art. 220(3), formula | match |
| P13 `IssueCountThreshold` | 0.1 | 1/10 of the largest absolute net position | p. 311 (PDF page 32), Art. 220(3), definition of N | match |
| P14 `CapitalRatio` | 0.08 | Not in the extract (Art. 92) | — | not in registered source (illustrative, D7) |

<a id="haircut-table"></a>

## 📊 Haircut table

The `HC_Table` rows of Params, 10-day haircuts `H10`. Every row's
*Regimes* is `BOTH` ([regimes column](#regimes-column)).

| Row | Template value | CRR value | Locator | Result |
| --- | --- | --- | --- | --- |
| H01 `CASH` | 0 | 0 % | p. 320 (PDF page 41), Table 3, Cash, 10-day | match |
| H02 `GOLD` | 0.2 | 20 % | p. 320 (PDF page 41), Table 3, Gold bullion, 10-day | match |
| H03 `EQUITY_MAIN` | 0.2 | 20 % | p. 320 (PDF page 41), Table 3, Main index equities, main index convertible bonds, 10-day | match |
| H04 `EQUITY_LISTED` | 0.3 | 30 % | p. 320 (PDF page 41), Table 3, Other equities or convertible bonds listed on a recognised exchange, 10-day | match |
| H05 `DEBT_SOV_CQS1_LE1` | 0.005 | 0,5 % | p. 318 (PDF page 39), Table 1, CQS 1, m ≤ 1, Art. 197(1)(b), 10-day | match |
| H06 `DEBT_SOV_CQS1_1TO3` | 0.02 | 2 % | p. 319 (PDF page 40), Table 1, CQS 1, 1 < m ≤ 3, Art. 197(1)(b), 10-day | match |
| H07 `DEBT_SOV_CQS1_3TO5` | 0.02 | 2 % | p. 319 (PDF page 40), Table 1, CQS 1, 3 < m ≤ 5, Art. 197(1)(b), 10-day | match |
| H08 `DEBT_SOV_CQS1_5TO10` | 0.04 | 4 % | p. 319 (PDF page 40), Table 1, CQS 1, 5 < m ≤ 10, Art. 197(1)(b), 10-day | match |
| H09 `DEBT_SOV_CQS1_GT10` | 0.04 | 4 % | p. 319 (PDF page 40), Table 1, CQS 1, m > 10, Art. 197(1)(b), 10-day | match |
| H10 `DEBT_OTH_CQS1_LE1` | 0.01 | 1 % | p. 318 (PDF page 39), Table 1, CQS 1, m ≤ 1, Art. 197(1)(c) and (d), 10-day | match |
| H11 `DEBT_OTH_CQS1_1TO3` | 0.03 | 3 % | p. 319 (PDF page 40), Table 1, CQS 1, 1 < m ≤ 3, Art. 197(1)(c) and (d), 10-day | match |
| H12 `DEBT_OTH_CQS1_3TO5` | 0.04 | 4 % | p. 319 (PDF page 40), Table 1, CQS 1, 3 < m ≤ 5, Art. 197(1)(c) and (d), 10-day | match |
| H13 `DEBT_OTH_CQS1_5TO10` | 0.06 | 6 % | p. 319 (PDF page 40), Table 1, CQS 1, 5 < m ≤ 10, Art. 197(1)(c) and (d), 10-day | match |
| H14 `DEBT_OTH_CQS1_GT10` | 0.12 | 12 % | p. 319 (PDF page 40), Table 1, CQS 1, m > 10, Art. 197(1)(c) and (d), 10-day | match |
| H15 `DEBT_SEC_CQS1_LE1` | 0.02 | 2 % | p. 318 (PDF page 39), Table 1, CQS 1, m ≤ 1, Art. 197(1)(h), securitisation, 10-day | match |
| H16 `DEBT_SEC_CQS1_1TO3` | 0.08 | 8 % | p. 319 (PDF page 40), Table 1, CQS 1, 1 < m ≤ 3, Art. 197(1)(h), securitisation, 10-day | match |
| H17 `DEBT_SEC_CQS1_3TO5` | 0.08 | 8 % | p. 319 (PDF page 40), Table 1, CQS 1, 3 < m ≤ 5, Art. 197(1)(h), securitisation, 10-day | match |
| H18 `DEBT_SEC_CQS1_5TO10` | 0.16 | 16 % | p. 319 (PDF page 40), Table 1, CQS 1, 5 < m ≤ 10, Art. 197(1)(h), securitisation, 10-day | match |
| H19 `DEBT_SEC_CQS1_GT10` | 0.16 | 16 % | p. 319 (PDF page 40), Table 1, CQS 1, m > 10, Art. 197(1)(h), securitisation, 10-day | match |
| H20 `DEBT_SOV_CQS23_LE1` | 0.01 | 1 % | p. 319 (PDF page 40), Table 1, CQS 2 to 3, m ≤ 1, Art. 197(1)(b), 10-day | match |
| H21 `DEBT_SOV_CQS23_1TO3` | 0.03 | 3 % | p. 319 (PDF page 40), Table 1, CQS 2 to 3, 1 < m ≤ 3, Art. 197(1)(b), 10-day | match |
| H22 `DEBT_SOV_CQS23_3TO5` | 0.03 | 3 % | p. 319 (PDF page 40), Table 1, CQS 2 to 3, 3 < m ≤ 5, Art. 197(1)(b), 10-day | match |
| H23 `DEBT_SOV_CQS23_5TO10` | 0.06 | 6 % | p. 319 (PDF page 40), Table 1, CQS 2 to 3, 5 < m ≤ 10, Art. 197(1)(b), 10-day | match |
| H24 `DEBT_SOV_CQS23_GT10` | 0.06 | 6 % | p. 319 (PDF page 40), Table 1, CQS 2 to 3, m > 10, Art. 197(1)(b), 10-day | match |
| H25 `DEBT_OTH_CQS23_LE1` | 0.02 | 2 % | p. 319 (PDF page 40), Table 1, CQS 2 to 3, m ≤ 1, Art. 197(1)(c) and (d), 10-day | match |
| H26 `DEBT_OTH_CQS23_1TO3` | 0.04 | 4 % | p. 319 (PDF page 40), Table 1, CQS 2 to 3, 1 < m ≤ 3, Art. 197(1)(c) and (d), 10-day | match |
| H27 `DEBT_OTH_CQS23_3TO5` | 0.06 | 6 % | p. 319 (PDF page 40), Table 1, CQS 2 to 3, 3 < m ≤ 5, Art. 197(1)(c) and (d), 10-day | match |
| H28 `DEBT_OTH_CQS23_5TO10` | 0.12 | 12 % | p. 319 (PDF page 40), Table 1, CQS 2 to 3, 5 < m ≤ 10, Art. 197(1)(c) and (d), 10-day | match |
| H29 `DEBT_OTH_CQS23_GT10` | 0.2 | 20 % | p. 319 (PDF page 40), Table 1, CQS 2 to 3, m > 10, Art. 197(1)(c) and (d), 10-day | match |
| H30 `DEBT_SEC_CQS23_LE1` | 0.04 | 4 % | p. 319 (PDF page 40), Table 1, CQS 2 to 3, m ≤ 1, Art. 197(1)(h), securitisation, 10-day | match |
| H31 `DEBT_SEC_CQS23_1TO3` | 0.12 | 12 % | p. 319 (PDF page 40), Table 1, CQS 2 to 3, 1 < m ≤ 3, Art. 197(1)(h), securitisation, 10-day | match |
| H32 `DEBT_SEC_CQS23_3TO5` | 0.12 | 12 % | p. 319 (PDF page 40), Table 1, CQS 2 to 3, 3 < m ≤ 5, Art. 197(1)(h), securitisation, 10-day | match |
| H33 `DEBT_SEC_CQS23_5TO10` | 0.24 | 24 % | p. 319 (PDF page 40), Table 1, CQS 2 to 3, 5 < m ≤ 10, Art. 197(1)(h), securitisation, 10-day | match |
| H34 `DEBT_SEC_CQS23_GT10` | 0.24 | 24 % | p. 319 (PDF page 40), Table 1, CQS 2 to 3, m > 10, Art. 197(1)(h), securitisation, 10-day | match |
| H35 `DEBT_SOV_CQS4_ALL` | 0.15 | 15 % | p. 319 (PDF page 40), Table 1, CQS 4, all, Art. 197(1)(b), 10-day | match |

Not in the table, so not eligible, as the CRR has no row for them: debt of
CQS 5 or 6, institution or corporate debt of CQS 4 (*N/A* in Table 1,
p. 319 (PDF page 40); Art. 197(1)(c) and (d) stop at CQS 3), unrated
sovereign, corporate and securitisation debt. Table 2 (short-term
assessments) has no row: out of scope.

<a id="derived-columns"></a>

## 📐 Derived columns

The code never reads the 5- or 20-day columns: it scales `H10` by
√(T_M/10) (with `N_R` = 1), [CRR.226](RULES.md#crr-226). Here that figure is
compared with the column the CRR prints, in percent (decimal point for
legibility; the CRR prints a decimal comma). Locators: Table 1, p. 318 and
p. 319 (PDF pages 39 and 40); Tables 3 and 4, p. 320 (PDF page 41).

| Row | 10-day | CRR 5-day | Code 5-day | Difference | CRR 20-day | Code 20-day | Difference |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| `CASH` | 0 | 0 | 0.000000 | +0.000000 | 0 | 0.000000 | +0.000000 |
| `GOLD` | 20 | 14.142 | 14.142136 | -0.000136 | 28.284 | 28.284271 | -0.000271 |
| `EQUITY_MAIN` | 20 | 14.142 | 14.142136 | -0.000136 | 28.284 | 28.284271 | -0.000271 |
| `EQUITY_LISTED` | 30 | 21.213 | 21.213203 | -0.000203 | 42.426 | 42.426407 | -0.000407 |
| `DEBT_SOV_CQS1_LE1` | 0.5 | 0.354 | 0.353553 | +0.000447 | 0.707 | 0.707107 | -0.000107 |
| `DEBT_SOV_CQS1_1TO3` | 2 | 1.414 | 1.414214 | -0.000214 | 2.828 | 2.828427 | -0.000427 |
| `DEBT_SOV_CQS1_3TO5` | 2 | 1.414 | 1.414214 | -0.000214 | 2.828 | 2.828427 | -0.000427 |
| `DEBT_SOV_CQS1_5TO10` | 4 | 2.828 | 2.828427 | -0.000427 | 5.657 | 5.656854 | +0.000146 |
| `DEBT_SOV_CQS1_GT10` | 4 | 2.828 | 2.828427 | -0.000427 | 5.657 | 5.656854 | +0.000146 |
| `DEBT_OTH_CQS1_LE1` | 1 | 0.707 | 0.707107 | -0.000107 | 1.414 | 1.414214 | -0.000214 |
| `DEBT_OTH_CQS1_1TO3` | 3 | 2.121 | 2.121320 | -0.000320 | 4.243 | 4.242641 | +0.000359 |
| `DEBT_OTH_CQS1_3TO5` | 4 | 2.828 | 2.828427 | -0.000427 | 5.657 | 5.656854 | +0.000146 |
| `DEBT_OTH_CQS1_5TO10` | 6 | 4.243 | 4.242641 | +0.000359 | 8.485 | 8.485281 | -0.000281 |
| `DEBT_OTH_CQS1_GT10` | 12 | 8.485 | 8.485281 | -0.000281 | 16.971 | 16.970563 | +0.000437 |
| `DEBT_SEC_CQS1_LE1` | 2 | 1.414 | 1.414214 | -0.000214 | 2.828 | 2.828427 | -0.000427 |
| `DEBT_SEC_CQS1_1TO3` | 8 | 5.657 | 5.656854 | +0.000146 | 11.314 | 11.313708 | +0.000292 |
| `DEBT_SEC_CQS1_3TO5` | 8 | 5.657 | 5.656854 | +0.000146 | 11.314 | 11.313708 | +0.000292 |
| `DEBT_SEC_CQS1_5TO10` | 16 | 11.314 | 11.313708 | +0.000292 | 22.627 | 22.627417 | -0.000417 |
| `DEBT_SEC_CQS1_GT10` | 16 | 11.314 | 11.313708 | +0.000292 | 22.627 | 22.627417 | -0.000417 |
| `DEBT_SOV_CQS23_LE1` | 1 | 0.707 | 0.707107 | -0.000107 | 1.414 | 1.414214 | -0.000214 |
| `DEBT_SOV_CQS23_1TO3` | 3 | 2.121 | 2.121320 | -0.000320 | 4.243 | 4.242641 | +0.000359 |
| `DEBT_SOV_CQS23_3TO5` | 3 | 2.121 | 2.121320 | -0.000320 | 4.243 | 4.242641 | +0.000359 |
| `DEBT_SOV_CQS23_5TO10` | 6 | 4.243 | 4.242641 | +0.000359 | 8.485 | 8.485281 | -0.000281 |
| `DEBT_SOV_CQS23_GT10` | 6 | 4.243 | 4.242641 | +0.000359 | 8.485 | 8.485281 | -0.000281 |
| `DEBT_OTH_CQS23_LE1` | 2 | 1.414 | 1.414214 | -0.000214 | 2.828 | 2.828427 | -0.000427 |
| `DEBT_OTH_CQS23_1TO3` | 4 | 2.828 | 2.828427 | -0.000427 | 5.657 | 5.656854 | +0.000146 |
| `DEBT_OTH_CQS23_3TO5` | 6 | 4.243 | 4.242641 | +0.000359 | 8.485 | 8.485281 | -0.000281 |
| `DEBT_OTH_CQS23_5TO10` | 12 | 8.485 | 8.485281 | -0.000281 | 16.971 | 16.970563 | +0.000437 |
| `DEBT_OTH_CQS23_GT10` | 20 | 14.142 | 14.142136 | -0.000136 | 28.284 | 28.284271 | -0.000271 |
| `DEBT_SEC_CQS23_LE1` | 4 | 2.828 | 2.828427 | -0.000427 | 5.657 | 5.656854 | +0.000146 |
| `DEBT_SEC_CQS23_1TO3` | 12 | 8.485 | 8.485281 | -0.000281 | 16.971 | 16.970563 | +0.000437 |
| `DEBT_SEC_CQS23_3TO5` | 12 | 8.485 | 8.485281 | -0.000281 | 16.971 | 16.970563 | +0.000437 |
| `DEBT_SEC_CQS23_5TO10` | 24 | 16.971 | 16.970563 | +0.000437 | 33.941 | 33.941125 | -0.000125 |
| `DEBT_SEC_CQS23_GT10` | 24 | 16.971 | 16.970563 | +0.000437 | 33.941 | 33.941125 | -0.000125 |
| `DEBT_SOV_CQS4_ALL` | 15 | 10.607 | 10.606602 | +0.000398 | 21.213 | 21.213203 | -0.000203 |
| `FXHaircut` | 8 | 5.657 | 5.656854 | +0.000146 | 11.314 | 11.313708 | +0.000292 |

Every printed value is the code's figure rounded to three decimals: the
largest difference is 0.000447 percentage points (`DEBT_SOV_CQS1_LE1`,
5-day). Result for all 72: differs by rounding only
([DIFF-03](RULES.md#diff-03)), kept as
[assumption 9 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points).

<a id="constants-in-the-code"></a>

## 🧱 Constants in the code

Values fixed in the code rather than on Params.

| Row | Template value | CRR value | Locator | Result |
| --- | --- | --- | --- | --- |
| K01 Doubling after margin-call disputes (`SFT_HoldingPeriod`) | × 2, of the period otherwise used (a longer override included) | *"at least double the period specified in paragraphs 2 and 3"*, for the two quarters after more than two disputes lasting longer than the applicable margin period of risk | p. 422 (Art. 285 extract, PDF page 3), Art. 285(4); p. 320 (PDF page 41), Art. 224(2), last subparagraph | match ([CRR.285.4](RULES.md#crr-285-4); [DIFF-01](RULES.md#diff-01) resolved) |
| K02 Holding period of a netting set with an eligible MNA holding repo-style and margin lending (`CORE_Engine.MinimumHolding`) | 10 BD for the set | No such rule; Art. 220(5) groups securities by liquidation period, and Art. 285(2)(a) gives a netting set of only repo-style and margin lending transactions 5 BD | p. 320 (PDF page 41), Art. 224(2); p. 312 (PDF page 33), Art. 220(5); p. 421 (Art. 285 extract, PDF page 2), Art. 285(2) | not in registered source (CRE22.58; [DIFF-02](RULES.md#diff-02), assumptions 1 and 10 of [PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)) |
| K03 Residual-maturity bands (`CORE_Engine.MaturityBand`) | ≤ 1, ≤ 3, ≤ 5, ≤ 10, above 10 years; upper bound included | m ≤ 1, 1 < m ≤ 3, 3 < m ≤ 5, 5 < m ≤ 10, m > 10 | p. 318 to p. 319 (PDF pages 39 and 40), Table 1 | match |
| K04 Credit-quality bands (`CORE_Engine.FindHaircut`) | CQS 1; CQS 2 and 3 together; CQS 4 | Rows 1, 2 to 3, 4 | p. 318 to p. 319 (PDF pages 39 and 40), Table 1 | match |
| K05 Issuer columns (`CORE_Engine.FindHaircut`) | `SOV`; `INST` and `CORP` as `OTH`; `SEC` | Art. 197(1)(b); Art. 197(1)(c) and (d); securitisation, Art. 197(1)(h) | p. 318 (PDF page 39), Table 1, column headings | match |
| K06 CQS 4 only for sovereign debt | `DEBT_SOV_CQS4_ALL` only | 15 for Art. 197(1)(b); *N/A* in the other two columns | p. 319 (PDF page 40), Table 1, row 4 | match |
| K07 Unrated institution debt (`CORE_Engine.FindHaircut`) | Treated as CQS 2 and 3 | *"the same as for securities issued by institutions or corporates with an external credit assessment associated with credit quality step 2 or 3"* | p. 321 (PDF page 42), Art. 224(6) | match (the Art. 197(4) criteria assumed: [DIFF-08](RULES.md#diff-08)) |
| K08 Issue counted in N (`SFT_IssueCount`) | `abs(E_s)` ≥ 0.1 × the largest, and `E_s` ≠ 0 | Not counted when *"less than"* 1/10 of the largest | p. 311 (PDF page 32), Art. 220(3) | match |
| K09 Remargining frequency when blank | `N_R` = 1 | `N_R` = *"the actual number of business days between revaluations"* | p. 321 (PDF page 42), Art. 226 | user-input assumption |
| K10 0% adjustment: remargining (`CORE_Engine.CheckZeroHaircut`) | `N_R` = 1 required | Maturity of one day or less, or daily marking-to-market or re-margining | p. 322 (PDF page 43), Art. 227(2)(c) | differs ([DIFF-04](RULES.md#diff-04), [assumption 6 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)) |
| K11 0% adjustment: currency (`CORE_Engine.CheckZeroHaircut`) | One currency over the netting set | The same currency for the exposure and the collateral of the transaction | p. 322 (PDF page 43), Art. 227(2)(b) | differs ([DIFF-04](RULES.md#diff-04), [assumption 6 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)) |
| K12 Non-eligible haircut scope (`CORE_Engine.FindHaircut`) | Any non-eligible leg lent, `MARGINLEND` included | Securities lent or sold under repurchase transactions or securities lending or borrowing | p. 321 (PDF page 42), Art. 224(4) | differs ([DIFF-05](RULES.md#diff-05), [assumption 7 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)) |
| K13 Earliest reporting date (`CORE_Config.FIRST_ASOF`) | 2025-01-01 | Not in the extract: the date of application of Regulation (EU) 2024/1623 (`CRR3`, its Article 2) | [Version applicability](README.md#version-applicability) | not in registered source (equal to the version applicability) |
| K14 Short-term limit of the risk weight (`CORE_Config.SHORT_TERM_MONTHS`) | 3 months of original maturity, from the start date to the maturity date of each transaction; an open transaction is not short-term; the short-term weight only when every transaction of the netting set is short-term | Table 2 for *"exposures to institutions with an original maturity of three months or less"* that are rated; paragraph 3 for the interaction with a short-term credit assessment | p. 173 (Art. 120 extract, PDF page 2), Art. 120(2); p. 173 to p. 174 (PDF pages 2 and 3), Art. 120(3) | match for Art. 120(2) (illustrative, D7); limits in [the short-term condition](#short-term-condition); its use for unrated institutions, Art. 121, not in registered source |

<a id="inputs"></a>

## ✍️ Inputs per netting set and leg

Entered by the user; the workbook checks their form, not their truth
([support matrix](SUPPORT_MATRIX.md#statuses), *Entered*).

| Row | Template value | CRR value | Locator | Result |
| --- | --- | --- | --- | --- |
| I01 Eligible master netting agreement (Y/N) | As entered | Conditions of Art. 206 | p. 295 to p. 296 (PDF pages 16 and 17), Art. 206 | user-input assumption |
| I02 Settlement currency | Blank = reporting currency | *"the settlement currency of the master netting agreement"* | p. 310 (PDF page 31), Art. 220(2)(b) | user-input assumption |
| I03 Remargin frequency `N_R` (BD) | Whole number of at least 1; blank = 1 | `N_R` of Art. 226 | p. 321 (PDF page 42), Art. 226 | user-input assumption |
| I04 More than 5,000 trades or illiquid collateral (Y/N) | Y gives 20 BD | More than 5 000 trades *"at any point during a quarter"*, for the following quarter; or one or more trades involving illiquid collateral, judged in stressed market conditions | p. 421 (Art. 285 extract, PDF page 2), Art. 285(3)(a); p. 422 (Art. 285 extract, PDF page 3), Art. 285(3)(b) | user-input assumption: the engine counts no trades, keeps no quarters and judges no liquidity ([CRR.285.3](RULES.md#crr-285-3)) |
| I05 Margin disputes (Y/N) | Y doubles `T_M` | More than two margin call disputes on the netting set over the two preceding quarters, lasting longer than the applicable margin period of risk; for the subsequent two quarters | p. 422 (Art. 285 extract, PDF page 3), Art. 285(4) | user-input assumption: the engine counts no disputes and keeps no quarters ([CRR.285.4](RULES.md#crr-285-4)) |
| I06 Holding period override (BD) | Can only lengthen `T_M` | No override; Art. 224(2) sets minimums | p. 320 (PDF page 41), Art. 224(2) | user-input assumption |
| I07 0% haircut conditions met (Y/N) | Y declares Art. 227(2)(a) risk weight and (d) to (h) | Conditions of Art. 227(2) | p. 322 (PDF page 43), Art. 227(2) | user-input assumption ([DIFF-04](RULES.md#diff-04), [assumption 6 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)) |
| I08 Issue ID | Groups the legs of one issue | *"group of securities"* | p. 312 (PDF page 33), Art. 220(5) | user-input assumption ([DIFF-02](RULES.md#diff-02), [assumption 10 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)) |
| I09 Issuer type (`SOV`, `INST`, `CORP`, `SEC`) | Selects the Table 1 column | Art. 197(1)(b) to (d), (h), with 197(2) and (3) | p. 285 to p. 286 (PDF pages 6 and 7), Art. 197(1) to (3) | user-input assumption ([DIFF-09](RULES.md#diff-09) for `SEC`) |
| I10 CQS of a debt security | 1 to 6 or blank | The credit quality step under Chapter 2, with Art. 197(7) | p. 321 (PDF page 42), Art. 224(3); p. 288 (PDF page 9), Art. 197(7) | user-input assumption |
| I11 Maturity date of a debt security | Residual maturity from `AsOfDate` | Residual maturity *m* in years | p. 318 (PDF page 39), Table 1 | user-input assumption |
| I12 Equity listing (`MAIN`, `LISTED`, `OTHER`) | Selects `EQUITY_MAIN` or `EQUITY_LISTED`; `OTHER` not eligible | Art. 197(1)(f), Art. 198(1)(a) | p. 286 (PDF page 7); p. 289 (PDF page 10) | user-input assumption |
| I13 Fund haircut H10 | Decimal 0 to 1 | Weighted average, or the highest when the assets are not known | p. 321 (PDF page 42), Art. 224(5) | user-input assumption ([DIFF-10](RULES.md#diff-10) for eligibility) |
| I14 Counterparty class, CQS and SCRA grade | Select the illustrative risk weight | Not in the extract (Art. 114 to 122) | — | user-input assumption (illustrative, D7) |
| I15 Risk weight override | Replaces the table value; WHAT-IF | Not in the extract | — | user-input assumption (illustrative, D7) |
| I16 Regime override | Blank or CRR; BCBS refused | None: a repository decision (D1) | — | user-input assumption |

<a id="regimes-column"></a>

## 🏷️ Regimes column

| Row | Template value | CRR value | Locator | Result |
| --- | --- | --- | --- | --- |
| R01 *Regimes* of the 35 haircut rows and 34 risk-weight rows | `BOTH` on every row; `CRR` allowed; `BCBS` refused | None: a repository decision (D1, #248) | [Regulatory basis](README.md#regulatory-basis) | not in registered source |

<a id="risk-weight-table"></a>

## ⚖️ Risk-weight table

Illustrative outputs (D7). Article 120 is registered (#371): the weights of
rated institutions, W08 to W19, are checked against its Tables 1 and 2 and
are equal to them. Articles 114, 121 and 122 are not in a registered
extract and CRE20 is not registered, so the other rows cannot be checked;
the template's own reference column is shown for each.

| Row | Template value | CRR value | Locator | Result |
| --- | --- | --- | --- | --- |
| W01 `SOV_CQS1` | 0 | Not in the extract | CRE20.7 / CRR Art. 114(2) (template reference) | not in registered source |
| W02 `SOV_CQS2` | 0.2 | Not in the extract | CRE20.7 / CRR Art. 114(2) (template reference) | not in registered source |
| W03 `SOV_CQS3` | 0.5 | Not in the extract | CRE20.7 / CRR Art. 114(2) (template reference) | not in registered source |
| W04 `SOV_CQS4` | 1 | Not in the extract | CRE20.7 / CRR Art. 114(2) (template reference) | not in registered source |
| W05 `SOV_CQS5` | 1 | Not in the extract | CRE20.7 / CRR Art. 114(2) (template reference) | not in registered source |
| W06 `SOV_CQS6` | 1.5 | Not in the extract | CRE20.7 / CRR Art. 114(2) (template reference) | not in registered source |
| W07 `SOV_UNRATED` | 1 | Not in the extract | CRE20.7 / CRR Art. 114(2) (template reference) | not in registered source |
| W08 `INST_CQS1` | 0.2 | 20 % | p. 173 (Art. 120 extract, PDF page 2), Art. 120(1), Table 1, credit quality step 1 | match (illustrative, D7) |
| W09 `INST_CQS2` | 0.3 | 30 % | p. 173 (Art. 120 extract, PDF page 2), Art. 120(1), Table 1, credit quality step 2 | match (illustrative, D7) |
| W10 `INST_CQS3` | 0.5 | 50 % | p. 173 (Art. 120 extract, PDF page 2), Art. 120(1), Table 1, credit quality step 3 | match (illustrative, D7) |
| W11 `INST_CQS4` | 1 | 100 % | p. 173 (Art. 120 extract, PDF page 2), Art. 120(1), Table 1, credit quality step 4 | match (illustrative, D7) |
| W12 `INST_CQS5` | 1 | 100 % | p. 173 (Art. 120 extract, PDF page 2), Art. 120(1), Table 1, credit quality step 5 | match (illustrative, D7) |
| W13 `INST_CQS6` | 1.5 | 150 % | p. 173 (Art. 120 extract, PDF page 2), Art. 120(1), Table 1, credit quality step 6 | match (illustrative, D7) |
| W14 `INST_ST_CQS1` | 0.2 | 20 % | p. 173 (Art. 120 extract, PDF page 2), Art. 120(2), Table 2, credit quality step 1 | match (illustrative, D7; the short-term condition is K14) |
| W15 `INST_ST_CQS2` | 0.2 | 20 % | p. 173 (Art. 120 extract, PDF page 2), Art. 120(2), Table 2, credit quality step 2 | match (illustrative, D7; the short-term condition is K14) |
| W16 `INST_ST_CQS3` | 0.2 | 20 % | p. 173 (Art. 120 extract, PDF page 2), Art. 120(2), Table 2, credit quality step 3 | match (illustrative, D7; the short-term condition is K14) |
| W17 `INST_ST_CQS4` | 0.5 | 50 % | p. 173 (Art. 120 extract, PDF page 2), Art. 120(2), Table 2, credit quality step 4 | match (illustrative, D7; the short-term condition is K14) |
| W18 `INST_ST_CQS5` | 0.5 | 50 % | p. 173 (Art. 120 extract, PDF page 2), Art. 120(2), Table 2, credit quality step 5 | match (illustrative, D7; the short-term condition is K14) |
| W19 `INST_ST_CQS6` | 1.5 | 150 % | p. 173 (Art. 120 extract, PDF page 2), Art. 120(2), Table 2, credit quality step 6 | match (illustrative, D7; the short-term condition is K14) |
| W20 `INST_SCRA_A` | 0.4 | Not in the extract | CRE20.21 / CRR Art. 121(3) (template reference) | not in registered source |
| W21 `INST_SCRA_A_ENH` | 0.3 | Not in the extract | CRE20.21 / CRR Art. 121(3) (template reference) | not in registered source |
| W22 `INST_SCRA_B` | 0.75 | Not in the extract | CRE20.21 / CRR Art. 121(3) (template reference) | not in registered source |
| W23 `INST_SCRA_C` | 1.5 | Not in the extract | CRE20.21 / CRR Art. 121(3) (template reference) | not in registered source |
| W24 `INST_ST_SCRA_A` | 0.2 | Not in the extract | CRE20.21 / CRR Art. 121(3) (template reference) | not in registered source |
| W25 `INST_ST_SCRA_A_ENH` | 0.2 | Not in the extract | CRE20.21 / CRR Art. 121(3) (template reference) | not in registered source |
| W26 `INST_ST_SCRA_B` | 0.5 | Not in the extract | CRE20.21 / CRR Art. 121(3) (template reference) | not in registered source |
| W27 `INST_ST_SCRA_C` | 1.5 | Not in the extract | CRE20.21 / CRR Art. 121(3) (template reference) | not in registered source |
| W28 `CORP_CQS1` | 0.2 | Not in the extract | CRE20 corporates / CRR Art. 122(1) (template reference) | not in registered source |
| W29 `CORP_CQS2` | 0.5 | Not in the extract | CRE20 corporates / CRR Art. 122(1) (template reference) | not in registered source |
| W30 `CORP_CQS3` | 0.75 | Not in the extract | CRE20 corporates / CRR Art. 122(1) (template reference) | not in registered source |
| W31 `CORP_CQS4` | 1 | Not in the extract | CRE20 corporates / CRR Art. 122(1) (template reference) | not in registered source |
| W32 `CORP_CQS5` | 1.5 | Not in the extract | CRE20 corporates / CRR Art. 122(1) (template reference) | not in registered source |
| W33 `CORP_CQS6` | 1.5 | Not in the extract | CRE20 corporates / CRR Art. 122(1) (template reference) | not in registered source |
| W34 `CORP_UNRATED` | 1 | Not in the extract | CRE20 corporates / CRR Art. 122(2) (template reference) | not in registered source |

<a id="short-term-condition"></a>

### The short-term condition and Article 120

Article 120(2), p. 173, gives Table 2 to *"exposures to institutions with
an original maturity of three months or less for which a credit assessment
by a nominated ECAI is available"*, and to exposures arising from the
movement of goods across national borders with an original maturity of six
months or less. Article 120(3), p. 173 to p. 174, settles the interaction
with a short-term credit assessment under Article 131. The engine
(`CORE_Engine`, the short-term status of each transaction and
`FindRiskWeight`) does as follows; none of it changes a calculated exposure,
only the illustrative weight:

- **Original maturity.** A transaction is short-term when its maturity date
  is no later than three calendar months after its start date
  (`SHORT_TERM_MONTHS`), as Article 120(2) reads. Article 120(3)(a) speaks
  of exposures *"of up to three months residual maturity"* when there is no
  short-term assessment; the engine does not use the residual maturity.
- **Netting set.** The weight is chosen per netting set, so Table 2 is used
  only when every transaction of the set that is not rejected is
  short-term; an open transaction, without a maturity date, is not.
- **No short-term credit assessment.** The engine takes one credit quality
  step per netting set and no short-term assessment, so Article 120(3)(b)
  and (c) are not applied: Table 2 is used as if no short-term assessment
  existed, the case of Article 120(3)(a). A short-term
  assessment that gives a less favourable weight is for the user to reflect
  with the risk weight override (I15).
- **Movement of goods.** The six-month case of Article 120(2) is trade
  finance and has no SFT counterpart; it is not implemented.

**Which table applies to which reporting date.** Tables 1 and 2 above are
those of Regulation (EU) 2024/1623 (▼M17 on paragraphs 1 and 2), which
applies from 1 January 2025; paragraph 3 carries ▼C2. The original text of
2013 (OJ L 176, 27.6.2013, p. 79, read on 2026-12-17 and not registered)
gave, in its Table 3, 50 % to credit quality step 2 for exposures with a
*residual* maturity of more than three months, and its Table 4 the same
weights as Table 2 for a residual maturity of up to three months; the
amendments between 2013 and 2024 were not read. Reporting dates before
2025-01-01 are refused (`FIRST_ASOF`, K13), so the earlier tables are
described here and not implemented: a figure that gives 50 % to a CQS 2
institution for a longer maturity follows the earlier text.

<a id="fx-rates"></a>

## 💱 FX rates

Units of each currency per 1 unit of the reporting currency, as the market
quotes them (EUR/USD 1.16 is 1.16 with EUR): the euro and the currencies of
the ECB reference rates, at the ECB fixings of the demo reporting date,
2026-09-30. A run reads only what the table holds
([assumptions](README.md#assumptions-and-scope)): the user replaces the rates,
by hand or with Download prices on Params, which writes the closing price of
each pair or the ECB reference rate of the reporting date as values, and
every run records their source (#397).

| Row | Template value | CRR value | Locator | Result |
| --- | --- | --- | --- | --- |
| X01 `EUR` | 1 | None | — | user-input assumption |
| X02 `AUD` | 1.6297 | None | — | user-input assumption |
| X03 `BRL` | 5.9077 | None | — | user-input assumption |
| X04 `CAD` | 1.6105 | None | — | user-input assumption |
| X05 `CHF` | 0.9478 | None | — | user-input assumption |
| X06 `CNY` | 7.613 | None | — | user-input assumption |
| X07 `CZK` | 24.44 | None | — | user-input assumption |
| X08 `DKK` | 7.4755 | None | — | user-input assumption |
| X09 `GBP` | 0.85463 | None | — | user-input assumption |
| X10 `HKD` | 8.9095 | None | — | user-input assumption |
| X11 `HUF` | 366.2 | None | — | user-input assumption |
| X12 `IDR` | 20315.34 | None | — | user-input assumption |
| X13 `ILS` | 3.4901 | None | — | user-input assumption |
| X14 `INR` | 108.8205 | None | — | user-input assumption |
| X15 `ISK` | 137 | None | — | user-input assumption |
| X16 `JPY` | 178.27 | None | — | user-input assumption |
| X17 `KRW` | 1539.06 | None | — | user-input assumption |
| X18 `MXN` | 20.5816 | None | — | user-input assumption |
| X19 `MYR` | 4.6306 | None | — | user-input assumption |
| X20 `NOK` | 10.9015 | None | — | user-input assumption |
| X21 `NZD` | 2.0115 | None | — | user-input assumption |
| X22 `PHP` | 71.204 | None | — | user-input assumption |
| X23 `PLN` | 4.369 | None | — | user-input assumption |
| X24 `RON` | 5.2788 | None | — | user-input assumption |
| X25 `SEK` | 11.331 | None | — | user-input assumption |
| X26 `SGD` | 1.4503 | None | — | user-input assumption |
| X27 `THB` | 38.113 | None | — | user-input assumption |
| X28 `TRY` | 55.6596 | None | — | user-input assumption |
| X29 `USD` | 1.1355 | None | — | user-input assumption |
| X30 `ZAR` | 18.6123 | None | — | user-input assumption |
