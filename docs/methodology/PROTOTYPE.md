# 🧪 Prototype specification (0.2.0)

This document specifies **what the 0.2.0 prototype calculates**: formulas,
parameter set, support matrix and traceability of the code on this branch.
It is **not** the methodology of record: [README.md](README.md) and the
decisions of [#8](https://github.com/danielep71/K-SFTs/issues/8) govern, and
every rule below enters README.md's traceability table only through a
reviewed change.

**Where the prototype departs from the recorded decisions.** By my
decision of 2026-10-25, milestone v0.2.0 integrates the prototype as it is,
with these departures; each is resolved in a later milestone
([#131](https://github.com/danielep71/K-SFTs/issues/131)). On 2026-10-29 I
moved the robustness fixes of its audit into v0.2.0
([#141](https://github.com/danielep71/K-SFTs/issues/141)); they change no E\*
for valid inputs:

| Prototype | Recorded position | Needed |
| --- | --- | --- |
| Two calculation regimes, `CRR` and `BCBS`, per netting set | One regime, `CRR`; Basel is a reference only (D1) | Drop the BCBS regime, or my decision |
| QCCP counterparty class (2%, CRE54.7 / Art. 306(1)(a), not registered) | CCP-cleared SFTs out of scope | Remove, or a scope issue |
| Outputs E\*, RW, RWA, own funds | Outputs open (D7) | Decision D7 |
| Products REPO, REVREPO, SECLEND, SECBORROW, MARGINLEND | Products open (D4) | Decision D4 |
| Haircut-table eligibility rules | Collateral eligibility open (D6) | Decision D6 |
| Formulas and tables transcribed from CRR Art. 220-227 and CRE22 | Source register: formulas and tables not yet transcribed or checked against the registered copies | Check against `sources/` with page locators. Done for the haircut table only: it equals CRE22.49 and CRR Art. 224 Tables 1, 3 and 4 ([#197](https://github.com/danielep71/K-SFTs/issues/197)) |
| Demo expected values in `tests/derivations/prototype/` | Test cases in the format of [TEST_CASES.md](TEST_CASES.md) | Convert to `tests/fixtures/` and `tests/expected/` |
| `CORE_Engine` and `CORE_Util` read and write sheets | `src/core/` never touches Excel | Split into core and host glue |
| `CORE_Engine` calls `SFT_Formulas` in `src/modules/`, which holds the formulas, keeps module-level run state, and `M_Main` calls it directly | The dependency direction of [REPOSITORY_STRUCTURE.md](../REPOSITORY_STRUCTURE.md#-dependency-direction) | Move the formulas to the core and route the workbook through the facade |

**Resolved on 2026-10-30.** By my decisions in
[#172](https://github.com/danielep71/K-SFTs/issues/172),
[SUPPORT_MATRIX.md](SUPPORT_MATRIX.md#prototype-departures) assigns each row
above, and each assumption below, a resolution: BCBS and QCCP rejected and
RW, RWA and own funds labelled illustrative
([#248](https://github.com/danielep71/K-SFTs/issues/248)); D4, D6 and D7
closed; the source checks in #173 and the fixtures in #174; the core
separation under a waiver until v1.0.0
([#249](https://github.com/danielep71/K-SFTs/issues/249)). The table stays as
the record of 0.2.0. Since #249 the formulas are in `CORE_Formulas`, the
reading and writing of the sheets in `M_Engine` and `M_Sheets`, and
`src/core/` touches no worksheet. Since #248, this document describes the prototype as it
follows the support matrix.

## Contents

- [Scope](#scope)
- [Calculation](#calculation)
- [Regulatory parameter set](#regulatory-parameter-set)
- [Support matrix](#support-matrix)
- [Traceability](#traceability)
- [Assumptions and open points](#assumptions-and-open-points)
- [Sources](#sources)

<a id="scope"></a>

## 🎯 Scope

K-SFTs calculates, per netting set of securities financing transactions
(repos, reverse repos, securities lending and borrowing, margin lending):

1. the fully adjusted exposure value **E\*** under the financial collateral
   comprehensive method (FCCM) with **supervisory** haircuts;
2. the counterparty **risk weight** under the standardised approach;
3. the **risk-weighted exposure amount** (RWA = E\* × RW) and the **own funds
   requirement** (8% × RWA).

SA-CCR does not apply to SFTs (Basel CRE51.8; CRR Art. 271(1) and 273, not
registered): the derivatives of the same counterparty are out of scope.
The only regime is **CRR** (Regulation (EU) No 575/2013, consolidated text of
26.06.2026, i.e. with CRR3), with the Basel Framework (CRE22 effective 1 January
2023; CRE20, not registered) as reference. Since #248 the workbook refuses what the
[support matrix](SUPPORT_MATRIX.md) rejects: a `BCBS` regime on Params or a
table row, and a reporting date before 2025-01-01, stop the run; a `BCBS`
netting set and the `QCCP` counterparty class make the netting set INVALID.
Only E\* and its intermediate amounts are supported; the risk weight, RWA and
own funds requirement are **illustrative**, and labelled so on Results.

<a id="calculation"></a>

## 🧮 Calculation

### Legs, transactions, netting sets

| Level | Input | Rule |
| --- | --- | --- |
| Leg | One row of Transactions: cash, or one security issue, `LENT` (given: E) or `RECEIVED` (C) | Valued in the reporting currency; keyed to a row of the haircut table |
| Transaction | Legs sharing a TransactionID | Needs one leg of each side; legs agree on netting set, type and dates; rejected as a whole, and counted as rejected in every netting set its legs name |
| Netting set | One row of NettingSets | With an eligible master netting agreement (MNA = Y) all transactions are netted; otherwise each is calculated alone and E\* is summed |

**Input checks.** The template's data-validation rules check typed entries
only ([#145](https://github.com/danielep71/K-SFTs/issues/145)); the engine checks
every value on Run.
- A pasted value bypasses them.
- Date cells take Excel dates, so a typed `2026-09-30` becomes one. The engine
  also reads text in the form `yyyy-mm-dd` (`CORE_Util.ToSerial`), for example
  pasted or imported; the rules do not accept it typed as text.
- Every sheet is protected without a password
  ([#197](https://github.com/danielep71/K-SFTs/issues/197)). Only the input
  cells can be edited: the yellow cells and the rows of the Params tables. The
  input sheets can still be filtered, sorted and extended by inserted rows.
  The macros protect every sheet again, for the user interface only, when the
  workbook opens and before each operation, so that they can write the
  outputs.
- Rows of a Params table keep its rules when they are inserted inside the
  table (right-click a row, Insert); the cells below a table are locked.
- Business-day inputs are whole numbers, in the rules and in the engine
  ([#138](https://github.com/danielep71/K-SFTs/issues/138)): `HaircutBaseBD`,
  the three holding periods on Params, and the remargining frequency and
  holding-period override on NettingSets. `DaysPerYear` is one of the day
  counts 366, 365, 364 or 360, chosen from a list on Params; the engine
  refuses any other value ([#420](https://github.com/danielep71/K-SFTs/issues/420)).
- The demo's rejection case, Transactions row 48 (asset type `BOND`), fails
  its rule on purpose: it shows the rejection path.

### Haircuts

```text
H   = H10 × sqrt((N_R + T_M − 1) / 10)              [CRE22.59; CRR Art. 226; assumption 9]
Hfx = 8%  × sqrt((N_R + T_M − 1) / 10)              [CRE22.52; Art. 224 Table 4]
```

- `H10`: supervisory haircut for 10 business days with daily remargining, from
  the haircut table (debt by issuer category, CQS band and residual maturity;
  equities; gold; cash 0) [CRE22.49; Art. 224 Tables 1 and 3]. A fund takes the
  look-through or highest haircut entered on its leg [Art. 198(1)(b), 224(5)].
- `T_M`, holding period: 5 BD for repo-style transactions, 10 BD for margin
  lending, 10 BD when a netting set under an eligible master netting agreement
  holds both (without one, each transaction takes its own); at least 20 BD for
  a netting set with more than 5,000 transactions or illiquid collateral; an
  override can only lengthen it, and one that lengthens nothing is a WARNING;
  doubled after margin-call disputes [CRE22.57-22.58; Art. 224(2)(b) and,
  for margin lending, 224(2)(c) with 192(3); Art. 285(3)-(4) through the last
  subparagraph of 224(2); assumptions 1 and 10]. The large-or-illiquid and
  disputes flags are entered: the engine counts no trades or disputes and
  keeps no quarters ([RULES.md](RULES.md#margin-period-of-risk)).
- `N_R`: business days between remargining; 1 when blank.
- **Eligibility.** A leg whose key is not in the table for its regime is not
  eligible [Art. 196, 197, 198(1)]. Lent, it takes `NonEligibleHaircut` (30%,
  scaled) [CRE22.54; Art. 224(4); assumption 7]; received, it is **not
  recognised**: excluded from C and from the positions. Unrated debt of an institution is treated as CQS 2-3
  [CRE22.34(3)(b), 22.49 (unrated bank securities); Art. 197(4), 224(6)].
- **0% haircut** (declared per netting set): H = Hfx = 0. The engine checks the
  conditions visible in the inputs — repo-style only, cash and eligible central
  government debt, one currency, daily remargining — and takes the others
  (the 0% risk weight of the securities, core market participant,
  documentation, settlement) as declared [CRE22.60, 22.36-22.37; Art. 227;
  assumption 6].
  The 0% risk weight under Chapter 2 [Art. 227(2)(a)] is not derived from the
  CQS: debt of a Member State's central government denominated and funded in
  its domestic currency takes 0% at any CQS [Art. 114(4), not registered],
  and the inputs do not show that (my decision, #141).

### Exposure value

With an eligible master netting agreement [CRE22.64-22.65; CRR Art. 220(3);
assumptions 10 and 12]:

```text
E* = max(0, ΣE_i − ΣC_j + 0.4 · net + 0.6 · gross / √N + Σ_k |E_k^fx| · Hfx)
net   = | Σ_s E_s · H_s |        gross = Σ_s |E_s| · H_s
E_s   = net position in security issue s (lent − received)
N     = issues with E_s ≠ 0 and |E_s| ≥ 0.1 × max_s |E_s|
E_k^fx = net position (cash and securities) in currency k ≠ settlement currency
```

Without one, per transaction [CRE22.46, 22.55; CRR Art. 223(2), (3), (5), (7);
assumptions 8 and 11]:

```text
E*_t = max(0, E · (1 + He) − C · (1 − Hc − Hfx))
```

with value-weighted basket haircuts, so `E(1 + He) = Σ V_i (1 + H_i)` and
`C(1 − Hc − Hfx) = Σ V_j (1 − H_j − Hfx_j)`; Hfx applies to a leg received in a
currency other than that of the legs lent, which must share one currency.
E\* of the netting set is `Σ_t E*_t`.

With one issue the two formulas agree (0.4 + 0.6 = 1): the regression catalogue
and `SFT_ExposureNetted(100,102,2.04,2.04,1)` check this.

### Risk weight and capital

```text
RWA = E* × RW          own funds requirement = 8% × RWA        [CRE22.48; RBC20.1, Art. 92(1)(c): not registered]
```

Illustrative outputs (D7). CRE20 and CRR Articles 114, 121 and 122 are not
registered: their locators below are the prototype's and are not checked.
Article 120 is registered (#371): the weights of rated institutions equal
its Tables 1 and 2, and the short-term condition is compared with it, in
[PARAMETER_CHECK.md](PARAMETER_CHECK.md#short-term-condition).

| Counterparty class | Key | Rule |
| --- | --- | --- |
| SOV | `SOV_CQSn`, `SOV_UNRATED` | 0/20/50/100/100/150, unrated 100 [CRE20.7; Art. 114(2)] |
| INST rated | `INST_CQSn`, `INST_ST_CQSn` | ECRA 20/30/50/100/100/150 [Art. 120(1), Table 1]; short-term, an original maturity of three months or less for every transaction of the netting set, 20/20/20/50/50/150 [Art. 120(2), Table 2]; [CRE20.18-20.19, not registered] |
| INST unrated | `INST_SCRA_g`, `INST_ST_SCRA_g` | SCRA A 40, A_ENH 30, B 75, C 150; short-term 20/20/50/150 [CRE20.21; Art. 121(3)] |
| CORP | `CORP_CQSn`, `CORP_UNRATED` | 20/50/75/100/150/150, unrated 100 [CRE20 corporates; Art. 122] |
| QCCP | — | Refused since #248: exposures to CCPs are out of scope |

`ST_` applies when **every** transaction of the netting set has an original
maturity of three months or less (start date + 3 months ≥ maturity date; an open
transaction is not short-term). A risk weight override replaces the table value
and makes the run WHAT-IF.

### Status

| Status | When | E\* |
| --- | --- | --- |
| `VALID` | No input error, no rejected transaction | Calculated |
| `INVALID: n input error(s)` | A netting-set input is unusable (a worksheet error value such as `#N/A` in any cell included), a duplicate ID, a 0% haircut whose conditions fail, an issue described differently on two legs, or no risk-weight row | Withheld |
| `INCOMPLETE: k of n transaction(s) rejected` | A transaction with a leg in the netting set was rejected; a leg holding a worksheet error value is rejected with it | Withheld |
| `NO TRANSACTIONS` | No leg refers to it | — |

A layout change (moved column, broken workbook name, missing sheet), an
unusable parameter or Params table, or no usable netting set stops the run; the
problem is listed on Checks. Each line of Checks names its rule by a stable
code, the field concerned and the procedure that raised it; the codes are
listed in [CHECK_CODES.md](../CHECK_CODES.md) (#373). A netting set that is not
VALID has no figures on Results and no rows on Positions. Home and the
Dashboard count the INVALID and INCOMPLETE netting sets as withheld beside each
total, never in it, and show no figure when the last run did not complete
(#367). The Cover, the first sheet, reads its key facts from them by formula:
the state of the last run, E\* of the VALID netting sets and how many they are,
shown only after a completed run (#423).

Below the run summary, Results says whether its figures still follow from the
inputs (#373): *Results current* when the netting sets, the transactions and
the Params sheet (parameters and tables) are as the last completed run read
them, and *OUT OF DATE*, shaded, after an edit of any of them; the next run
makes it current again. A completed run keeps a copy of the inputs in hidden
columns to the right of the Results table, each sheet down to the last row it
uses, so that rows inserted into a table are kept too; formulas compare every
input cell with its copy, and count the cells filled below it, so the line
holds with macros disabled. A number is compared by value, a text exactly
(case included), and a number, a text and a Boolean are never equal; the
comments are not compared. The line is blank when no run completed since the
outputs were last cleared (Validate inputs, a stopped run, Clear outputs). It
detects an edit, not a manipulation: it is no security feature, an error value
replaced by another one reads the same, and with manual calculation an edit
shows on the line only after a recalculation (F9); the buttons bring it up to
date themselves.

<a id="regulatory-parameter-set"></a>

## 📌 Regulatory parameter set

`CRE22-CRR-2026-10-30` (constants `REF_*` in `src/core/CORE_Config.bas`); it
was `CRE22-CRR-2026-10-24` until #248 removed the QCCP risk weight. A run
whose parameters, haircut table, risk-weight table and overrides equal it is
**REGULATORY**; otherwise **WHAT-IF**, with each difference listed on Checks.
`DaysPerYear` is a convention and does not change the class.

| Code | Value | Source |
| --- | ---: | --- |
| `HaircutBaseBD` | 10 | CRE22.49; Art. 224 Table 1 |
| `HoldingRepoBD` | 5 | CRE22.57; Art. 224(2)(b) |
| `HoldingCapitalMarketBD` | 10 | CRE22.57; Art. 224(2)(c), 192(3) |
| `HoldingLargeBD` | 20 | CRE22.58; Art. 224(2), 285(3) |
| `FXHaircut` | 8% | CRE22.52; Art. 224 Table 4 |
| `NonEligibleHaircut` | 30% | CRE22.54; Art. 224(4) |
| `NetWeight` / `GrossWeight` | 0.4 / 0.6 | CRE22.64-22.65; Art. 220(3) |
| `IssueCountThreshold` | 0.1 | CRE22.65; Art. 220(3) |
| `CapitalRatio` | 8% | RBC20.1; Art. 92(1)(c) (neither registered) |
| Haircut table | 35 rows | CRE22.49; Art. 224 Tables 1, 3 (10-day column) |
| Risk-weight table | 34 rows, illustrative | CRE20; Art. 114, 120-122 (only Art. 120 registered) |

The 10-day haircuts of the consolidated CRR (Table 1: 0.5/2/2/4/4 for CQS 1
sovereign debt, …, 15 for CQS 4 sovereign debt; Table 3: 20/30/0/20) equal
CRE22.49. The `Regimes` column takes `BOTH` or `CRR`; a row limited to `BCBS`
is refused (#248).

<a id="support-matrix"></a>

## 🧾 Support matrix

| Supported | Entered by the user | Out of scope |
| --- | --- | --- |
| Repo, reverse repo, securities lending and borrowing, margin lending | Eligibility of the master netting agreement | Secured lending (20 BD), commodity repos |
| Netting under an eligible MNA; single-transaction formula otherwise | Settlement currency of the agreement | Cross-product netting with derivatives |
| Cash, debt (SOV / INST / CORP / SEC), equities (main index / listed), gold, funds | Fund haircut (look-through or highest) | Short-term issue ratings (A-1 …) |
| Holding period: type, >5,000 / illiquid, disputes, override; remargining frequency | The 0% haircut conditions not visible in the inputs | Own-estimate haircuts, VaR, IMM, the simple approach |
| Non-eligible securities lent (30%), non-eligible collateral not recognised | SCRA grade of an unrated institution | Haircut floors for non-centrally cleared SFTs (CRE56) |
| Illustrative risk weights SOV / INST (ECRA, SCRA, short-term) / CORP; override | CQS of counterparties and issues | Maturity mismatch, SCRA sovereign floor, CVA, buffers, Pillar 2 |

<a id="traceability"></a>

## 🔗 Traceability

| Rule | Code | CRR | Basel |
| --- | --- | --- | --- |
| Netted exposure value | `SFT_ExposureNetted`, `CORE_Engine.FinishOneNetted` | Art. 220(3) | CRE22.64-22.65 |
| Net and gross exposure, N | `SFT_NetExposure`, `SFT_GrossExposure`, `SFT_IssueCount` | Art. 220(3) | CRE22.65 |
| Single-transaction exposure value | `SFT_ExposureSingle`, `CORE_Engine.FinishSingles` | Art. 223(2), (3), (5), (7) | CRE22.46, 22.55 |
| Haircut scaling | `SFT_ScaledHaircut`, `CORE_Engine.ApplyHaircut` | Art. 226 | CRE22.59 |
| Holding period | `SFT_HoldingPeriod`, `CORE_Engine.HoldingFor` | Art. 192(3), 224(2), 285(3)-(4) | CRE22.57-22.58 |
| Haircut key and eligibility | `CORE_Engine.FindHaircut` | Art. 196, 197, 198(1), 224(1), (4)-(6) | CRE22.45, 22.49, 22.54 |
| 0% haircut | `CORE_Engine.CheckZeroHaircut` | Art. 227 | CRE22.60, 22.36-22.37 |
| Risk weight (illustrative) | `CORE_Engine.FindRiskWeight` | Art. 114, 120-122 (only Art. 120 registered) | CRE20.7, 20.18-20.21 (not registered) |
| Own funds requirement | `SFT_CapitalRequirement` | Art. 92(1)(c) (not registered) | CRE22.48; RBC20.1 (not registered) |
| Run class | `CORE_Engine.ClassifyRun` | — | — |

<a id="assumptions-and-open-points"></a>

## ⚖️ Assumptions and open points

1. **Mixed netting sets.** CRE22.58 sets 10 BD for a netting set mixing
   repo-style and other capital market transactions; the CRR text does not say
   so explicitly. The workbook uses the longer minimum (10).
2. **One haircut per issue.** Legs of one issue in a netting set must describe it
   identically (type, issuer, CQS, maturity, listing, fund haircut, currency);
   otherwise the netting set is INVALID.
3. **Short-term risk weight** only when every transaction qualifies, a
   conservative reading for netting sets that mix maturities.
4. **Paragraph locators** for the corporate risk weights (CRE20) are given by
   section, not paragraph, pending a check against the chapter PDF.
5. **Validation class.** The expected values are ILLUSTRATIVE: reproduced by an
   independent Python implementation of this document
   (`tests/derivations/sft_reference.py`), not by published worked examples —
   the Basel Committee publishes none for CRE22 netting.

Assumptions 6 to 12 were decided by me on 2026-12-01 (#173), when the rules
were compared with the registered CRR ([RULES.md](RULES.md#differences-found),
DIFF-02 to DIFF-07 and DIFF-14). None changes a calculation; page numbers are
those printed on the consolidated CRR.

6. **0% adjustment, stricter than the CRR** (DIFF-04). The engine requires
   daily remargining (`N_R` = 1) and one currency across the whole netting
   set. Art. 227(2)(b) and (c), p. 322, apply per transaction, and (c) also
   accepts a maturity of no more than one day instead of daily
   marking-to-market or re-margining. A netting set the CRR would allow at
   0% can be INVALID; none takes 0% where the CRR refuses it. Conservative.
7. **Non-eligible securities lent under margin lending** (DIFF-05).
   Art. 224(4), p. 321, gives non-eligible securities lent or sold under
   repurchase transactions or securities lending or borrowing transactions
   the adjustment of non-main-index listed equities (30% at 10 days); it
   names none for other transactions. The engine applies the same 30% to a
   non-eligible leg lent under `MARGINLEND`, rather than none. Conservative.
8. **Value weighting on the lent side** (DIFF-06). Art. 223(7), p. 318,
   defines `H = Σ a_i H_i` for collateral of several eligible items. The
   engine also weights the legs lent of a transaction (`He`) and the
   currency adjustment `Hfx` by value, so that `E(1 + He) = Σ V_i (1 + H_i)`
   and `C(1 − Hc − Hfx) = Σ V_j (1 − H_j − Hfx_j)`: each leg takes its own
   adjustment in full, as CRE22.55 does for collateral.
9. **Scaling from the 10-day column** (DIFF-03). The code scales the 10-day
   adjustment, `H = H10 × sqrt((N_R + T_M − 1) / 10)` (CRE22.59). Art. 226,
   p. 321, scales the adjustment of the table column for `T_M` by
   `sqrt((N_R + T_M − 1) / T_M)`. The two are equal up to the rounding of
   the printed 5- and 20-day columns of Tables 1, 3 and 4, p. 318 to p. 320:
   at most 0.000447 percentage points
   ([PARAMETER_CHECK.md](PARAMETER_CHECK.md#derived-columns)). For a `T_M`
   with no column (40 after doubling, an override such as 15) the code
   extends the formula. The test fixtures compare with the computed value
   and state that tolerance where a reference value is read from the printed
   columns ([#174](https://github.com/danielep71/K-SFTs/issues/174)).
10. **One holding period and one position per issue** (DIFF-02). Art. 220(5),
    p. 312, defines a group of securities as also subject to the same
    liquidation periods: under the CRR, an issue held under repo-style (5 BD)
    and margin lending (10 BD) transactions forms two groups, each with its
    own adjustment and each counted in N. The engine keeps one holding period
    per netting set with an eligible master netting agreement (assumption 1)
    and one position per Issue ID; the issue date and the terms and
    conditions of Art. 220(5) are not inputs, and the Issue ID is taken as
    entered. The effect is not one-sided: the longer period raises the
    adjustment of the repo-style legs, while one position per issue can
    offset legs that the CRR puts in two groups.
11. **No maturity mismatch: a scope limit** (DIFF-07). Art. 223(5), p. 317 to
    p. 318, subtracts `C_VAM`, `C_VA` adjusted for maturity mismatch under
    Section 5 of Chapter 4, which is not registered; the engine subtracts
    `C_VA`. The supported E\* equals the CRR's only where no collateral has a
    residual maturity shorter than that of the exposure. The workbook does
    not detect a mismatch: a netting set with one is outside the supported
    scope ([SUPPORT_MATRIX.md](SUPPORT_MATRIX.md#outputs)).
12. **Sums over every issue** (DIFF-14). Art. 220(3), p. 311 to p. 312,
    writes the sums of E_net and E_gross from `l = 1` to N, where N leaves
    out the groups below one tenth of the largest, while `l` *"denotes all
    distinct groups"*. The engine sums over every issue, as CRE22.65 does
    (`Σ_s`), and applies the one-tenth threshold to the count N only. An
    issue left out of N, always below one tenth of the largest position,
    still counts in net and gross.

<a id="sources"></a>

## 📚 Sources

| ID | Document | Version used |
| --- | --- | --- |
| `CRR` | Regulation (EU) No 575/2013, consolidated text (CELEX 02013R0575-20260626) | 26.06.2026 |
| `CRE22` | Basel Framework, CRE22 Standardised approach: credit risk mitigation | Effective 1 January 2023 |
| `CRE20` | Basel Framework, CRE20 Standardised approach: individual exposures | Effective 1 January 2023; not in the [source register](README.md#source-register) and not copied |
| `CRE54` | Basel Framework, CRE54 Capital requirements for bank exposures to CCPs | Effective 1 January 2023 |
| `CRE56` | Basel Framework, CRE56 Minimum haircut floors for SFTs | Effective 1 January 2023, the registered copy |

`CRR`, `CRE22`, `CRE54` and `CRE56` are registered, with copies and hashes in
[sources/](sources/README.md). `CRE20` is cited for the risk weights but is
not registered yet; the prototype's formulas and its risk-weight table are
not yet checked against the registered copies, and its haircut table only in
#197 (see the departures above).
