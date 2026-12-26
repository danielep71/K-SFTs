# 🧾 Support matrix for v1.0.0

This document fixes **what K-SFTs v1.0.0 supports**: every product,
collateral, netting, counterparty, regime, date and output combination is
marked supported, rejected, illustrative or out of scope, with the behaviour
of the workbook and the reason. It records my decisions of 2026-10-30
([#172](https://github.com/danielep71/K-SFTs/issues/172)), which close the
open decisions D4, D6 and D7
([REPOSITORY_STRUCTURE.md](../REPOSITORY_STRUCTURE.md#-open-product-and-methodology-decisions)).
On 2026-12-01, after the rules were compared with the registered CRR
([RULES.md](RULES.md#differences-found), #173), I recorded in the rows below
the assumptions 6 to 12 of [PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)
and the conditions the user enters for large or illiquid netting sets,
unrated institution debt, securitisation positions and funds, and corrected
the citations. Nothing gained or lost support, and no calculation changed.

> [!IMPORTANT]
> A **supported** item is the scope that v0.3.0 traces to the CRR, tests and
> certifies; it is not validated yet. The *0.2.0 prototype* column records
> where the released prototype behaved differently;
> [#248](https://github.com/danielep71/K-SFTs/issues/248) made the workbook
> follow this matrix before the numerical fixtures of
> [#174](https://github.com/danielep71/K-SFTs/issues/174) are written.

## Contents

- [Decisions](#decisions)
- [Statuses](#statuses)
- [Matrix](#matrix)
- [Prototype departures](#prototype-departures)
- [Architecture waiver](#architecture-waiver)
- [Deferred beyond v1.0.0](#deferred-beyond-v100)

<a id="decisions"></a>

## ⚖️ Decisions

Taken by me on 2026-10-30 in #172.

| Topic | Decision | Effect |
| --- | --- | --- |
| Regime | **CRR only**, as D1 (#8) decided. The Basel Framework stays the methodological reference | A netting set or default regime set to `BCBS` is rejected (#248) |
| Products (D4) | **All five:** repo, reverse repo, securities lending, securities borrowing, margin lending | D4 closed; no change to the prototype |
| Collateral (D6) | **As the prototype:** cash, debt, equities, gold and funds under the supervisory haircut table; non-eligible securities lent at 30%, non-eligible collateral received not recognised; the 0% haircut with its declared conditions; currency mismatch at 8%; holding periods and remargining as PROTOTYPE.md specifies | D6 closed; no change to the prototype |
| Outputs (D7) | **E\* and its intermediate amounts are supported.** The risk weight, RWA and own funds requirement stay as **illustrative** outputs | D7 closed; RW, RWA and own funds are labelled illustrative (#248) |
| CCP | **Bilateral SFTs only**, as D3 and D5 decided. Exposures to CCPs, qualifying or not, are out of scope | The `QCCP` counterparty class is rejected (#248) |
| Calculation date | **From 2025-01-01**, as D2 decided ([version applicability](README.md#version-applicability)) | An earlier reporting date is rejected (#248) |
| Architecture | **Waiver until v1.0.0** for the core/worksheet separation | [Below](#architecture-waiver); #249 separates the code, the waiver ends when it closes |

<a id="statuses"></a>

## 🏷️ Statuses

| Status | Meaning |
| --- | --- |
| **Supported** | In the v1.0.0 scope: traced to the CRR (#173), covered by fixtures (#174) and regression tests (#175), and certified in Excel |
| **Entered** | Supported, but the value is a judgement or data the user enters and the workbook cannot check; the user is responsible for it |
| **Illustrative** | Calculated and shown, labelled illustrative; not traced, tested or certified as a regulatory result |
| **Rejected** | Refused by the workbook with a message: the netting set is INVALID, the transaction is rejected (INCOMPLETE), or the run stops |
| **Out of scope** | Not representable in the inputs, so it cannot be entered; no behaviour is defined |

<a id="matrix"></a>

## 🧮 Matrix

### Transactions and netting

| Item | Status | Behaviour | 0.2.0 prototype | Reason |
| --- | --- | --- | --- | --- |
| `REPO`, `REVREPO`, `SECLEND`, `SECBORROW` | Supported | 5 BD holding period | Same | D4; CRR Art. 224(2)(b) |
| `MARGINLEND` | Supported | 10 BD holding period | Same | D4; CRR Art. 224(2)(c), with Art. 192(3): a capital market-driven transaction gives *"the right to receive margin at least daily"* |
| Any other transaction type | Rejected | The transaction is rejected; its netting sets are INCOMPLETE | Same | D4 |
| Single transactions (no eligible master netting agreement) | Supported | E\* per transaction, summed; several legs lent or received are value-weighted, `Hfx` included (assumption 8 of [PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)) | Same | D5; CRR Art. 223(2), (3), (5), (7) |
| Netting under an eligible master netting agreement | Supported | Netted E\* of the netting set; one position per Issue ID, and net and gross summed over every issue (assumptions 10 and 12 of [PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)) | Same | D5; CRR Art. 220(3), (5) |
| Eligibility of the master netting agreement | Entered | `MNA = Y` is taken as declared | Same | CRR Art. 206: legal conditions the inputs cannot show |
| Repo-style and margin lending in one netting set | Supported | 10 BD for the whole set (assumptions 1 and 10 of [PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)) | Same | CRE22.58; the conservative reading of Art. 224(2). Art. 220(5), p. 312, would group each issue by liquidation period |
| More than 5,000 transactions, illiquid collateral, margin disputes | Supported, conditions entered | 20 BD minimum; doubled after disputes. Entered as two Y/N flags per netting set: the engine counts no trades or disputes and keeps no quarters, so the user judges whether the netting set exceeded 5,000 trades during the preceding quarter, holds illiquid collateral, or falls in the two quarters after more than two long disputes | Same | CRR Art. 224(2), p. 320; Art. 285(3)–(4), p. 421–422 ([RULES.md](RULES.md#margin-period-of-risk)) |
| Holding-period override, remargining frequency | Supported | An override can only lengthen the period; doubled with the rest after disputes | Same | CRR Art. 224(2), 226 |
| Cross-product netting with derivatives | Out of scope | Not representable | Same | D5; SA-CCR does not apply to SFTs |
| Commodity repos, secured lending (20 BD) | Out of scope | No product type for them | Same | D4 |

### Collateral and haircuts

| Item | Status | Behaviour | 0.2.0 prototype | Reason |
| --- | --- | --- | --- | --- |
| Cash | Supported | Haircut 0 | Same | CRR Art. 224 Table 1 |
| Debt of sovereigns, institutions, corporates, securitisations, by CQS and residual maturity | Supported | 10-day haircut from the table, scaled from the 10-day column (assumption 9 of [PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)) | Same | D6; CRR Art. 197(1)(b)–(d), 224 Table 1, 226 |
| Securitisation positions (`SEC`) | Supported, conditions entered | Table 1 securitisation column, CQS 1 to 3. Entered: that the position is not a resecuritisation and has a risk weight of 100 % or lower under Art. 261 to 264 (not registered); entering `SEC` declares both | Same | CRR Art. 197(1)(h), p. 286 |
| Unrated debt of an institution or investment firm | Supported, conditions entered | Treated as CQS 2–3, with an INFO on Checks. Entered: the criteria (a) to (e) of Art. 197(4) (listed, senior, other rated issues of CQS 3 or better, no contrary information, liquid); entering unrated `INST` debt declares them met | Same | CRR Art. 197(4), p. 287; 224(6), p. 321 |
| Equities: main index, other listed | Supported | 20% / 30%, scaled | Same | CRR Art. 197(1)(f) and 198(1)(a) (eligibility), 224 Table 3 |
| Gold | Supported | 20%, scaled | Same | CRR Art. 197(1)(g), 224 Table 3 |
| Funds | Entered | Look-through or highest haircut entered on the leg. Also entered: the conditions of Art. 198(1)(b) (a daily public price quote, investments limited to eligible items); a `FUND` leg is always eligible | Same | CRR Art. 198(1)(b), p. 289; 224(5) |
| Non-eligible securities lent (`OTHER`, or no table row) | Supported | 30%, scaled, in every transaction type, `MARGINLEND` included (assumption 7 of [PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)) | Same | CRR Art. 224(4), p. 321, which names repurchase transactions and securities lending or borrowing |
| Non-eligible collateral received | Supported | Not recognised: excluded from C and the positions | Same | CRR Art. 196, 197, 198(1), 223 |
| 0% haircut | Supported, conditions partly entered | Checked: repo-style, cash and eligible central government debt, one currency, daily remargining. Entered: the 0% risk weight of the securities, core market participant, documentation, settlement. One currency over the whole netting set and `N_R` = 1 are stricter than Art. 227(2)(b)–(c), which apply per transaction and also accept a maturity of one day or less (assumption 6 of [PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)) | Same | CRR Art. 227, p. 322–323; my decision in #141 |
| Currency mismatch | Supported | 8%, scaled, on legs received in another currency; under a master netting agreement, on net positions per currency | Same | CRR Art. 224 Table 4, 220(3) |
| FX rates, market values, ratings (CQS) | Entered | Taken as given; K-SFTs prices nothing | Same | [Assumptions](README.md#assumptions-and-scope) |
| Short-term issue ratings (A-1 and similar) | Out of scope | No input for them | Same | Not in the prototype's tables |
| Own-estimate haircuts, VaR models, internal models | Out of scope | No input for them | Same | D3; CRR Art. 225 deleted by CRR3, Art. 221 out of scope |
| Haircut floors for non-centrally cleared SFTs (CRE56) | Out of scope | Not calculated | Same | D3: a separate scope decision |

### Counterparties, regime and dates

| Item | Status | Behaviour | 0.2.0 prototype | Reason |
| --- | --- | --- | --- | --- |
| Counterparty classes `SOV`, `INST`, `CORP` | Supported for E\* | E\* does not depend on the class; it selects the illustrative risk weight | Same | D5 |
| `QCCP` counterparty class | Rejected | The netting set is INVALID | Computed with a 2% risk weight | D3, D5: exposures to CCPs are out of scope |
| Regime `CRR` | Supported | The only regime | One of two | D1 |
| Regime `BCBS` | Rejected | A netting set set to `BCBS` is INVALID; a default regime of `BCBS` on Params, or a table row limited to `BCBS`, stops the run | Computed as a second regime | D1 |
| Reporting date from 2025-01-01 | Supported | The CRR consolidated text of 26.06.2026 applies | Same | D2 |
| Reporting date before 2025-01-01 | Rejected | The run stops | Computed | D2: the pre-CRR3 text is not registered |
| Reporting currency, settlement currency of the agreement | Entered | Any 3-letter code with an FX rate | Same | Inputs |

### Outputs

| Item | Status | Behaviour | 0.2.0 prototype | Reason |
| --- | --- | --- | --- | --- |
| E\* per netting set | Supported | On Results, with the status. Equal to the CRR's E\* only where no collateral has a shorter residual maturity than the exposure: no maturity-mismatch adjustment is made, and a mismatch is not detected (assumption 11 of [PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)) | Same | D7; CRR Art. 223(5), p. 317–318 |
| Intermediate amounts: positions, scaled haircuts, holding period, ΣE, ΣC, net, gross, N, FX term | Supported | On Results and Positions | Same | D7: exposure with its intermediate amounts for audit |
| Status `VALID`, `INVALID`, `INCOMPLETE`, `NO TRANSACTIONS`; the Checks log | Supported | As PROTOTYPE.md specifies | Same | Run integrity |
| Run class `REGULATORY` / `WHAT-IF` | Supported | WHAT-IF when a parameter or table differs from the reference set | Same | Traceability of the parameter set |
| Risk weight, RWA, own funds requirement | Illustrative | Shown, labelled illustrative | Shown alike with E\* | D7; CRE20 and CRR Articles 92, 114, 121 and 122 are not registered; of the risk-weight table, only the weights of rated institutions are checked, against Art. 120 ([PARAMETER_CHECK.md](PARAMETER_CHECK.md#risk-weight-table)) |
| Risk-weight override | Illustrative | Replaces the table value and makes the run WHAT-IF | Same | Follows the risk weight |
| Home and Dashboard | Supported | Formulas over Results, Checks and the reconciliation: the state of the last run, netting sets by status, E\* of the VALID netting sets with the withheld ones counted beside it, by regime, by counterparty class and the ten largest; nothing after a run that did not complete | None | #367 |
| Reconciliation with a bank's figures | Supported | Per netting set and per transaction, with an amount scale, an absolute and a relative tolerance, a result class for every row and a summary ([RECONCILIATION.md](RECONCILIATION.md)). A reference, not a validation: it promotes no rule | None | #365 |
| Bank files | Supported | CSV or text (semicolon, comma or tab; UTF-8 or Windows-1252) and the first sheet of a workbook, checked against a contract before anything is written ([BANK_FILES.md](BANK_FILES.md)); workbooks in Excel only | None | #366 |
| Maturity mismatch, the SCRA sovereign floor, CVA, buffers, Pillar 2, large exposures, leverage, reporting | Out of scope | Not calculated | Same | The [first scope](README.md#scope); Section 5 of Chapter 4 (maturity mismatch) is not registered |

<a id="prototype-departures"></a>

## 🔧 Prototype departures

Every departure that PROTOTYPE.md lists, and every assumption it states, is
resolved here or assigned to the issue that resolves it.

| Departure | Resolution |
| --- | --- |
| Two regimes, `CRR` and `BCBS` | CRR only; BCBS rejected (#248) |
| QCCP counterparty class | Rejected (#248) |
| Outputs E\*, RW, RWA, own funds | D7: E\* and intermediate amounts supported; RW, RWA and own funds illustrative and labelled (#248) |
| Products | D4 closed: all five supported |
| Haircut-table eligibility | D6 closed: as the prototype |
| Formulas and tables not checked against the registered copies | #173 traces and checks every supported rule; the risk-weight table stays unchecked while it is illustrative |
| Demo expected values outside the test-case format | Converted by #174: each of the 11 netting sets of the demo portfolio is a fixture `illustrative-*` with an expected file in the test-case format (the three refusals above included); the demo file stays for the TestCatalogue |
| `src/core/` reads and writes sheets; the formulas live in `src/modules/` | [Architecture waiver](#architecture-waiver) until v1.0.0; separated by #249 |
| Assumption 1, mixed netting sets at 10 BD | Kept, supported |
| Assumption 2, one haircut per issue | Kept: differing descriptions make the netting set INVALID |
| Assumption 3, short-term risk weight only when every transaction qualifies | Kept, illustrative with the risk weight |
| Assumption 4, CRE20 locators by section | Illustrative with the risk weight; checked if the risk weight is ever supported |
| Assumption 5, expected values illustrative | #174 keeps the reference class honest |
| Assumption 6, 0% adjustment stricter than Art. 227(2)(b)–(c) | Decided 2026-12-01: kept, supported |
| Assumption 7, 30% for non-eligible securities lent under margin lending | Decided 2026-12-01: kept, supported |
| Assumption 8, value weighting of the legs lent and of `Hfx` | Decided 2026-12-01: kept, supported |
| Assumption 9, scaling from the 10-day column | Decided 2026-12-01: kept, supported; #174 states the rounding tolerance |
| Assumption 10, one holding period and one position per issue | Decided 2026-12-01: kept, supported |
| Assumption 11, no maturity mismatch | Decided 2026-12-01: a scope limit; E\* supported without a mismatch only |
| Assumption 12, net and gross summed over every issue | Decided 2026-12-01: kept, supported |

<a id="architecture-waiver"></a>

## 🏗️ Architecture waiver

`src/core/` must never touch Excel, and the workbook depends on the core,
never the reverse ([REPOSITORY_STRUCTURE.md](../REPOSITORY_STRUCTURE.md#-dependency-direction)).
The prototype breaks both rules. By my decision of 2026-10-30:

| Item | Waiver |
| --- | --- |
| Scope | `CORE_Engine` keeps module-level run state, and `M_Main` calls `M_Engine` and the run counters of `CORE_Engine` directly. Since #249 the formulas are in `CORE_Formulas` (`src/core/`), which `CORE_Engine` and the facade `SFT_Formulas` call, and the reading and writing of the sheets is in `M_Engine` and `M_Sheets` (`src/workbook/`) |
| Owner | Me |
| Mitigations | The facade stays the only entry point of the workbook; the LibreOffice regression and the Excel run cover the engine end to end; every v0.3.0 fixture fixes the results before the code moves |
| Ends | When [#249](https://github.com/danielep71/K-SFTs/issues/249) separates the core from the worksheet code, before the v1.0.0 contract is frozen ([#177](https://github.com/danielep71/K-SFTs/issues/177)) |
| Follow-up trigger | #177 cannot start while #249 is open |
| Status | Since #249 `src/core/` touches no worksheet, which the `vba-core` gate checks; the formulas are in `CORE_Formulas` and the sheet reading and writing in `M_Engine` and `M_Sheets`. [REPOSITORY_STRUCTURE.md](../REPOSITORY_STRUCTURE.md#-dependency-direction) admits the run state of `CORE_Engine` and the direct calls of `M_Engine` and `M_Main` to it. The waiver ends when #249 closes, after its Excel run |

<a id="deferred-beyond-v100"></a>

## 📦 Deferred beyond v1.0.0

None of these is planned; each needs its own issue and my decision:

- a custom user interface beyond the K-SFTs Ribbon tab, the navigation bar and the sheet buttons: a task pane or a
  user form (the Ribbon was brought into v1.0.0 by my decision of 2026-12-06,
  [#342](https://github.com/danielep71/K-SFTs/issues/342), [RIBBON.md](../RIBBON.md));
- advanced CSV import;
- a standalone Python engine;
- new prudential methods: internal models (CRR Art. 221, CRE32, CRE53), the
  Financial Collateral Simple Method (Art. 222), CCP-cleared SFTs (CRE54), the
  CRE56 haircut floors;
- a supported risk weight, RWA or own funds requirement, which needs CRE20
  and CRR Articles 114, 121 and 122 registered and checked (Article 120 is,
  since #371);
- comparison with an external implementation (an `IMPL-` reference,
  [TEST_CASES.md](TEST_CASES.md#reference-classes)).
