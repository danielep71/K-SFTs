# 📐 Methodology

This directory records **what K-SFTs will implement and on what
authority**: the controlling and reference texts with their dates, the
primary-source provenance of every rule, the scope decisions, assumptions,
and the trace from each rule to its formula, code and tests. The numerical
test-case contract is in [TEST_CASES.md](TEST_CASES.md), the supported scope
of v1.0.0 in [SUPPORT_MATRIX.md](SUPPORT_MATRIX.md), the rules transcribed
from the controlling text in [RULES.md](RULES.md) and the check of the
template's parameters in [PARAMETER_CHECK.md](PARAMETER_CHECK.md), the comparison
with a bank's figures in [RECONCILIATION.md](RECONCILIATION.md) and the contract of a bank
file in [BANK_FILES.md](BANK_FILES.md); copies of
the texts relied on are in [sources/](sources/README.md). No derivative
SA-CCR content applies here.

> [!IMPORTANT]
> The evidence of the v0.3.0 milestone, issue by issue, with what was run in
> Excel and what only in LibreOffice and the open findings, is in
> [ASSURANCE.md](ASSURANCE.md).
>
> **Status on 2026-12-01: the rules are traced; none is validated.** The
> sources, their roles and the first scope are decided. On 2026-10-30 I
> decided the supported scope of v1.0.0 and closed D4, D6 and D7
> ([SUPPORT_MATRIX.md](SUPPORT_MATRIX.md), #172). On 2026-12-01 the rules
> of that scope entered the [traceability](#traceability) table (#173):
> each is transcribed from the registered CRR copy, with its page, in
> [RULES.md](RULES.md), and every parameter of the template is compared
> with it in [PARAMETER_CHECK.md](PARAMETER_CHECK.md). No rule is
> validated: no `published` or `independent` case exists yet. The
> differences found between the CRR text and the code, the template or
> these documents are listed in [RULES.md](RULES.md#differences-found). The
> same day I registered Article 285, to which Article 224(2) refers, and
> decided the others without changing a calculation: each is kept as an
> assumption or a scope limit of [PROTOTYPE.md](PROTOTYPE.md) and
> [SUPPORT_MATRIX.md](SUPPORT_MATRIX.md), and the citations of these
> documents are corrected, and the same corrections were made the same day
> in the VBA `REFERENCE` comments and in the template, listed in
> [RULES.md](RULES.md#citation-corrections); none remains open.

<a id="regulatory-basis"></a>

## ⚖️ Regulatory basis

Decided by me on 2026-10-24 in
[#8](https://github.com/danielep71/K-SFTs/issues/8) (D1).

| Role | Source | Use |
| --- | --- | --- |
| **Controlling** | EU Capital Requirements Regulation, Regulation (EU) No 575/2013, incorporating the amendments of Regulation (EU) 2024/1623 (CRR3) | The calculation specification. Every implemented rule cites a CRR article and paragraph. The original 2013 text is insufficient: CRR3 changed the relevant provisions |
| **Methodological reference** | Basel Framework, the in-force version of each chapter | Explains intent and structure. It never overrides the CRR and is not a calculation regime |
| **Interpretation** | EBA Single Rulebook Q&As | Edge cases and the line between calculation outputs and reporting measures. Each answer is checked against the regulatory version it was given under before it is relied on |

SFTs have their own collateral and netting methods: the Basel Framework
directs them to the credit risk mitigation framework, while SA-CCR covers
mainly derivatives and long-settlement transactions. No SA-CCR rule applies.

### CRR provisions

| Articles | Role in the SFT methodology |
| --- | --- |
| 220 | Supervisory volatility adjustments for transactions covered by eligible master netting agreements |
| 221 | Internal models approach for master netting agreements (out of scope, below) |
| 222 | Financial Collateral Simple Method (out of scope, below) |
| 223 | Financial Collateral Comprehensive Method: the core exposure and collateral adjustment |
| 224, 226, 227 | Supervisory volatility adjustments, their scaling, and the conditions for a 0% adjustment |
| 285(2) to (4) | Margin period of risk, with which Article 224(2) aligns the minimum holding period of a large or illiquid netting set and after margin-call disputes |
| 192 to 198, 205 to 207 | Definitions, among them the capital market-driven transaction of Article 192(3) on which the 10 BD of margin lending rests; collateral eligibility (Articles 196 and 197, and Article 198 for the comprehensive method); and the requirements for master netting agreements and financial collateral that an implementation also needs |

Article 225 (own-estimate volatility adjustments) is deleted by Regulation
(EU) 2024/1623.

### Basel chapters

| Chapter | Use |
| --- | --- |
| CRE50, CRE51 | Definitions, transaction scope and the selection of the applicable approach |
| CRE22 | Financial collateral, supervisory haircuts, holding periods, remargining and master netting |
| CRE32 | IRB provisions, including the VaR-model approach for SFTs (out of scope, below) |
| CRE53 | Internal models method (out of scope, below) |
| CRE54 | Exposures to central counterparties (out of scope, below) |
| CRE56 | Minimum haircut floors for certain SFTs: a separate requirement whose jurisdictional applicability is to be assessed (out of scope, below) |

<a id="scope"></a>

## 🎯 First scope

Decided by me on 2026-10-24 in #8:

- **Approach (D3):** the Financial Collateral Comprehensive Method (CRR
  Article 223) with supervisory volatility adjustments (Articles 224, 226,
  227).
- **Netting (D5):** bilateral SFTs, as single transactions or under an
  eligible master netting agreement (Article 220, with the requirements of
  Article 206).

**Separate scope decisions**, each needing its own issue before any work:
the internal models approach (CRR Article 221, CRE32, CRE53), CCP-cleared
SFTs (CRE54), the CRE56 haircut floors, the Financial Collateral Simple
Method (Article 222), and other prudential measures such as large exposures,
leverage or reporting.

Products (D4), collateral (D6) and outputs (D7) were decided by me on
2026-10-30 in #172: all five products, the prototype's collateral rules, and
E\* with its intermediate amounts as the supported output, the risk weight,
RWA and own funds requirement being illustrative. CCP exposures are out of
scope. The [support matrix](SUPPORT_MATRIX.md) gives every combination.

<a id="version-applicability"></a>

## 📅 Version applicability

A calculation uses the version of the controlling text that applies on its
calculation date; for a test case, its `valuation_date`. Decided 2026-10-24
in #8 (D2). The table below is read by `tools/check_test_cases.py`: an
expected result is accepted only for a regime listed here, and only when its
case's `valuation_date` falls within that row's dates. A blank *To* means no
later version is registered yet.

| Regime | Source ID | From | To |
| --- | --- | --- | --- |
| `CRR` | `CRR` | 2025-01-01 | |

**Why 2025-01-01:** Regulation (EU) 2024/1623 applies from 1 January 2025
(its Article 2), and none of its points amending Articles 194 to 227 (points
(111) to (133) of its Article 1) is among those applying from 9 July 2024.
In the registered consolidated text, the only amendment markers within
Articles 192 to 228 are M5, M8, M9, M17 (Regulation (EU) 2024/1623) and the
corrigendum C2: none of the later acts M18 to M21 changes them. In Article 285,
paragraphs (2) to (4), to which Article 224(2) refers, carry only C2; M17 marks
paragraphs 7 and 7a. In Article 120 (rated institutions, illustrative
weights), M17 marks paragraphs 1 and 2 (Tables 1 and 2) and C2 paragraph 3:
the earlier text gave 50 % to credit quality step 2 for a residual maturity
of more than three months
([PARAMETER_CHECK.md](PARAMETER_CHECK.md#short-term-condition)). Calculation
dates before 1 January 2025 need the pre-CRR3 text, which is not registered,
and are not supported.

<a id="source-register"></a>

## 📚 Source register

Cite sources by ID in code `REFERENCE` sections, in the
[traceability](#traceability) table and in test cases. Reference values may
only come from a source in this register; add a row before citing a new one.
A later version is a new row, not an edit. Retrieval details, hashes and
reuse terms are in [sources/README.md](sources/README.md).

| ID | Role | Source | Version | Status |
| --- | --- | --- | --- | --- |
| `CRR` | Controlling | Regulation (EU) No 575/2013, consolidated text | 26.06.2026, version 021.001 | **Relied on.** Copy in `sources/`: page 1 and pages 281 to 323 (Chapter 4, Articles 192 to 227, and the start of Article 228). Read on 2026-10-24: Article 220(1)–(5) in full; Articles 221, 223(1) and 224(1) in part; the headings of Articles 222 to 228. Read on 2026-10-29 to check the workbook text ([#197](https://github.com/danielep71/K-SFTs/issues/197)): Articles 220(3), 223(6)–(7), 224 (Tables 1, 3 and 4, paragraphs 2 and 4 to 6), 226 and 227; the prototype's haircut table equals Tables 1, 3 and 4 (10-day column). Read on 2026-12-01 for #173: Articles 192(1)–(3), 196, 197, 198(1), 220, 221(7), 223, 224, 226 and 227 in full; the formulas of Articles 220(3), 223(2), (3), (5) and (7) and 226 and Tables 1, 3 and 4 of Article 224(1) are transcribed with their pages in [RULES.md](RULES.md) and checked against the rendered pages, and every parameter of the template is compared with them in [PARAMETER_CHECK.md](PARAMETER_CHECK.md). Article 285, to which Article 224(2) refers, was not in that copy. Second extract, also in `sources/`: page 1 and pages 421 to 423 of the same file (Article 285 and the start of Article 286). Article 285 (pages 421–423) read and transcribed on 2026-12-01 for #173: paragraphs (2) to (4) in [RULES.md](RULES.md#margin-period-of-risk), and the 20 BD and the doubling checked in [PARAMETER_CHECK.md](PARAMETER_CHECK.md). Third extract, also in `sources/`: page 1 and pages 173 to 174 of the same file (Article 120, with the end of Article 119 and the start of Article 121). Article 120 (pages 173–174) read on 2026-12-17 for #371: Tables 1 and 2 compared with the weights of rated institutions and paragraphs (2) and (3) with the short-term condition in [PARAMETER_CHECK.md](PARAMETER_CHECK.md#short-term-condition); the weights stay illustrative (D7) |
| `CRR3` | Controlling (amending act) | Regulation (EU) 2024/1623 | OJ L, 19.6.2024 | Read on 2026-10-24 for its date of application only (Article 2) and the list of its points amending Articles 194 to 227 |
| `CRE22` | Methodological reference | Basel Framework, CRE22 *Standardised approach: credit risk mitigation* | In force 1 January 2023, published 26 November 2020 | **Relied on.** Copy in `sources/` (the chapter PDF of this version). CRE22.40 to CRE22.65 read on 2026-10-24; on 2026-10-29 the prototype's haircut table was found equal to CRE22.49 (#197). CRE22.34 to CRE22.39 read on 2026-12-01, and the paragraphs that RULES.md cites read again, as explanations only (#173). Formulas are not yet transcribed |
| `CRE22-2028` | Methodological reference | CRE22, future version | In force 1 November 2028, published 28 October 2025 | Registered, not relied on |
| `CRE32` | Methodological reference | CRE32 *IRB approach: risk components* | In force 1 January 2023, published 27 March 2020 (future version in force 1 November 2028) | Copy in `sources/`; not read; out of scope |
| `CRE50` | Methodological reference | CRE50 *Counterparty credit risk definitions and terminology* | In force 15 December 2019, published 5 July 2024 | Copy in `sources/`; not read |
| `CRE51` | Methodological reference | CRE51 *Counterparty credit risk overview* | In force 1 January 2023, published 27 March 2020 (future version in force 1 November 2028) | Copy in `sources/`; CRE51.8 read on 2026-10-29 (#197) |
| `CRE53` | Methodological reference | CRE53 *Internal models method for counterparty credit risk* | In force 1 January 2023, published 5 June 2020 | Copy in `sources/`; not read; out of scope |
| `CRE54` | Methodological reference | CRE54 *Capital requirements for bank exposures to central counterparties* | In force 1 January 2023, published 27 March 2020 | Copy in `sources/`; CRE54.7 read on 2026-10-29 (#197); out of scope |
| `CRE56` | Methodological reference | CRE56 *Minimum haircut floors for securities financing transactions* | In force 1 January 2023, published 1 July 2021 | Copy in `sources/`; CRE56.1 and 56.2 read on 2026-10-29 (#197); out of scope until its applicability is assessed |
| `EBA-QA-2017_3375` | Interpretation | Maturity mismatch for exposures under master netting agreements (CRR Article 220) | Final, published 24/07/2020 | Copy in `sources/`. **Pre-CRR3:** it names the own-estimates approach (Article 225, now deleted) and Articles 223 to 226; to be re-checked against Article 220 as amended before reliance |
| `EBA-QA-2015_2010` | Interpretation | EAD of over-collateralised SFTs under the FCCM (COREP C 07.00) | Final, published 26/11/2021 | Copy in `sources/`. Reporting Q&A; pre-CRR3; to be re-checked before reliance |
| `EBA-QA-2017_3590` | Interpretation | Original exposure value of SFTs under Article 220 (large exposures, C 28.00) | Final, published 04/10/2019 | Copy in `sources/`. Reporting Q&A; pre-CRR3; to be re-checked before reliance |
| `EBA-QA-2022_6630` | Interpretation | Notional and current-market-value concepts for SFTs (COREP C 34.02) | Final, published 28/04/2023 | Copy in `sources/`. Reporting Q&A; pre-CRR3; to be re-checked before reliance |

An external implementation, the only source of an `independent` reference
value, is registered with an ID starting `IMPL-`
([reference classes](TEST_CASES.md#reference-classes)). None is registered.

The consolidated CRR has no legal effect, as its first page states; the
authentic text is the one published in the Official Journal. The Basel
Framework is a standard for jurisdictions to implement, not law. EBA Q&As
are non-binding.

<a id="assumptions-and-scope"></a>

## 🧭 Assumptions

| Topic | Current position |
| --- | --- |
| Units | Amounts in a stated currency, unscaled; rates and haircuts as decimals; periods in years unless the name says otherwise ([VBA_HOUSE_STYLE.md](../VBA_HOUSE_STYLE.md#units-and-domains)). Test cases follow the same rules ([TEST_CASES.md](TEST_CASES.md#fixture-format)) |
| Inputs | Transaction, collateral and netting-set data supplied by the caller. K-SFTs will not price securities or source market data or ratings. The FX rates are inputs too: Download prices on Params can fill them, on a user's request, with the closing price of each pair or the ECB reference rate of the reporting date (#397); a run reads only the table |
| Supervisory parameters | Taken only from a registered controlling text, recorded with its locator, and never typed in code without a `REFERENCE` |
| Numeric conventions | `Double` arithmetic, no intermediate rounding; tolerances are explicit on every expected value ([TEST_CASES.md](TEST_CASES.md#tolerance)) (D8) |
| Calculation outputs and reporting | A calculation output (such as the fully adjusted exposure value E*) is kept distinct from any reporting measure; the reporting Q&As in the register are used to draw that line, not as calculation rules |
| Derivative SA-CCR | Out of scope. No SA-CCR formula, supervisory factor, bucket, threshold or example is a default or a reference here |

<a id="open-decisions"></a>

## ❓ Open decisions

The decisions are listed in
[REPOSITORY_STRUCTURE.md](../REPOSITORY_STRUCTURE.md#-open-product-and-methodology-decisions).
D1, D2, D3, D5 and D8 are closed by this document and
[TEST_CASES.md](TEST_CASES.md); D4, D6 and D7 by
[SUPPORT_MATRIX.md](SUPPORT_MATRIX.md) on 2026-10-30 (#172). Each rule they
admit enters the [traceability](#traceability) table through #173.

<a id="regime-differences"></a>

## 🔀 CRR and Basel

There is one calculation regime, `CRR`; the prototype's `BCBS` regime is
rejected from v1.0.0 ([SUPPORT_MATRIX.md](SUPPORT_MATRIX.md), #248). Where the Basel reference differs
from the CRR, the CRR applies and the difference is recorded here before any
code depends on it, so that the method stays explainable. Both texts define
the exposure of SFTs under a master netting agreement with a
current-exposure term, a net-exposure and a gross-exposure term over the
security issues or groups, and currency-mismatch adjustments (CRR
Article 220(2)–(3); CRE22.64–22.65). I compared them term by term on
2026-12-01 (#173), after the prototype's code came to depend on them: the
formulas, weights and 10-day haircuts agree. The differences are recorded
in [RULES.md](RULES.md#differences-found): the CRR scales from the column of
the liquidation period, which the code reproduces only to the rounding of
the tables ([DIFF-03](RULES.md#diff-03)); it groups securities by
liquidation period and writes its sums up to N
([DIFF-02](RULES.md#diff-02), [DIFF-14](RULES.md#diff-14)); its 0%
adjustment conditions differ from CRE22.36 and CRE22.37
([DIFF-04](RULES.md#diff-04)); and the 10 BD of CRE22.58 for mixed netting
sets has no counterpart in the CRR ([DIFF-02](RULES.md#diff-02)). The 20 BD
for large or illiquid netting sets and the doubling after disputes of
CRE22.58 are in CRR Article 285(3) and (4), registered on 2026-12-01
([DIFF-01](RULES.md#diff-01)); the CRR measures the disputes against the
applicable margin period of risk where CRE22.58 takes the bank's estimate.
On 2026-12-01 I kept DIFF-02, DIFF-03, DIFF-04 and DIFF-14 as assumptions
of [PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points).

<a id="traceability"></a>

## 🔗 Traceability

Every implemented rule is traced **source → article and paragraph →
effective date → formula → test case**. Rule IDs are
`CRR.<article>[.<paragraph>]`, for example `CRR.220.3`. A rule enters this
table when code first implements it.

| Rule ID | Source | Article and paragraph | Effective from | Formula | Implemented in | Cases | Status |
| --- | --- | --- | --- | --- | --- | --- | --- |
| `CRR.197.1` | `CRR`; CRE22.34, CRE22.45 | Art. 197(1), with Art. 196; p. 285–286 | 2025-01-01 | [Eligible when the leg's key is in the haircut table](RULES.md#crr-197-1) | `CORE_Engine.FindHaircut`, `CORE_Engine.LoadHaircutTable` | `illustrative-non-eligible-collateral-fund` | Implemented, not validated |
| `CRR.197.4` | `CRR`; CRE22.34 | Art. 197(4); p. 287 | 2025-01-01 | [Unrated `INST` debt eligible, criteria assumed met](RULES.md#crr-197-4) | `CORE_Engine.FindHaircut` | None yet | Implemented, not validated |
| `CRR.198.1` | `CRR`; CRE22.45 | Art. 198(1); p. 289 | 2025-01-01 | [`EQUITY_LISTED` and `FUND` eligible](RULES.md#crr-198-1) | `CORE_Engine.FindHaircut` | `illustrative-no-master-netting-agreement`, `illustrative-non-eligible-collateral-fund` | Implemented, not validated |
| `CRR.220.2` | `CRR`; CRE22.65 | Art. 220(2); p. 309–310 | 2025-01-01 | [`E_s` per issue; `E_k^fx` per currency other than the settlement currency](RULES.md#crr-220-2) | `CORE_Engine.AddToPositions`, `CORE_Engine.PositionFor`, `CORE_Engine.AddLegValue`, `CORE_Engine.FinishOneNetted` | `illustrative-mna-mixed-products`, `illustrative-usd-settlement-sovereign`, `illustrative-currency-mismatch-per-currency` | Implemented, not validated |
| `CRR.220.3` | `CRR`; CRE22.64, CRE22.65 | Art. 220(3); p. 310–312 | 2025-01-01 | [`E* = max(0, ΣE − ΣC + 0.4·net + 0.6·gross/sqrt(N) + Σ abs(E_k^fx)·Hfx)`](RULES.md#crr-220-3) | `SFT_Formulas.SFT_ExposureNetted`, `SFT_Formulas.SFT_NetExposure`, `SFT_Formulas.SFT_GrossExposure`, `SFT_Formulas.SFT_IssueCount`, `CORE_Engine.FinishNetted`, `CORE_Engine.FinishOneNetted` | `illustrative-single-reverse-repo-bund`, `illustrative-mna-mixed-products`, `illustrative-over-collateralised`, `illustrative-short-term-scra-institution`, `illustrative-usd-settlement-sovereign`, `illustrative-currency-mismatch-per-currency`, `illustrative-non-eligible-collateral-fund`, `illustrative-large-netting-set-disputes`, `illustrative-holding-period-large`, `illustrative-holding-period-disputes`, `illustrative-zero-haircut-overnight`, `illustrative-zero-haircut-not-declared`; FormulaTest F-16 to F-25 | Implemented, not validated |
| `CRR.220.5` | `CRR`; CRE22.65 | Art. 220(5); p. 312 | 2025-01-01 | [A group of securities is an Issue ID](RULES.md#crr-220-5) | `CORE_Engine.AddToPositions`, `CORE_Engine.CheckIssues` | `illustrative-mna-mixed-products`, `illustrative-currency-mismatch-per-currency` (an issue held in two transactions) | Implemented, not validated |
| `CRR.223.1` | `CRR`; CRE22.43, CRE22.52 | Art. 223(1), second subparagraph; p. 316 | 2025-01-01 | [`Hfx` on collateral in another currency than the exposure](RULES.md#crr-223-1) | `CORE_Engine.ApplyHaircut`, `SFT_Formulas.SFT_ExposureSingle` | `illustrative-no-master-netting-agreement` (GBP collateral); FormulaTest F-13 | Implemented, not validated |
| `CRR.223.2` | `CRR`; CRE22.46 | Art. 223(2); p. 317 | 2025-01-01 | [`C·(1 − Hc − Hfx)`](RULES.md#crr-223-2) | `CORE_Engine.ApplyHaircut`, `SFT_Formulas.SFT_ExposureSingle` | `illustrative-no-master-netting-agreement`, `illustrative-no-mna-single-transaction`, `illustrative-no-mna-floor-per-transaction`; FormulaTest F-12, F-13 | Implemented, not validated |
| `CRR.223.3` | `CRR`; CRE22.46 | Art. 223(3); p. 317 | 2025-01-01 | [`E·(1 + He)`](RULES.md#crr-223-3) | `CORE_Engine.ApplyHaircut`, `SFT_Formulas.SFT_ExposureSingle` | `illustrative-no-master-netting-agreement`, `illustrative-no-mna-single-transaction`, `illustrative-no-mna-floor-per-transaction` | Implemented, not validated |
| `CRR.223.5` | `CRR`; CRE22.46 | Art. 223(5); p. 317–318 | 2025-01-01 | [`E*_t = max(0, E·(1 + He) − C·(1 − Hc − Hfx))`, summed over the netting set](RULES.md#crr-223-5) | `SFT_Formulas.SFT_ExposureSingle`, `CORE_Engine.FinishSingles` | `illustrative-no-master-netting-agreement`, `illustrative-no-mna-single-transaction`, `illustrative-no-mna-floor-per-transaction` (E\* floored per transaction); FormulaTest F-12 to F-15 | Implemented, not validated |
| `CRR.223.7` | `CRR`; CRE22.55 | Art. 223(7); p. 318 | 2025-01-01 | [`H = Σ a_i·H_i`, value weights](RULES.md#crr-223-7) | `CORE_Engine.FinishSingles`, `CORE_Engine.ApplyHaircut` | `illustrative-no-master-netting-agreement` (two legs received for one transaction at their own haircuts) | Implemented, not validated |
| `CRR.224.1` | `CRR`; CRE22.49, CRE22.51, CRE22.52 | Art. 224(1), Tables 1, 3 and 4, with Art. 223(6); p. 318–320 | 2025-01-01 | [`H10` from the 10-day column; `Hfx` 8 %](RULES.md#crr-224-1) | `CORE_Engine.LoadHaircutTable`, `CORE_Engine.FindHaircut`, `CORE_Engine.MaturityBand`, `CORE_Engine.LoadParams` | Every `VALID` case, for example `illustrative-mna-mixed-products` | Implemented, not validated |
| `CRR.224.2` | `CRR`; CRE22.56 to CRE22.58 | Art. 224(2), with Art. 192(3); p. 320, p. 281 | 2025-01-01 | [`T_M` 5 BD repo-style, 10 BD margin lending; 20 BD and doubling through Art. 285](RULES.md#crr-224-2) | `SFT_Formulas.SFT_HoldingPeriod`, `CORE_Engine.MinimumHolding`, `CORE_Engine.HoldingFor`, `CORE_Engine.CheckHoldingOverride`, `CORE_Engine.ComputeNettingSets` | `illustrative-single-reverse-repo-bund` (5 BD), `illustrative-no-master-netting-agreement` (10 BD, margin lending) and every other `VALID` case; FormulaTest F-01 to F-07 | Implemented, not validated |
| `CRR.224.4` | `CRR`; CRE22.54 | Art. 224(4); p. 321 | 2025-01-01 | [Non-eligible securities lent: `H10` = 0.30](RULES.md#crr-224-4) | `CORE_Engine.FindHaircut` | `illustrative-non-eligible-collateral-fund` | Implemented, not validated |
| `CRR.224.5` | `CRR`; CRE22.49 | Art. 224(5); p. 321 | 2025-01-01 | [Fund `H10` as entered](RULES.md#crr-224-5) | `CORE_Engine.FindHaircut`, `CORE_Engine.ReadLegAsset` | `illustrative-non-eligible-collateral-fund` | Implemented, not validated |
| `CRR.224.6` | `CRR`; CRE22.49 | Art. 224(6); p. 321 | 2025-01-01 | [Unrated `INST` debt as CQS 2 to 3](RULES.md#crr-224-6) | `CORE_Engine.FindHaircut` | None yet | Implemented, not validated |
| `CRR.226` | `CRR`; CRE22.59 | Art. 226; p. 321 | 2025-01-01 | [`H = H10·sqrt((N_R + T_M − 1)/10)`](RULES.md#crr-226) | `SFT_Formulas.SFT_ScaledHaircut`, `CORE_Engine.ApplyHaircut`, `CORE_Engine.FinishOneNetted` | `illustrative-large-netting-set-disputes` (N_R = 3, 40 BD), `illustrative-holding-period-large`, `illustrative-holding-period-disputes` and every other `VALID` netted case; FormulaTest F-08 to F-11 | Implemented, not validated |
| `CRR.227` | `CRR`; CRE22.60, CRE22.36, CRE22.37 | Art. 227(1) to (3); p. 322–323 | 2025-01-01 | [`H = Hfx = 0` when declared; visible conditions checked](RULES.md#crr-227) | `CORE_Engine.CheckZeroHaircut`, `CORE_Engine.ApplyHaircut`, `CORE_Engine.FinishOneNetted` | `illustrative-zero-haircut-overnight`, and `illustrative-zero-haircut-not-declared` for the contrast | Implemented, not validated |
| `CRR.285.3` | `CRR`; CRE22.58 | Art. 285(3), through Art. 224(2); p. 421–422 | 2025-01-01 | [`T_M = max(minimum, 20 BD, override)` for more than 5,000 trades during the preceding quarter or illiquid collateral, entered by the user](RULES.md#crr-285-3) | `SFT_Formulas.SFT_HoldingPeriod`, `CORE_Engine.HoldingFor`, `CORE_Engine.ReadNettingSet`, `CORE_Engine.CheckHoldingOverride`, `CORE_Engine.LoadParams` | `illustrative-holding-period-large`, `illustrative-large-netting-set-disputes`; FormulaTest F-02, F-03 | Implemented, not validated |
| `CRR.285.4` | `CRR`; CRE22.58 | Art. 285(4), through Art. 224(2); p. 422 | 2025-01-01 | [`T_M` doubled after more than two long margin-call disputes in the two preceding quarters, entered by the user](RULES.md#crr-285-4) | `SFT_Formulas.SFT_HoldingPeriod`, `CORE_Engine.HoldingFor`, `CORE_Engine.ReadNettingSet` | `illustrative-holding-period-disputes`, `illustrative-large-netting-set-disputes`; FormulaTest F-03, F-07 | Implemented, not validated |

- **Formula** is transcribed in `docs/methodology/` from the registered
  copy, naming the page and the formula or table it comes from, and checked
  against it: each links to its section of [RULES.md](RULES.md), which
  quotes the provision. Pages are those printed on the consolidated text.
- **Effective from** is the first calculation date of the registered
  version ([version applicability](#version-applicability)).
- **Cases** lists the cases of `tests/fixtures/` that exercise the rule, and
  the FormulaTest rows (F-01 to F-28) of the template; a case cites the rule
  in the `rule` of an expected output where the output is the rule's result,
  and is otherwise listed for exercising it. Every one is `illustrative`
  ([TEST_CASES.md](TEST_CASES.md#prototype-input-keys)): the expected values
  come from the Python reference that I wrote beside the engine, so no case
  validates a rule.
- The risk weight, RWA and own funds requirement are illustrative (D7) and
  have no row: CRR Articles 92, 114, 121 and 122 are not registered, and
  Article 120, registered for the weights of rated institutions, is checked
  in [PARAMETER_CHECK.md](PARAMETER_CHECK.md#short-term-condition) without
  making them supported ([RULES.md](RULES.md#outside-the-traced-scope)).
- **Status** is the validation status of the
  [completeness policy](TEST_CASES.md#completeness-policy): `illustrative`
  cases never validate a rule, so it stays *Implemented, not validated*.
- A Basel paragraph that explains a rule may be added in **Source** next to
  the CRR, never instead of it.

## 📏 Rules

- Every formula, parameter or threshold used later cites its registered
  controlling source and locator here: the rules in [RULES.md](RULES.md),
  the parameters in [PARAMETER_CHECK.md](PARAMETER_CHECK.md).
- No derivative SA-CCR content is a default for SFTs.
- Source documents are copied only under their publishers' terms, recorded
  in [sources/README.md](sources/README.md), and never edited.
