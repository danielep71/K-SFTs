# 📜 Rules of the supported scope

This document transcribes **every CRR rule that K-SFTs implements for the
supported scope** ([SUPPORT_MATRIX.md](SUPPORT_MATRIX.md)) from the registered
copy of the controlling text, and states each in the notation of the code.
It is the **Formula** reference of the [traceability](README.md#traceability)
table (#173). The parameters of the template are checked value by value in
[PARAMETER_CHECK.md](PARAMETER_CHECK.md).

> [!IMPORTANT]
> **Status on 2026-12-01: transcribed and checked against the registered
> copy; not validated.** Each provision below was read on the page cited and
> each formula compared with the code. No rule is validated: no `published`
> or `independent` case exists
> ([completeness policy](TEST_CASES.md#completeness-policy)). The cases
> named under *Evidence* are the prototype's `illustrative` values. Where the
> code, the template or a document differs from the CRR text, the difference
> is listed under [Differences found](#differences-found). By my decision of
> 2026-12-01, no calculation changes: Article 285 is registered
> ([CRR.285.3](#crr-285-3), [CRR.285.4](#crr-285-4)), the other differences
> are kept as assumptions or scope limits of [PROTOTYPE.md](PROTOTYPE.md)
> and [SUPPORT_MATRIX.md](SUPPORT_MATRIX.md), and the citations of these
> documents are corrected. The same citation corrections in the VBA
> `REFERENCE` comments and in the template were made on 2026-12-01 and are
> listed in [Citation corrections](#citation-corrections); none remains
> open.

## Contents

- [How to read this document](#how-to-read)
- [Eligibility of collateral](#eligibility)
- [Master netting agreements](#master-netting-agreements)
- [Single transactions](#single-transactions)
- [Supervisory volatility adjustments](#volatility-adjustments)
- [Scaling and the 0% adjustment](#scaling-and-zero)
- [Margin period of risk](#margin-period-of-risk)
- [Outside the traced scope](#outside-the-traced-scope)
- [Differences found](#differences-found)
- [Citation corrections](#citation-corrections)

<a id="how-to-read"></a>

## 📖 How to read this document

- **Source.** Only the registered copies of
  [sources/](sources/README.md) are cited: `CRR`, the consolidated text of
  26.06.2026, applying from 2025-01-01
  ([version applicability](README.md#version-applicability)), in two
  extracts of the same file, and `CRE22`, in force from 1 January 2023,
  which explains a rule and never replaces it.
- **Locator.** *p. 317 (PDF page 38)*: the page number printed on the
  consolidated text, then the page of the registered extract. The first
  extract holds page 1 and pages 281 to 323, so the printed page is the PDF
  page plus 279. The extract of Article 285 holds page 1 and pages 421 to
  423: *p. 421 (Art. 285 extract, PDF page 2)*, the printed page being the
  PDF page plus 419.
- **Quotation.** The operative sentence, copied from the page; line breaks
  and soft hyphens are removed and omissions are marked […], nothing else.
  A formula that the PDF prints as an image was read on the rendered page
  and is written in plain text.
- **Notation.** The names of the code (`SFT_Formulas`, `CORE_Engine`):
  `E`, `C` market values in the reporting currency; `H10` the haircut of the
  table for 10 business days with daily remargining; `H` the scaled haircut;
  `Hfx` the currency haircut; `T_M` the holding period and `N_R` the business
  days between remargining; `E_s` the net position in security issue `s`;
  `E_k^fx` the net position in currency `k`; `N` the issue count.
- **Units and domains.** Amounts in the reporting currency, unscaled, 0 or
  more unless signed; haircuts and weights as decimals (CRR tables print
  percentages: 0,5 % is `0.005`); periods in business days (BD), whole
  numbers of at least 1; residual maturity in years
  ([assumptions](README.md#assumptions-and-scope)).
- **Rule ID.** `CRR.<article>[.<paragraph>]`, as the
  [traceability](README.md#traceability) table requires.
- **Assumption N.** The numbered list of
  [PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points).

<a id="eligibility"></a>

## ✅ Eligibility of collateral

<a id="crr-197-1"></a>

### CRR.197.1 Eligible financial collateral

**Provision.** CRR Art. 197(1), p. 285 (PDF page 6) and p. 286 (PDF page 7):

> Institutions may use the following items as eligible collateral under all
> approaches and methods: (a) cash on deposit with, or cash assimilated
> instruments held by, the lending institution; (b) debt securities, issued
> by central governments or central banks, which have a credit assessment by
> an ECAI or export credit agency where: […] (ii) the credit assessment has
> been determined by EBA to be associated with credit quality step 1, 2, 3
> or 4 […]; (c) debt securities, issued by institutions, which have a credit
> assessment by an ECAI where: […] (ii) […] credit quality step 1, 2 or 3
> […]; (d) debt securities, issued by other entities, […] credit quality
> step 1, 2 or 3 […]; […] (f) equities or convertible bonds that are
> included in a main index; (g) gold bullion; (h) securitisation positions
> that are not resecuritisation positions and which are subject to a 100 %
> risk weight or lower in accordance with Article 261 to Article 264.

Under a master netting agreement, Art. 196, p. 285 (PDF page 6): *"the
collateral taken and securities or commodities borrowed within such
agreements or transactions shall comply with the eligibility requirements
for collateral set out in Articles 197 and 198."*

**Formula.** A leg is eligible when its haircut key is in the haircut table:

```text
CASH                                   197(1)(a)
DEBT_SOV_CQS{1, 23, 4}_<band>          197(1)(b)  CQS 1 to 4
DEBT_OTH_CQS{1, 23}_<band>             197(1)(c), (d)  INST and CORP, CQS 1 to 3
DEBT_SEC_CQS{1, 23}_<band>             197(1)(h)
EQUITY_MAIN                            197(1)(f)
GOLD                                   197(1)(g)
any other key (CQS 5 or 6, unrated sovereign or corporate debt, OTHER)
                                       not eligible
```

A non-eligible leg received is not recognised: it leaves `C` and the
positions. A non-eligible leg lent takes the haircut of
[CRR.224.4](#crr-224-4).

**Units and domains.** CQS is an entered whole number 1 to 6 or blank;
Art. 224(3) and 197(7) decide which assessment applies, which the user does.

**Implemented in.** `CORE_Engine.FindHaircut`, `CORE_Engine.LoadHaircutTable`.

**Basel.** CRE22.34 (simple approach list), CRE22.45 (additions under the
comprehensive approach), CRE22.54 (non-eligible collateral received).

**Evidence.** Illustrative: demo `CRR-NONELIG` (CQS 5 corporate bond received,
not recognised); every other demo netting set uses eligible legs.

**Differences.** [DIFF-09](#diff-09) (securitisation conditions),
[DIFF-10](#diff-10) (Art. 198 and 196 not cited).

<a id="crr-197-4"></a>

### CRR.197.4 Unrated debt of institutions

**Provision.** CRR Art. 197(4), p. 287 (PDF page 8):

> An institution may use debt securities that are issued by other
> institutions or investment firms and that do not have a credit assessment
> by an ECAI as eligible collateral where those debt securities fulfil all
> the following criteria: (a) they are listed on a recognised exchange;
> (b) they qualify as senior debt; (c) all other rated issues by the issuing
> institution of the same seniority have a credit assessment by an ECAI
> which has been determined by EBA to be associated with credit quality step
> 3 or above […]; (d) the lending institution has no information to suggest
> that the issue would justify a credit assessment below that indicated in
> point (c); (e) the market liquidity of the instrument is sufficient for
> these purposes.

**Formula.** A `DEBT` leg of issuer `INST` with a blank CQS takes the band
`CQS23` (see [CRR.224.6](#crr-224-6)); criteria (a) to (e) are not inputs
and are assumed met, with an INFO on Checks.

**Implemented in.** `CORE_Engine.FindHaircut`.

**Basel.** CRE22.34(3), second item (unrated bank securities).

**Evidence.** Illustrative: `illustrative-credit-quality-step-edges` (unrated
institution debt, treated as CQS 2 and 3).

**Differences.** [DIFF-08](#diff-08).

<a id="crr-198-1"></a>

### CRR.198.1 Additional collateral under the comprehensive method

**Provision.** CRR Art. 198(1), p. 289 (PDF page 10):

> In addition to the collateral established in Article 197, where an
> institution uses the Financial Collateral Comprehensive Method set out in
> Article 223, that institution may use the following items as eligible
> collateral: (a) equities or convertible bonds not included in a main index
> but traded on a recognised exchange; (b) units or shares in CIUs where both
> the following conditions are met: (i) the units or shares have a daily
> public price quote; (ii) the CIU is limited to investing in instruments
> that are eligible for recognition under Article 197(1) and (4) and the
> items mentioned in point (a) of this subparagraph.

**Formula.** `EQUITY_LISTED` is eligible; a `FUND` leg is always eligible,
with the `H10` entered on it ([CRR.224.5](#crr-224-5)). An equity of listing
`OTHER` has no key and is not eligible.

**Implemented in.** `CORE_Engine.FindHaircut`.

**Basel.** CRE22.45 (other listed equities, funds that hold them).

**Evidence.** Illustrative: demo `CRR-NO-MNA` (listed share received),
`CRR-NONELIG` (fund received).

**Differences.** [DIFF-10](#diff-10).

<a id="master-netting-agreements"></a>

## 🤝 Master netting agreements

<a id="crr-220-2"></a>

### CRR.220.2 Net positions per group of securities and per currency

**Provision.** CRR Art. 220(2), p. 309 (PDF page 30) and p. 310 (PDF page
31):

> For the purpose of calculating E*, institutions shall: (a) calculate the
> net position in each group of securities or in each type of commodity by
> subtracting the amount in point (ii) from the amount in point (i): (i) the
> total value of a group of securities or of commodities of the same type
> lent, sold or provided under the master netting agreement; (ii) the total
> value of a group of securities or of commodities of the same type
> borrowed, purchased or received under the master netting agreement;
> (b) calculate the net position in each currency, other than the settlement
> currency of the master netting agreement, by subtracting the amount in
> point (ii) from the amount in point (i): (i) the sum of the total value of
> securities denominated in that currency lent, sold or provided under the
> master netting agreement and the amount of cash in that currency lent or
> transferred under that agreement; (ii) the sum of the total value of
> securities denominated in that currency borrowed, purchased or received
> under the master netting agreement and the amount of cash in that currency
> borrowed or received under that agreement;

**Formula.**

```text
E_s    = sum of recognised legs LENT in issue s − sum of those RECEIVED in s
E_k^fx = sum of recognised legs LENT in currency k (cash and securities)
         − sum of those RECEIVED in k,            for k ≠ settlement currency
```

**Units and domains.** Signed amounts in the reporting currency. The
settlement currency is entered on NettingSets; blank means the reporting
currency.

**Implemented in.** `CORE_Engine.AddToPositions`, `CORE_Engine.PositionFor`,
`CORE_Engine.AddLegValue`, `CORE_Engine.FinishOneNetted`.

**Basel.** CRE22.65, items 6 and 9.

**Evidence.** Illustrative: demo `CRR-MNA` (four issues, one USD position
against the EUR settlement currency), `CRR-USD-SOV` (USD settlement
currency).

<a id="crr-220-3"></a>

### CRR.220.3 Exposure value under a master netting agreement

**Provision.** CRR Art. 220(3), p. 310 (PDF page 31) to p. 312 (PDF page
33). The formulas are images, read on the rendered pages:

> Institutions shall calculate E* in accordance with the following formula:
> E* = max(0; Σ_i E_i − Σ_j C_j + 0,4 · E_net + 0,6 · E_gross / √N +
> Σ_k |E_k^fx| · H_k^fx) […] E_net = |Σ_{l=1..N} |E_l^sec| · H_l^sec| […]
> E_gross = Σ_{l=1..N} |E_l^sec| · |H_l^sec|.

with, on p. 311 (PDF page 32): *"the sign of H_l^sec shall be determined as
follows: (a) it shall have a positive sign where the group of securities l
is lent, sold with an agreement to repurchase, or transacted in a manner
similar to either a securities lending or a repurchase agreement; (b) it
shall have a negative sign where the group of securities l is borrowed,
purchased with an agreement to resell, or transacted in a manner similar to
either a securities borrowing or a reverse repurchase agreement"*, and
*"N = the total number of distinct groups of the same securities and
distinct types of the same commodities under the agreement; for the
purposes of this calculation, those groups and types E_l^sec for which
|E_l^sec| is less than 1/10 max_l(|E_l^sec|) shall not be counted"*.

**Formula.**

```text
E* = max(0, ΣE − ΣC + 0.4 · net + 0.6 · gross / sqrt(N) + Σ_k abs(E_k^fx) · Hfx)
net   = abs(Σ_s E_s · H_s)          gross = Σ_s abs(E_s) · H_s
N     = count of s with E_s ≠ 0 and abs(E_s) ≥ 0.1 · max_s abs(E_s)
H_s   ≥ 0, the scaled haircut of issue s; Hfx the scaled 8 % (CRR.226)
```

`E_s · H_s` with a signed `E_s` and `H_s ≥ 0` equals the CRR's
`|E_l^sec| · H_l^sec` with the sign carried by `H_l^sec`, since that sign is
the sign of the net position. With `N = 0` (no issue, or every position 0)
the gross term is 0.

**Units and domains.** `ΣE`, `ΣC`, `net`, `gross` 0 or more; `N` a whole
number; the weights 0.4 and 0.6 and the threshold 0.1 are the Params values
`NetWeight`, `GrossWeight`, `IssueCountThreshold`.

**Implemented in.** `SFT_Formulas.SFT_ExposureNetted`,
`SFT_Formulas.SFT_NetExposure`, `SFT_Formulas.SFT_GrossExposure`,
`SFT_Formulas.SFT_IssueCount`, `CORE_Engine.FinishNetted`,
`CORE_Engine.FinishOneNetted`.

**Basel.** CRE22.64, CRE22.65.

**Evidence.** Illustrative: FormulaTest F-16 to F-25; demo `CRR-MNA`,
`CRR-RR-SINGLE`, `CRR-LARGE`, `CRR-ST-SCRA`, `CRR-USD-SOV`, `CRR-NONELIG`,
`CRR-ZERO-HC`.

**Differences.** [DIFF-14](#diff-14) (range of the sums; assumption 12).

<a id="crr-220-5"></a>

### CRR.220.5 Group of securities

**Provision.** CRR Art. 220(5), p. 312 (PDF page 33):

> For the purposes of paragraphs 2 and 3, ‘group of securities’ means
> securities which are issued by the same entity, have the same issue date,
> the same maturity, are subject to the same terms and conditions, and are
> subject to the same liquidation periods as indicated in Articles 224 and
> 225, as applicable.

**Formula.** A group is the entered *Issue ID* of a netting set. The legs of
one issue must agree on asset type, issuer, CQS, maturity, listing, fund
haircut and currency, or the netting set is INVALID. Issue date, terms and
conditions are not inputs; the holding period is one per netting set.

**Implemented in.** `CORE_Engine.AddToPositions`, `CORE_Engine.CheckIssues`.

**Basel.** CRE22.65, items 6 and 8 (*security issuance*, *security issues*).

**Evidence.** Illustrative: demo `CRR-MNA` (one OAT issue in two
transactions).

**Differences.** [DIFF-02](#diff-02) (assumption 10).

<a id="single-transactions"></a>

## 🧾 Single transactions

<a id="crr-223-1"></a>

### CRR.223.1 Currency mismatch on collateral

**Provision.** CRR Art. 223(1), second subparagraph, p. 316 (PDF page 37):

> Where collateral is denominated in a currency that differs from the
> currency in which the underlying exposure is denominated, institutions
> shall add an adjustment reflecting currency volatility to the volatility
> adjustment appropriate to the collateral as set out in Articles 224 to
> 227.

**Formula.** Without netting, a leg received in a currency other than that
of the legs lent of its transaction takes `Hfx` (the scaled 8 %, Table 4);
the legs lent of one transaction must share one currency.

**Implemented in.** `CORE_Engine.ApplyHaircut`, `SFT_Formulas.SFT_ExposureSingle`.

**Basel.** CRE22.43, CRE22.46 item 6, CRE22.52.

**Evidence.** Illustrative: FormulaTest F-13; demo `CRR-NO-MNA` (GBP gilt
against EUR cash).

<a id="crr-223-2"></a>

### CRR.223.2 Volatility-adjusted value of the collateral

**Provision.** CRR Art. 223(2), p. 317 (PDF page 38):

> Institutions shall calculate the volatility-adjusted value of the
> collateral (C_VA) they need to take into account as follows:
> C_VA = C · (1 − H_C − H_fx) […] Institutions shall use the formula in this
> paragraph when calculating the volatility-adjusted value of the collateral
> for all transactions except for those transactions subject to recognised
> master netting agreements to which the provisions set out in Articles 220
> and 221 apply.

**Formula.** `C · (1 − Hc − Hfx)`, `Hc` and `Hfx` scaled (CRR.226).

**Implemented in.** `CORE_Engine.ApplyHaircut`, `SFT_Formulas.SFT_ExposureSingle`.

**Basel.** CRE22.46.

**Evidence.** Illustrative: FormulaTest F-12, F-13; demo `CRR-NO-MNA`.

<a id="crr-223-3"></a>

### CRR.223.3 Volatility-adjusted value of the exposure

**Provision.** CRR Art. 223(3), p. 317 (PDF page 38):

> Institutions shall calculate the volatility-adjusted value of the exposure
> (E_VA) they need to take into account as follows: E_VA = E · (1 + H_E)
> where: E = the exposure value as would be determined under Chapter 2 or
> Chapter 3, as applicable, where the exposure was not collateralised;
> H_E = the volatility adjustment appropriate to the exposure, as calculated
> under Articles 224 and 227.

**Formula.** `E · (1 + He)`, `He` scaled; 0 for cash lent.

**Implemented in.** `CORE_Engine.ApplyHaircut`, `SFT_Formulas.SFT_ExposureSingle`.

**Basel.** CRE22.46.

**Evidence.** Illustrative: demo `CRR-NO-MNA` (cash lent, so `He = 0`).

<a id="crr-223-5"></a>

### CRR.223.5 Fully adjusted exposure value

**Provision.** CRR Art. 223(5), p. 317 (PDF page 38) and p. 318 (PDF page
39):

> Institutions shall calculate the fully adjusted value of the exposure
> (E*), taking into account both volatility and the risk-mitigating effects
> of collateral as follows: E* = max {0, E_VA − C_VAM} where: E_VA = the
> volatility adjusted value of the exposure as calculated in paragraph 3;
> C_VAM = C_VA further adjusted for any maturity mismatch in accordance with
> the provisions of Section 5;

**Formula.**

```text
E*_t = max(0, E · (1 + He) − C · (1 − Hc − Hfx))     per transaction t
E*   = Σ_t E*_t                                       netting set without an eligible MNA
```

No maturity-mismatch adjustment is made: `C_VAM` is taken equal to `C_VA`.

**Units and domains.** `E`, `C`, `He`, `Hc`, `Hfx` 0 or more; `E*` 0 or more.

**Implemented in.** `SFT_Formulas.SFT_ExposureSingle`, `CORE_Engine.FinishSingles`.

**Basel.** CRE22.46; CRE22.47 for the maturity mismatch.

**Evidence.** Illustrative: FormulaTest F-12 to F-15; demo `CRR-NO-MNA`.

**Differences.** [DIFF-07](#diff-07) (scope limit, assumption 11).

<a id="crr-223-7"></a>

### CRR.223.7 Several collateral items

**Provision.** CRR Art. 223(7), p. 318 (PDF page 39):

> Where the collateral consists of a number of eligible items, institutions
> shall calculate the volatility adjustment (H) as follows: H = Σ_i a_i H_i
> where: a_i = the proportion of the value of an eligible item i in the
> total value of collateral; H_i = the volatility adjustment applicable to
> eligible item i.

**Formula.**

```text
Hc  = Σ_j V_j H_j / C       Hfx = Σ_j V_j Hfx_j / C       He = Σ_i V_i H_i / E
so  C · (1 − Hc − Hfx) = Σ_j V_j (1 − H_j − Hfx_j)  and  E · (1 + He) = Σ_i V_i (1 + H_i)
```

**Implemented in.** `CORE_Engine.FinishSingles`, `CORE_Engine.ApplyHaircut`.

**Basel.** CRE22.55.

**Evidence.** Illustrative: demo `CRR-NO-MNA` (two shares received under one
margin loan).

**Differences.** [DIFF-06](#diff-06) (weighting on the exposure side; assumption 8).

<a id="volatility-adjustments"></a>

## 📊 Supervisory volatility adjustments

<a id="crr-224-1"></a>

### CRR.224.1 Tables 1, 3 and 4

**Provision.** CRR Art. 223(6), p. 318 (PDF page 39): *"Institutions shall
calculate volatility adjustments by using the Supervisory Volatility
Adjustments Approach referred to in Articles 224 to 227."* Art. 224(1),
p. 318 (PDF page 39):

> The volatility adjustments to be applied by institutions under the
> Supervisory Volatility Adjustments Approach, assuming daily revaluation,
> shall be those set out in Tables 1 to 4 of this paragraph.

Table 1 (debt securities), p. 318 to p. 319 (PDF pages 39 and 40); Table 3
(*Other collateral or exposure types*) and Table 4 (*Volatility adjustment
for currency mismatch (Hfx)*), p. 320 (PDF page 41). The 10-day column,
in %:

| CQS | Residual maturity m (years) | Art. 197(1)(b) | Art. 197(1)(c) and (d) | Securitisation, Art. 197(1)(h) |
| --- | --- | ---: | ---: | ---: |
| 1 | m ≤ 1 | 0,5 | 1 | 2 |
| 1 | 1 < m ≤ 3 | 2 | 3 | 8 |
| 1 | 3 < m ≤ 5 | 2 | 4 | 8 |
| 1 | 5 < m ≤ 10 | 4 | 6 | 16 |
| 1 | m > 10 | 4 | 12 | 16 |
| 2 to 3 | m ≤ 1 | 1 | 2 | 4 |
| 2 to 3 | 1 < m ≤ 3 | 3 | 4 | 12 |
| 2 to 3 | 3 < m ≤ 5 | 3 | 6 | 12 |
| 2 to 3 | 5 < m ≤ 10 | 6 | 12 | 24 |
| 2 to 3 | m > 10 | 6 | 20 | 24 |
| 4 | all | 15 | N/A | N/A |

| Table 3 or 4 item | 20-day | 10-day | 5-day |
| --- | ---: | ---: | ---: |
| Main index equities, main index convertible bonds | 28,284 | 20 | 14,142 |
| Other equities or convertible bonds listed on a recognised exchange | 42,426 | 30 | 21,213 |
| Cash | 0 | 0 | 0 |
| Gold bullion | 28,284 | 20 | 14,142 |
| Currency mismatch (Hfx), Table 4 | 11,314 | 8 | 5,657 |

The 20- and 5-day columns of Table 1 are compared row by row in
[PARAMETER_CHECK.md](PARAMETER_CHECK.md#derived-columns). Table 2
(short-term credit assessments) is out of scope.

**Formula.** `H10` = the 10-day value of the row whose key the leg builds:
issuer `SOV` → column 197(1)(b); `INST` and `CORP` → column 197(1)(c) and
(d) (`OTH`); `SEC` → securitisation; CQS 2 and 3 share band `CQS23`; the
residual-maturity bands `LE1`, `1TO3`, `3TO5`, `5TO10`, `GT10` include their
upper bound, as the table does. `Hfx10 = 0.08`.

**Units and domains.** `H10` decimal from 0 to 1; residual maturity in years,
from the reporting date with `DaysPerYear` (365).

**Implemented in.** `CORE_Engine.LoadHaircutTable`, `CORE_Engine.FindHaircut`,
`CORE_Engine.MaturityBand`, `CORE_Engine.LoadParams` (`FXHaircut`).

**Basel.** CRE22.49, CRE22.51, CRE22.52.

**Evidence.** Illustrative: every demo netting set; the haircut table and
Table 4 in [PARAMETER_CHECK.md](PARAMETER_CHECK.md).

**Differences.** [DIFF-03](#diff-03) (the CRR's other columns).

<a id="crr-224-2"></a>

### CRR.224.2 Liquidation periods

**Provision.** CRR Art. 224(2), p. 320 (PDF page 41):

> The calculation of volatility adjustments in accordance with paragraph 1
> shall be subject to the following conditions: (a) for secured lending
> transactions the liquidation period shall be 20 business days; (b) for
> repurchase transactions, except insofar as such transactions involve the
> transfer of commodities or guaranteed rights relating to title to
> commodities, and securities lending or borrowing transactions the
> liquidation period shall be 5 business days; (c) for other capital market
> driven transactions, the liquidation period shall be 10 business days.
>
> Where an institution has a transaction or netting set which meets the
> criteria set out in Article 285(2), (3) and (4), the minimum holding
> period shall be brought in line with the margin period of risk that would
> apply under those paragraphs.

Art. 192(3), p. 281 (PDF page 2): *"‘capital market-driven transaction’
means any transaction giving rise to an exposure secured by collateral which
includes a provision conferring upon the institution the right to receive
margin at least daily"*.

**Formula.**

```text
minimum = 5 BD   REPO, REVREPO, SECLEND, SECBORROW          224(2)(b)
          10 BD  MARGINLEND                                  224(2)(c) with 192(3)
          10 BD  netting set with an eligible MNA holding both    CRE22.58 only
T_M = max(minimum, 20 BD if large or illiquid, override), then × 2 after disputes
```

The 20 BD for a large or illiquid netting set and the doubling after
margin-call disputes come from the last subparagraph, through Article 285:
[CRR.285.3](#crr-285-3) and [CRR.285.4](#crr-285-4). The 10 BD for a
netting set with an eligible MNA holding both types comes from CRE22.58
only ([assumptions 1 and 10 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)).

**Units and domains.** BD, whole numbers of at least 1; the flags are
entered Y or N; the override can only lengthen `T_M`.

**Implemented in.** `SFT_Formulas.SFT_HoldingPeriod`,
`CORE_Engine.MinimumHolding`, `CORE_Engine.HoldingFor`,
`CORE_Engine.CheckHoldingOverride`, `CORE_Engine.ComputeNettingSets`.

**Basel.** CRE22.56, CRE22.57, CRE22.58.

**Evidence.** Illustrative: FormulaTest F-01 to F-07; demo `CRR-LARGE`
(40 BD), `CRR-NO-MNA` (10 BD for the margin loan, 5 BD for the reverse repo).

**Differences.** [DIFF-01](#diff-01) (resolved), [DIFF-02](#diff-02),
[DIFF-11](#diff-11).

<a id="crr-224-4"></a>

### CRR.224.4 Non-eligible securities lent

**Provision.** CRR Art. 224(4), p. 321 (PDF page 42):

> For non-eligible securities or for commodities lent or sold under
> repurchase transactions or securities or commodities lending or borrowing
> transactions, the volatility adjustment is the same as for non-main index
> equities listed on a recognised exchange.

**Formula.** A non-eligible leg lent takes `H10 = NonEligibleHaircut = 0.30`
(Table 3, other listed equities, 10-day column), then scaled.

**Implemented in.** `CORE_Engine.FindHaircut`.

**Basel.** CRE22.54.

**Evidence.** Illustrative: demo `CRR-NONELIG` (unrated corporate bond lent
under a repo).

**Differences.** [DIFF-05](#diff-05) (assumption 7).

<a id="crr-224-5"></a>

### CRR.224.5 Units in CIUs

**Provision.** CRR Art. 224(5), p. 321 (PDF page 42):

> For eligible units in CIUs the volatility adjustment is the weighted
> average volatility adjustments that would apply, having regard to the
> liquidation period of the transaction as specified in paragraph 2, to the
> assets in which the fund has invested. Where the assets in which the fund
> has invested are not known to the institution, the volatility adjustment
> is the highest volatility adjustment that would apply to any of the
> assets in which the fund has the right to invest.

**Formula.** `H10` = the fund haircut entered on the leg (the weighted
average, or the highest), then scaled like any other haircut.

**Implemented in.** `CORE_Engine.FindHaircut`, `CORE_Engine.ReadLegAsset`.

**Basel.** CRE22.49 (UCITS/mutual funds row).

**Evidence.** Illustrative: demo `CRR-NONELIG` (money-market fund, 2 %).

**Differences.** [DIFF-10](#diff-10) (fund eligibility not checked).

<a id="crr-224-6"></a>

### CRR.224.6 Unrated debt of institutions

**Provision.** CRR Art. 224(6), p. 321 (PDF page 42):

> For unrated debt securities issued by institutions or investment firms and
> satisfying the eligibility criteria in Article 197(4), the volatility
> adjustments is the same as for securities issued by institutions or
> corporates with an external credit assessment associated with credit
> quality step 2 or 3.

**Formula.** Key `DEBT_OTH_CQS23_<band>`.

**Implemented in.** `CORE_Engine.FindHaircut`.

**Basel.** CRE22.49 (*unrated bank securities CRE22.34(3)(b)*).

**Evidence.** Illustrative: `illustrative-credit-quality-step-edges` (unrated
institution debt, treated as CQS 2 and 3).

**Differences.** [DIFF-08](#diff-08).

<a id="scaling-and-zero"></a>

## ⏱️ Scaling and the 0% adjustment

<a id="crr-226"></a>

### CRR.226 Scaling to the holding period

**Provision.** CRR Art. 226, p. 321 (PDF page 42). The formula is an image,
read on the rendered page:

> The volatility adjustments set out in Article 224 are the volatility
> adjustments an institution shall apply where there is daily revaluation.
> Where the frequency of revaluation is less than daily, institutions shall
> apply larger volatility adjustments. Institutions shall calculate them by
> scaling up the daily revaluation volatility adjustments, using the
> following square-root-of-time formula: H = H_M · √((N_R + (T_M − 1)) / T_M)
> where: H = the volatility adjustment to be applied; H_M = the voatility
> adjustment where there is daily revaluation; N_R = the actual number of
> business days between revaluations; T_M = the liquidation period for the
> type of transaction in question.

(*voatility* is the text's spelling.)

**Formula.**

```text
H   = H10 · sqrt((N_R + T_M − 1) / HaircutBaseBD),   HaircutBaseBD = 10
Hfx = 0.08 · sqrt((N_R + T_M − 1) / 10)
```

The CRR takes `H_M` from the column of Tables 1, 3 and 4 for `T_M` (5, 10 or
20 days) and divides by `T_M`; the code takes the 10-day column and divides
by 10. The two agree to the rounding of the tables: each 5- and 20-day
value is the 10-day value times √(T/10), rounded to three decimals of a
percentage.

**Units and domains.** `N_R` BD, whole number of at least 1, 1 when blank
(daily); `T_M` BD of at least 1.

**Implemented in.** `SFT_Formulas.SFT_ScaledHaircut`,
`CORE_Engine.ApplyHaircut`, `CORE_Engine.FinishOneNetted` (`Hfx`).

**Basel.** CRE22.59 (the 10-day form used by the code).

**Evidence.** Illustrative: FormulaTest F-08 to F-11; demo `CRR-LARGE`
(`N_R = 3`, `T_M = 40`).

**Differences.** [DIFF-03](#diff-03) (assumption 9).

<a id="crr-227"></a>

### CRR.227 Conditions for a 0% volatility adjustment

**Provision.** CRR Art. 227(1) and (2), p. 322 (PDF page 43), and (3),
p. 322 to p. 323 (PDF pages 43 and 44):

> Institutions that use the Supervisory Volatility Adjustments Approach
> referred to in Article 224, may, for repurchase transactions and
> securities lending or borrowing transactions, apply a 0 % volatility
> adjustment instead of the volatility adjustments calculated under
> Articles 224 and 226, provided that the conditions set out in paragraph 2,
> points (a) to (h), of this Article are satisfied.
>
> Institutions may apply a 0 % volatility adjustment where all the following
> conditions are met: (a) both the exposure and the collateral are cash or
> debt securities issued by central governments or central banks within the
> meaning of Article 197(1)(b) and eligible for a 0 % risk weight under
> Chapter 2; (b) both the exposure and the collateral are denominated in the
> same currency; (c) either the maturity of the transaction is no more than
> one day or both the exposure and the collateral are subject to daily
> marking-to-market or daily re-margining; (d) the time between the last
> marking-to-market before a failure to re-margin by the counterparty and
> the liquidation of the collateral is no more than four business days;
> (e) the transaction is settled in a settlement system proven for that type
> of transaction; (f) the documentation covering the agreement or
> transaction is standard market documentation for repurchase transactions
> or securities lending or borrowing transactions in the securities
> concerned; (g) the transaction is governed by documentation specifying
> that where the counterparty fails to satisfy an obligation to deliver cash
> or securities or to deliver margin or otherwise defaults, then the
> transaction is immediately terminable; (h) the counterparty is considered
> a core market participant by the competent authorities.

Paragraph 3 lists the core market participants: the Art. 197(1)(b) entities
with a 0 % risk weight, institutions, investment firms, certain other
financial undertakings, regulated CIUs, regulated pension funds and
recognised clearing organisations.

**Formula.** Declared per netting set (*0% haircut conditions met = Y*):
`H = Hfx = 0` for every leg. Checked: no `MARGINLEND` (227(1)); every
recognised leg cash or eligible `SOV` debt (227(2)(a), without the 0 % risk
weight); one currency over the netting set (227(2)(b)); `N_R = 1`
(227(2)(c), daily remargining only). Taken as declared: the 0 % risk weight
in (a), and (d) to (h).

**Implemented in.** `CORE_Engine.CheckZeroHaircut`, `CORE_Engine.ApplyHaircut`,
`CORE_Engine.FinishOneNetted`.

**Basel.** CRE22.60, with CRE22.36 and CRE22.37.

**Evidence.** Illustrative: demo `CRR-ZERO-HC`.

**Differences.** [DIFF-04](#diff-04) (assumption 6).

<a id="margin-period-of-risk"></a>

## ⏳ Margin period of risk

Article 285 sets the margin period of risk used to model the exposure
value of a netting set with a margin agreement. The comprehensive method
uses it only through the last subparagraph of Art. 224(2), p. 320 (PDF page 41):
*"Where an institution has a transaction or netting set which meets the
criteria set out in Article 285(2), (3) and (4), the minimum holding period
shall be brought in line with the margin period of risk that would apply
under those paragraphs."* The minimum holding period `T_M` of
[CRR.224.2](#crr-224-2) is therefore raised to the floors of
Art. 285(3) and doubled under Art. 285(4); Art. 285 has no other effect on
`E*`. Art. 285(2), p. 421 (Art. 285 extract, PDF page 2), reads:

> For transactions subject to daily re-margining and mark-to-market
> valuation, the margin period of risk used for the purpose of modelling the
> exposure value with margin agreements shall not be less than: (a) 5
> business days for netting sets consisting only of repurchase
> transactions, securities or commodities lending or borrowing transactions
> and margin lending transactions; (b) 10 business days for all other
> netting sets.

Its 5 and 10 BD are not applied as such: the engine keeps the minimums of
Art. 224(2)(b) and (c), which give margin lending 10 BD where
Art. 285(2)(a) counts it among the 5-day netting sets, and 10 BD for a
netting set with an eligible MNA holding both types (CRE22.58); both are
the longer period. Art. 285(5), p. 422 (Art. 285 extract, PDF page 3),
*"Margin Period of Risk = F + N – 1"*, is not among the paragraphs
Art. 224(2) names; the comprehensive method has its own
`N_R + T_M − 1` in [CRR.226](#crr-226). The paragraphs used carry only the
corrigendum marker C2: CRR3 (marker M17) changed paragraphs 7 and 7a only.

<a id="crr-285-3"></a>

### CRR.285.3 Twenty business days for a large or illiquid netting set

**Provision.** CRR Art. 285(3), p. 421 (Art. 285 extract, PDF page 2) and
p. 422 (Art. 285 extract, PDF page 3):

> Points (a) and (b) of paragraph 2 shall be subject to the following
> exceptions: (a) for all netting sets where the number of trades exceeds
> 5 000 at any point during a quarter, the margin period of risk for the
> following quarter shall not be less than 20 business days. This exception
> shall not apply to institutions' trade exposures; (b) for netting sets
> containing one or more trades involving either illiquid collateral, or an
> OTC derivative that cannot be easily replaced, the margin period of risk
> shall not be less than 20 business days.
>
> An institution shall determine whether collateral is illiquid or whether
> OTC derivatives cannot be easily replaced in the context of stressed
> market conditions, characterised by the absence of continuously active
> markets where a counterparty would, within two days or fewer, obtain
> multiple price quotations that would not move the market or represent a
> price reflecting a market discount (in the case of collateral) or premium
> (in the case of an OTC derivative).

**Formula.**

```text
T_M = max(minimum, LargeBD, override)   when LargeOrIlliquid = Y      LargeBD = 20 BD
T_M = max(minimum, override)            otherwise
LargeOrIlliquid = Y  when the number of trades of the netting set exceeded 5,000 at any
                     point during the quarter before the one of the reporting date
                     (285(3)(a): the floor applies to the following quarter), or the
                     netting set contains one or more trades involving illiquid
                     collateral (285(3)(b))
```

`minimum` and `override` are those of [CRR.224.2](#crr-224-2).

**How the engine takes the conditions.** One Y/N input per netting set,
*>5,000 trades or illiquid collateral (Y/N)* on NettingSets (blank = N),
read by `CORE_Engine.ReadNettingSet` into `LargeOrIlliquid`;
`CORE_Engine.HoldingFor` passes it, with the Params value `HoldingLargeBD`,
to `SFT_Formulas.SFT_HoldingPeriod`. Neither criterion is computed: the
engine counts no trades and keeps no quarters, and it does not judge
liquidity. The user enters Y when, for the quarter of the reporting date,
the netting set exceeded 5,000 trades during the preceding quarter, or
holds illiquid collateral by the test of the second subparagraph. The
exclusion of trade exposures (exposures to a CCP) and the OTC derivatives
of point (b) have no case in the supported scope: CCP exposures are refused
and derivatives are out of scope ([SUPPORT_MATRIX.md](SUPPORT_MATRIX.md#matrix)).

**Units and domains.** `LargeBD` in BD, a whole number from 1 to 250 on
Params; the flag Y or N.

**Implemented in.** `SFT_Formulas.SFT_HoldingPeriod`, `CORE_Engine.HoldingFor`,
`CORE_Engine.ReadNettingSet`, `CORE_Engine.CheckHoldingOverride`,
`CORE_Engine.LoadParams` (`HoldingLargeBD`).

**Basel.** CRE22.58, items 1 and 2.

**Evidence.** Illustrative: FormulaTest F-02, F-03; demo `CRR-LARGE`
(large or illiquid, with disputes: 40 BD).

**Differences.** [DIFF-01](#diff-01) (resolved by the registration).

<a id="crr-285-4"></a>

### CRR.285.4 Doubling after margin-call disputes

**Provision.** CRR Art. 285(4), p. 422 (Art. 285 extract, PDF page 3):

> If an institution has been involved in more than two margin call disputes
> on a particular netting set over the immediately preceding two quarters
> that have lasted longer than the applicable margin period of risk under
> paragraphs 2 and 3, the institution shall use a margin period of risk
> that is at least double the period specified in paragraphs 2 and 3 for
> that netting set for the subsequent two quarters.

**Formula.**

```text
T_M = 2 · max(minimum, LargeBD if LargeOrIlliquid, override)   when Disputes = Y
Disputes = Y  in the two quarters that follow two quarters with more than two margin-call
              disputes on the netting set, each lasting longer than its applicable period
```

The CRR asks for *"at least double the period specified in paragraphs 2
and 3"*; the code doubles the period it would otherwise use, a longer
override included, which is never less than that.

**How the engine takes the conditions.** One Y/N input per netting set,
*Margin disputes (Y/N)* on NettingSets (blank = N), read by
`CORE_Engine.ReadNettingSet` into `Disputes` and applied by
`SFT_Formulas.SFT_HoldingPeriod` through `CORE_Engine.HoldingFor`. The
engine does not count disputes, measure how long they lasted against the
applicable period, or track the two quarters that follow: the user enters
Y when the reporting date falls in them.

**Units and domains.** The flag Y or N; `T_M` in BD. A doubling beyond the
range of a `Double` returns `#NUM!`.

**Implemented in.** `SFT_Formulas.SFT_HoldingPeriod`, `CORE_Engine.HoldingFor`,
`CORE_Engine.ReadNettingSet`.

**Basel.** CRE22.58, item 3, which measures the disputes against *"the
bank's estimate of the margin period of risk"* and doubles *"the level that
would apply excluding the application of this sub-paragraph"*.

**Evidence.** Illustrative: FormulaTest F-03, F-07; demo `CRR-LARGE`.

**Differences.** [DIFF-01](#diff-01) (resolved by the registration).

<a id="outside-the-traced-scope"></a>

## 🚫 Outside the traced scope

- **Risk weight, RWA and own funds requirement.** Illustrative outputs (D7,
  [SUPPORT_MATRIX.md](SUPPORT_MATRIX.md#outputs)), not traced. CRR Articles
  114, 121 and 122 (risk weights) and Article 92 (own funds requirement) are
  not in a registered extract, and CRE20 and RBC20 are not registered;
  `CORE_Engine.FindRiskWeight`, `CORE_Engine.LoadRiskWeightTable` and
  `SFT_Formulas.SFT_CapitalRequirement` have no row in the traceability
  table. Article 120 (rated institutions) is registered since 2026-12-17
  (#371): the weights of its Tables 1 and 2 and the short-term condition
  are checked in [PARAMETER_CHECK.md](PARAMETER_CHECK.md#short-term-condition),
  and stay illustrative.
- **Maturity mismatch** (Section 5 of Chapter 4), **Table 2** (short-term
  assessments), **commodities**, **secured lending** (Art. 224(2)(a)), the
  internal models approach (Art. 221), the simple method (Art. 222) and the
  CRE56 floors: out of scope ([support matrix](SUPPORT_MATRIX.md#matrix)).
- **Eligibility of the master netting agreement** (Art. 206) and of
  financial collateral (Art. 207): entered by the user; read, not
  transcribed.

<a id="differences-found"></a>

## 🔍 Differences found

Each difference between the registered CRR text and the code, the template,
[PROTOTYPE.md](PROTOTYPE.md), [SUPPORT_MATRIX.md](SUPPORT_MATRIX.md) or a
code `REFERENCE` is listed with what I decided on 2026-12-01. No calculation
was changed. The corrections of the VBA `REFERENCE` comments and of the
template, made on 2026-12-01, are listed in
[Citation corrections](#citation-corrections).

<a id="diff-01"></a>

**DIFF-01. Article 285 is cited but not registered, with other paragraphs
than Article 224(2) names.** Art. 224(2), p. 320 (PDF page 41), refers to
*"Article 285(2), (3) and (4)"*; the extract ends at Article 228, so the
5,000-transaction and illiquid-collateral criteria, the 20 BD and the
doubling after disputes are not verifiable in the CRR (CRE22.58 only). The
code and documents cite other paragraphs as if verified:
`CORE_Config.REF_HOLD_LARGE` and the Params reference of `HoldingLargeBD`
in `tools/build_template.py` (*"CRR Art. 224(2), 285(3)"*);
`SFT_Formulas.SFT_HoldingPeriod` and `CORE_Engine.HoldingFor` REFERENCE,
the template README row *Holding period*, PROTOTYPE.md (*Haircuts*) and
SUPPORT_MATRIX.md (*More than 5,000 transactions*) (*"285(3)-(4)"*); the
Basel_vs_CRR row *20-day holding period and disputes* says *"Through
Art. 285(3)-(4)"* and *Same in both? Yes*.

**Resolved 2026-12-01** by the registration of Article 285
([sources/](sources/README.md), second CRR extract): Art. 285(3) and (4),
p. 421 and p. 422 (Art. 285 extract, PDF pages 2 and 3), hold the two
criteria, the 20 BD and the doubling, transcribed in
[CRR.285.3](#crr-285-3) and [CRR.285.4](#crr-285-4). The code's citations
*285(3)* and *285(3)-(4)* are now traceable and name the paragraphs that
carry these rules; 285(2), the third paragraph Art. 224(2) names, sets
floors of 5 and 10 BD that Art. 224(2)(b) and (c) already meet. The
Basel_vs_CRR comparison of that row was corrected the same day
([DIFF-13](#diff-13)).

<a id="diff-02"></a>

**DIFF-02. Mixed netting sets and the group of securities.** Art. 224(2)
has no rule for a netting set holding both repo-style and other capital
market-driven transactions; the 10 BD for the whole set comes from CRE22.58
(PROTOTYPE.md assumption 1 says so). Art. 220(5), p. 312 (PDF page 33),
defines a group of securities as also *"subject to the same liquidation
periods"*: under the CRR, one issue held under repo-style (5 BD) and margin
lending (10 BD) transactions forms two groups, each with its own volatility
adjustment, and each counts in `N`. The engine uses one holding period per
netting set and one position per Issue ID. The issue date and terms and
conditions of Art. 220(5) are not inputs: the Issue ID is taken as entered.

**Decided 2026-12-01:** kept as [assumption 10 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points).

<a id="diff-03"></a>

**DIFF-03. Scaling from the 10-day column.** Art. 226, p. 321 (PDF page
42), scales the volatility adjustment of the `T_M` column by
√((N_R + T_M − 1)/T_M); the code scales the 10-day value by
√((N_R + T_M − 1)/10) (CRE22.59). For `T_M` = 5 or 20 the results differ by
the rounding of the printed columns, at most 0.000447 percentage points
(4.47 × 10⁻⁶ as a decimal): for example CQS 1 sovereign debt of one year or
less at 5 days, 0,354 % in the CRR against 0.353553 % in the code
([PARAMETER_CHECK.md](PARAMETER_CHECK.md#derived-columns)). For `T_M` other
than 5, 10 or 20 (40 after doubling, an override such as 15) the CRR has no
column, so the code extends the formula. The Basel_vs_CRR rows *Scaling*
(*"Yes (same figure)"*) and *Haircut table* do not mention the rounding; a
`published` value taken from the CRR tables would need a tolerance of that
size in #174.

**Decided 2026-12-01:** kept as [assumption 9 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points).
The Basel_vs_CRR rows *Haircut table* and *Scaling* of the template were
corrected the same day ([DIFF-13](#diff-13)).

<a id="diff-04"></a>

**DIFF-04. 0% adjustment: stricter than Art. 227 on two conditions.**
Art. 227(2)(c), p. 322 (PDF page 43), is met by *"either the maturity of the
transaction is no more than one day or"* daily marking-to-market or
re-margining; `CORE_Engine.CheckZeroHaircut` requires `N_R = 1` and refuses
an overnight transaction remargined less often. Art. 227(2)(b) asks for one
currency per transaction; the engine requires one currency over the whole
netting set. Both make a declared netting set INVALID where the CRR would
allow 0 %. SUPPORT_MATRIX.md (*0% haircut*) and PROTOTYPE.md describe the
check as the CRR's. The Basel_vs_CRR row *0% haircut* says *Same in both?
Yes*, but CRE22.36(8) (the right to seize and liquidate the collateral) has
no counterpart in Art. 227(2), and CRE22.37 lists core market participants
*"at the discretion of the national supervisor"* where Art. 227(3) says
*"shall include"*.

**Decided 2026-12-01:** kept as [assumption 6 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points). The Basel_vs_CRR row *0% haircut* of the template was corrected the same day ([DIFF-13](#diff-13)).

<a id="diff-05"></a>

**DIFF-05. Non-eligible securities lent outside repo-style transactions.**
Art. 224(4) covers non-eligible securities *"lent or sold under repurchase
transactions or securities or commodities lending or borrowing
transactions"*; `CORE_Engine.FindHaircut` gives `NonEligibleHaircut` to a
non-eligible leg lent in any transaction type, `MARGINLEND` included.
CRE22.54 says *"For SFTs"*. The registered CRR text gives no haircut for
that case.

**Decided 2026-12-01:** kept as [assumption 7 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points).

<a id="diff-06"></a>

**DIFF-06. Value weighting of the legs lent.** Art. 223(7), p. 318 (PDF page
39), weights the haircuts of *"a number of eligible items"* of collateral;
`CORE_Engine.FinishSingles` applies the same weighting to several legs lent
(`He`) and to `Hfx`. The CRR states it for the collateral only (CRE22.55
too). The reading is not recorded as an assumption in PROTOTYPE.md; the
basket is referred to CRE22.55 in the METHOD of `FinishSingles` and the
inputs of `SFT_ExposureSingle`, whose REFERENCE sections cite Art. 223 and
223(2), (3), (5), never paragraph (7).

**Decided 2026-12-01:** kept as [assumption 8 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points).

<a id="diff-07"></a>

**DIFF-07. Maturity mismatch.** Art. 223(5) subtracts `C_VAM`, *"C_VA further
adjusted for any maturity mismatch in accordance with the provisions of
Section 5"*; the engine subtracts `C_VA`. Section 5 is not registered and
maturity mismatch is out of scope (SUPPORT_MATRIX.md, *Outputs*), but the
support matrix does not say that the supported `E*` equals the CRR's only
where the collateral's residual maturity is not shorter than the
exposure's.

**Decided 2026-12-01:** recorded as a scope limit,
[assumption 11 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points)
and the E\* row of [SUPPORT_MATRIX.md](SUPPORT_MATRIX.md#outputs).

<a id="diff-08"></a>

**DIFF-08. Unrated debt of institutions: Art. 197(4) assumed, not entered.**
The criteria (a) to (e) of Art. 197(4), p. 287 (PDF page 8), are not inputs;
`CORE_Engine.FindHaircut` assumes them met and logs an INFO.
SUPPORT_MATRIX.md marks the row *Supported*, not *Entered*. Art. 224(6) also
covers investment firms, which the issuer type `INST` must then include.

**Decided 2026-12-01:** support kept;
[SUPPORT_MATRIX.md](SUPPORT_MATRIX.md#matrix) marks the row *Supported,
conditions entered*: entering unrated `INST` debt declares the criteria of
Art. 197(4) met, and `INST` covers investment firms.

<a id="diff-09"></a>

**DIFF-09. Securitisation eligibility.** Art. 197(1)(h), p. 286 (PDF page
7), admits only positions *"that are not resecuritisation positions and
which are subject to a 100 % risk weight or lower in accordance with
Article 261 to Article 264"*; the engine admits any `SEC` debt of CQS 1 to 3,
and Articles 261 to 264 are not registered. SUPPORT_MATRIX.md marks it
*Supported*; the conditions are in fact taken on trust.

**Decided 2026-12-01:** support kept;
[SUPPORT_MATRIX.md](SUPPORT_MATRIX.md#matrix) gives securitisation
positions their own row, *Supported, conditions entered*: entering `SEC`
declares both conditions met. Articles 261 to 264 stay unregistered.

<a id="diff-10"></a>

**DIFF-10. Article 198 and Article 196 are not cited.** Listed equities not
in a main index and units in CIUs are eligible under the comprehensive
method by Art. 198(1), p. 289 (PDF page 10), not by Art. 197. The
REFERENCE of `CORE_Engine.FindHaircut` (*"CRR Art. 197, 224(1), (4)-(6)"*),
SUPPORT_MATRIX.md (*Non-eligible collateral received*: *"CRR Art. 197,
223"*) and the README's *CRR provisions* table (*"192 to 197, 205 to
207"*) omit Article 198; none cites Art. 196 for collateral under a master
netting agreement. The CIU conditions of Art. 198(1)(b) (a daily public
price quote, the investment limits) are not inputs: a `FUND` leg is always
eligible, while SUPPORT_MATRIX.md marks only its haircut *Entered*.

**Documents corrected 2026-12-01:** the README's *CRR provisions* table reads
*192 to 198*, and SUPPORT_MATRIX.md and PROTOTYPE.md cite Art. 196, 197 and
198(1); SUPPORT_MATRIX.md records the conditions of Art. 198(1)(b) as
entered. **VBA and template corrected 2026-12-01:**
[corrections for DIFF-10](#corrections-diff-10).

<a id="diff-11"></a>

**DIFF-11. Margin lending is not named in the CRR extract.** The 10 BD of
`MARGINLEND` rests on Art. 224(2)(c) (*"other capital market driven
transactions"*) through the definition of Art. 192(3), which requires
*"the right to receive margin at least daily"*; only CRE22.56 names margin
lending. SUPPORT_MATRIX.md and `CORE_Config` (*"[CRE22.56-22.57; CRR
Art. 224(2)]"*) cite Art. 224(2) alone. A margin loan without that right
would be a secured lending transaction (Art. 192(2), 20 BD under
Art. 224(2)(a)), which the inputs cannot show.

**Documents corrected 2026-12-01:** SUPPORT_MATRIX.md and PROTOTYPE.md cite
Art. 224(2)(c) with 192(3), and the README's *CRR provisions* table names
Art. 192(3). **VBA and template corrected 2026-12-01:**
[corrections for DIFF-11](#corrections-diff-11).

<a id="diff-12"></a>

**DIFF-12. Other citations outside the registered sources.** Cited but not
in the CRR extract: Art. 271(1) and 273 (PROTOTYPE.md *Scope*; Basel_vs_CRR
row *Exposure method*, 271(1)); Art. 92(1)(c) and (4)
(`SFT_Formulas.SFT_CapitalRequirement`, `CORE_Config.REF_CAPRATIO`, the
Params `CapitalRatio` reference, PROTOTYPE.md); Art. 114(2), 114(4), 120(1),
120(2), 121(3), 121(3)(a), 122(1), 122(2) (risk-weight table references,
`CORE_Config.SHORT_TERM_MONTHS`, PROTOTYPE.md); Art. 306(1)(a)
(`CORE_Engine.LoadRiskWeightTable` and `CORE_Engine.FindRiskWeight`
REFERENCE, although the QCCP class is now refused). Not registered: CRE20
and RBC20 (the same places). All but Art. 271 and 273 belong to the
illustrative outputs.

**Documents corrected 2026-12-01:** PROTOTYPE.md marks each of these
citations *not registered*; the other documents already did.
**VBA and template corrected 2026-12-01:**
[corrections for DIFF-12](#corrections-diff-12).
**Article 120 registered 2026-12-17 (#371):** Art. 120(1) and 120(2) are
no longer outside the registered sources; the weights they cite are equal
to Tables 1 and 2 ([PARAMETER_CHECK.md](PARAMETER_CHECK.md#risk-weight-table))
and stay illustrative. The marks that called them unregistered were
corrected the same day: [Article 120](#corrections-diff-12-art120).

<a id="diff-13"></a>

**DIFF-13. CRR and Basel compared too strongly on the template.** Besides
DIFF-01, DIFF-03 and DIFF-04, the Basel_vs_CRR row *Netting formula* says
*"Same formula since CRR3"*; the formula agrees, but the CRR counts groups
of securities with the same liquidation period (DIFF-02) and writes its sums
to `N` (DIFF-14).

**Template corrected 2026-12-01:** [corrections for DIFF-13](#corrections-diff-13).

<a id="diff-14"></a>

**DIFF-14. Range of the sums in E_net and E_gross.** Art. 220(3), p. 311 and
p. 312 (PDF pages 32 and 33), writes both sums from `l = 1` to `N`, and `N`
leaves out the groups below one tenth of the largest, while `l` *"denotes
all distinct groups"*. The code sums over every issue, as CRE22.65 does
(*Σ_s*). The reading should be recorded; it changes `net` and `gross` when a
small issue is left out of `N`.

**Decided 2026-12-01:** kept as [assumption 12 of PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points).

<a id="citation-corrections"></a>

## 🧹 Citation corrections

The documents of `docs/methodology/` were corrected on 2026-12-01, and the
same corrections were **made on 2026-12-01** in the VBA `REFERENCE` comments
and in the template, together with the Basel_vs_CRR comparisons of
[DIFF-13](#diff-13); they change no calculation. **Every correction listed
below is made; none is left**, the clause of Basel_vs_CRR!F11 included
(*"except the period against which disputes are measured"*, which I decided
to state on 2026-12-01: Art. 285(4) measures the length of a dispute against
the margin period of risk of the regulation, CRE22.58 against the bank's own
estimate).

- **VBA.** Only comments changed, in `src/core/CORE_Engine.bas`,
  `src/core/CORE_Config.bas` and `src/modules/SFT_Formulas.bas`. No
  statement, name, signature, constant, literal or `UPDATED` date was
  touched; a token-by-token comparison with the previous version of each
  file finds 0 differences.
- **Template.** The cells are those of `src/workbook/SFT_Template.xlsx`,
  which `tools/build_template.py` builds: the correction was made there and
  the template rebuilt with `python tools/build_template.py`, except the
  risk-weight references, which come from
  `tests/derivations/prototype/regulatory-tables.json`. No formula or value
  changed. On Basel_vs_CRR, column F was widened and the rows that need it
  made higher, and the note in C3 now wraps across C3:H3, so that the longer
  texts show.
- *Input message* is the data-validation prompt of the cells named. Each
  table gives the text before the correction and the text now in the file;
  a quoted text is the part of the cell or line that changes.

<a id="corrections-diff-10"></a>

### For DIFF-10: Articles 196 and 198

| File | Procedure or cell | Text before | Text now |
| --- | --- | --- | --- |
| `src/core/CORE_Engine.bas` | `FindHaircut`, REFERENCE | `CRE22.49, 22.54; CRR Art. 197, 224(1), (4)-(6).` | `CRE22.45, 22.49, 22.54; CRR Art. 196, 197, 198(1), 224(1), (4)-(6).` |
| Template | README!D19 (*Eligibility*) | `… is not eligible: lent, …` | `… is not eligible [CRR Art. 196, 197, 198(1)]: lent, …` |
| Template | Basel_vs_CRR!H8 (*Equities and gold*) | `CRE22.49; Art. 224 Table 3` | `CRE22.45, 22.49; Art. 197(1)(f)-(g), 198(1)(a), 224 Table 3` |
| Template | Basel_vs_CRR!G15 (*Funds*) | `Entered as Fund haircut H10.` | `Entered as Fund haircut H10; the conditions of Art. 198(1)(b) are taken as met.` |
| Template | Basel_vs_CRR!H15 (*Funds*) | `CRE22.49; Art. 224(5)` | `CRE22.45, 22.49; Art. 198(1)(b), 224(5)` |

<a id="corrections-diff-11"></a>

### For DIFF-11: margin lending and Article 192(3)

| File | Procedure or cell | Text before | Text now |
| --- | --- | --- | --- |
| `src/core/CORE_Config.bas` | Declarations, comment above `TT_REPO` | `[CRE22.56-22.57; CRR Art. 224(2)]` | `[CRE22.56-22.57; CRR Art. 224(2)(b)-(c), 192(3)]` |
| `src/core/CORE_Config.bas` | Declarations, comment of `REF_HOLD_CMT` | `CRE22.57; CRR Art. 224(2)` | `CRE22.57; CRR Art. 224(2)(c), 192(3)` |
| `src/core/CORE_Engine.bas` | `MinimumHolding`, REFERENCE | `CRE22.57-22.58; CRR Art. 224(2). The rule for both present is in CRE22.58 only; the CRR does not state it (PROTOTYPE.md, assumption 1).` | `CRE22.57-22.58; CRR Art. 224(2)(b)-(c), 192(3). The rule for both present is in CRE22.58 only; the CRR does not state it (PROTOTYPE.md, assumptions 1 and 10).` |
| `src/core/CORE_Engine.bas` | `HoldingFor`, REFERENCE | `CRE22.57-22.58; CRR Art. 224(2), 285(3)-(4).` | `CRE22.57-22.58; CRR Art. 192(3), 224(2), 285(3)-(4).` |
| `src/modules/SFT_Formulas.bas` | `SFT_HoldingPeriod`, REFERENCE | `CRE22.57-22.58; CRR Art. 224(2), Art. 285(3)-(4).` | `CRE22.57-22.58; CRR Art. 192(3), 224(2), Art. 285(3)-(4).` |
| Template | Params!F12 (`HoldingCapitalMarketBD`, reference) | `CRE22.57 / CRR Art. 224(2)` | `CRE22.57 / CRR Art. 224(2)(c), 192(3)` |
| Template | Params!E12, input message | `(CRE22.57; CRR Art. 224(2))` | `(CRE22.57; CRR Art. 224(2)(c), 192(3))` |
| Template | README!D16 (*Transaction type*) | `[CRE22.56-22.57; CRR Art. 224(2)]` | `[CRE22.56-22.57; CRR Art. 224(2)(b)-(c), 192(3)]` |
| Template | README!D26 (*Holding period*) | `[CRE22.57-22.58; CRR Art. 224(2), 285(3)-(4)]` | `[CRE22.57-22.58; CRR Art. 192(3), 224(2), 285(3)-(4)]` |
| Template | Basel_vs_CRR!H10 (*Holding periods*) | `CRE22.57-22.58; Art. 224(2)` | `CRE22.57-22.58; Art. 192(3), 224(2)` |

<a id="corrections-diff-12"></a>

### For DIFF-12: citations outside the registered sources

| File | Procedure or cell | Text before | Text now |
| --- | --- | --- | --- |
| `src/core/CORE_Config.bas` | Declarations, comment of `REF_CAPRATIO` | `RBC20.1; CRR Art. 92(1)(c)` | `RBC20.1; CRR Art. 92(1)(c); not registered, illustrative (D7)` |
| `src/core/CORE_Config.bas` | Declarations, comment above `SHORT_TERM_MONTHS` | `[CRE20.19, CRE20.21; CRR Art. 120(2), 121(3)(a)]` | `[CRE20.19, CRE20.21; CRR Art. 120(2), 121(3)(a); not registered, illustrative (D7)]` |
| `src/core/CORE_Engine.bas` | `LoadRiskWeightTable`, REFERENCE | `CRE20.7, 20.18-20.21, CRE54.7; CRR Art. 114, 120-122, 306(1)(a).` | `CRE20.7, 20.18-20.21; CRR Art. 114, 120-122; not registered, illustrative (D7). The QCCP class is refused.` |
| `src/core/CORE_Engine.bas` | `FindRiskWeight`, REFERENCE | `CRE20.7, 20.18-20.21, CRE54.7; CRR Art. 114, 120-122, 306(1)(a).` | `CRE20.7, 20.18-20.21; CRR Art. 114, 120-122; not registered, illustrative (D7). The QCCP class is refused.` |
| `src/modules/SFT_Formulas.bas` | `SFT_CapitalRequirement`, REFERENCE | `CRE22.48, RBC20.1; CRR Art. 92(1)(c), (4).` | `CRE22.48; RBC20.1 and CRR Art. 92(1)(c), (4), not registered; illustrative (D7).` |
| `src/modules/SFT_Formulas.bas` | Module header, REFERENCE | `risk weights per CRE20 and CRR Part Three Title II Chapter 2.` | `risk weights (illustrative) per CRE20 and CRR Part Three Title II Chapter 2, not registered.` |
| Template | Params!F19 (`CapitalRatio`, reference) | `RBC20.1 / CRR Art. 92(1)(c)` | `RBC20.1 / CRR Art. 92(1)(c) (not registered; illustrative)` |
| Template | Params!E19, input message | `(RBC20.1; CRR Art. 92(1)(c))` | `(RBC20.1; CRR Art. 92(1)(c); not registered, illustrative)` |
| Template | Params!C60 (risk-weight table title) | `Risk weights (illustrative) - CRE20 / CRR Art. 114, 120-122` | `Risk weights (illustrative) - CRE20 / CRR Art. 114, 120-122 (not registered)` |
| Template (`regulatory-tables.json`) | Params!H62:H95, the 34 risk-weight references | for example `CRE20.7 / CRR Art. 114(2)` | the same text followed by ` (not registered)` |
| Template | Params!F62:F95, input message | `(CRE20; CRR Art. 114, 120-122).` | `(CRE20; CRR Art. 114, 120-122; not registered).` |
| Template | NettingSets!G7:G206 (*Counterparty class*), input message | `(CRE20; CRR Art. 114, 120-122)` | `(CRE20; CRR Art. 114, 120-122; not registered)` |
| Template | NettingSets!I7:I206 (*SCRA grade*), input message | `(CRE20.18-20.21; CRR Art. 120-121)` | `(CRE20.18-20.21; CRR Art. 120-121; not registered)` |
| Template | README!D12 (*Regime*) | `between CRE22 / CRE20 and the CRR` | `between CRE22 / CRE20 (CRE20 not registered) and the CRR` |
| Template | README!D28 (*Capital (illustrative)*) | `[CRE22.48, RBC20.1; CRR Art. 92(1)(c)]` and `[CRE20.18-20.21; Art. 120-121]` | `[CRE22.48; RBC20.1 and CRR Art. 92(1)(c), not registered]` and `[CRE20.18-20.21; Art. 120-121, not registered]` |
| Template | README!D55 (*Status*) | `CRE20 and the consolidated CRR of 26.06.2026; only its haircut table is checked (#197)` | `CRE20 (not registered) and the consolidated CRR of 26.06.2026; its parameters are checked in docs/methodology/PARAMETER_CHECK.md (#173)` |
| Template | Basel_vs_CRR!C3 | `Checked against the registered copies (#197): CRE22, CRE54, CRE56 and CRR Art. 192-227 only.` | `Checked against the registered copies (#197, #173): CRE22, CRE54, CRE56 and CRR Art. 192-227 and 285 only; CRE20 and CRR Art. 92, 114-122, 271 and 306 are not registered.` |
| Template | Basel_vs_CRR!H6 (*Exposure method*) | `CRE22.40-22.65, CRE51.8; CRR Art. 220-227, 271(1)` | `CRE22.40-22.65, CRE51.8; CRR Art. 220-227 (Art. 271(1) not registered)` |
| Template | Basel_vs_CRR!E18, F18, H18 (*Institution risk weights*) | `Art. 120-121: the same weights and original-maturity test.`; `Yes`; `CRE20.18-20.21; Art. 120-121` | `Art. 120-121, not registered.`; `Not checked`; `CRE20.18-20.21; Art. 120-121 (not registered)` |
| Template | Basel_vs_CRR!E19, F19, H19 (*Corporate and sovereign risk weights*) | `Art. 114, 122: the same weights.`; `Yes`; `CRE20.7, CRE20 corporates; Art. 114, 122` | `Art. 114, 122, not registered.`; `Not checked`; `CRE20.7, CRE20 corporates; Art. 114, 122 (not registered)` |
| Template | Basel_vs_CRR!E20, F20, H20 (*QCCP*) | `2% under Art. 306(1)(a).`; `Yes`; `CRE54.7; Art. 306(1)(a)` | `Art. 306(1)(a), not registered.`; `Not checked`; `CRE54.7; Art. 306(1)(a) (not registered)` |
| Template | Basel_vs_CRR!E21, F21, H21 (*Capital requirement*) | `Art. 92(1)(c).`; `Yes`; `RBC20.1; Art. 92(1)(c)` | `Art. 92(1)(c), not registered.`; `Not checked`; `RBC20.1; Art. 92(1)(c) (not registered)` |

<a id="corrections-diff-12-art120"></a>

#### Article 120, registered on 2026-12-17

Once the extract of Article 120 was registered (#371), the marks that
called it unregistered were corrected; the weights stay *illustrative*,
and Articles 114, 121 and 122, CRE20 and RBC20 stay *not registered*. No
statement, constant, value or `UPDATED` date of the VBA changed. *Text
before* is the text after the corrections above.

| File | Procedure or cell | Text before | Text now |
| --- | --- | --- | --- |
| `src/core/CORE_Config.bas` | Declarations, comment above `SHORT_TERM_MONTHS` | `Months within which … [CRE20.19, CRE20.21; CRR Art. 120(2), 121(3)(a); not registered, illustrative (D7)]` | `Months of original maturity within which … [CRE20.19, CRE20.21, not registered; CRR Art. 120(2); Art. 121(3)(a), not registered; illustrative (D7)]` |
| `src/core/CORE_Engine.bas` | `LoadRiskWeightTable` and `FindRiskWeight`, REFERENCE | `CRR Art. 114, 120-122; not registered, illustrative (D7).` | `CRR Art. 114, 120-122; only Art. 120 registered; illustrative (D7).` |
| Template | Params!C60 (risk-weight table title) | `… CRR Art. 114, 120-122 (not registered)` | `… CRR Art. 114, 120-122 (only Art. 120 registered)` |
| Template (`regulatory-tables.json`) | Params!H69:H74 (`INST_CQS1` to `INST_CQS6`) | `CRE20.18 / CRR Art. 120(1) (not registered)` | `CRE20.18 (not registered) / CRR Art. 120(1), Table 1` |
| Template (`regulatory-tables.json`) | Params!H75:H80 (`INST_ST_CQS1` to `INST_ST_CQS6`) | `CRE20.18-20.19 / CRR Art. 120(2) (not registered)` | `CRE20.18-20.19 (not registered) / CRR Art. 120(2), Table 2` |
| Template | Params!F62:F95, input message | `(CRE20; CRR Art. 114, 120-122; not registered).` | `(CRE20; CRR Art. 114, 120-122; only Art. 120 registered).` |
| Template | NettingSets!G7:G206 (*Counterparty class*), input message | `(CRE20; CRR Art. 114, 120-122; not registered)` | `(CRE20; CRR Art. 114, 120-122; only Art. 120 registered)` |
| Template | NettingSets!I7:I206 (*SCRA grade*), input message | `(CRE20.18-20.21; CRR Art. 120-121; not registered)` | `(CRE20.18-20.21; CRR Art. 121; not registered)`: the SCRA grades are those of Art. 121 |
| Template | README!D31 (*Capital (illustrative)*) | `[CRE20.18-20.21; Art. 120-121, not registered]. Illustrative only: the risk-weight table is not checked.` | `[CRR Art. 120; CRE20.18-20.21 and Art. 121, not registered]. Illustrative only: of the risk-weight table, only the weights of rated institutions are checked, against Art. 120.` |
| Template | Basel_vs_CRR!C3 | `(#197, #173): CRE22, CRE54, CRE56 and CRR Art. 192-227 and 285 only; CRE20 and CRR Art. 92, 114-122, 271 and 306 are not registered.` | `(#197, #173, #371): CRE22, CRE54, CRE56 and CRR Art. 120, 192-227 and 285 only; CRE20 and CRR Art. 92, 114, 121, 122, 271 and 306 are not registered.` |
| Template | Basel_vs_CRR!E18, F18, G18, H18 (*Institution risk weights*) | `Art. 120-121, not registered.`; `Not checked`; `Illustrative RW_Table; short-term only when every transaction qualifies; …`; `CRE20.18-20.21; Art. 120-121 (not registered)` | `Art. 120: 20/30/50/100/100/150; original maturity of 3 months or less 20/20/20/50/50/150. Art. 121, not registered.`; `Not checked: CRE20 is not registered`; `Illustrative RW_Table, rated weights equal to Art. 120; short-term only when every transaction qualifies; no short-term credit assessment (Art. 120(3)); …`; `CRE20.18-20.21 (not registered); Art. 120; Art. 121 (not registered)` |

<a id="corrections-diff-13"></a>

### For DIFF-13: the Basel_vs_CRR comparisons

With the template rows of DIFF-01, DIFF-03 and DIFF-04. All are made, F11 included.

| File | Procedure or cell | Text before | Text now |
| --- | --- | --- | --- |
| Template | Basel_vs_CRR!E7 (*Haircut table*) | `Art. 224 Table 1 with 20-, 10- and 5-day columns; the 10-day column equals CRE22.49 since CRR3.` | the same, followed by ` The 20- and 5-day columns are the 10-day values times sqrt(2) and sqrt(1/2), rounded to three decimals.` |
| Template | Basel_vs_CRR!E11, F11 (*20-day holding period and disputes*) | `Through Art. 285(3)-(4).`; `Yes` | `Through Art. 224(2) and 285(3)-(4): 20 BD after more than 5,000 trades during a quarter (for the following quarter) or with illiquid collateral; at least double after more than two disputes over the two preceding quarters lasting longer than the applicable margin period of risk.`; `Yes, except the period against which disputes are measured` |
| Template | Basel_vs_CRR!F12 (*Scaling*) | `Yes (same figure)` | `Yes, to the rounding of the printed 5- and 20-day columns (at most 0.000447 percentage points)` |
| Template | Basel_vs_CRR!E13, F13, H13 (*Netting formula*) | `Same formula since CRR3; counts groups of the same securities and commodity types.`; `Yes`; `CRE22.64-22.65; Art. 220(3)` | `Same formula since CRR3; a group of securities also shares its liquidation period, and the sums run to N.`; `Yes, except the groups by liquidation period and the range of the sums (assumptions 10 and 12 of PROTOTYPE.md)`; `CRE22.64-22.65; Art. 220(3), (5)` |
| Template | Basel_vs_CRR!F16, G16 (*0% haircut*) | `Yes`; `Declared per netting set; observable conditions checked.` | `No: CRE22.36(8) has no counterpart in Art. 227(2), and Art. 227(3) lists the core market participants that CRE22.37 leaves to the national supervisor`; `Declared per netting set; observable conditions checked, with daily remargining and one currency over the netting set, stricter than Art. 227(2)(b)-(c) (assumption 6 of PROTOTYPE.md).` |
