# 🧪 Numerical test cases

This document defines how K-SFTs's numerical test cases are written:
files, inputs and their units, expected results and their provenance,
tolerances, case categories, invalid inputs and when a rule counts as
validated. Sources and rule IDs come from the [methodology](README.md).

> [!IMPORTANT]
> **Status on 2026-12-01: the first real cases, all illustrative.** Every
> case of `tests/fixtures/` is `illustrative`: I derived their expected
> values with my own Python reference (`tests/derivations/sft_reference.py`),
> which shares no code with the VBA engine, and no external implementation
> or published example stands behind them. They validate no rule
> ([completeness policy](#completeness-policy)). The input contract
> (`docs/contracts/`) is not written yet, so the keys of these cases are
> those of the 0.2.0 prototype, fixed once in
> [Prototype input keys](#prototype-input-keys)
> ([#174](https://github.com/danielep71/K-SFTs/issues/174)).
> `python tools/check_test_cases.py` enforces the format rules below,
> `python tests/derivations/sft_reference.py --check` that each expected
> file is what the reference writes, and `python tools/run_fixtures.py`
> [runs every case through the engine](#running-the-cases). What each of them
> does not check is listed under [Checking](#checking).

## 📁 Files

A case is one input file and one expected-result file per calculation regime:

| File | Holds |
| --- | --- |
| `tests/fixtures/<case-id>.json` | Synthetic inputs: netting sets, transactions, collateral |
| `tests/expected/<case-id>.<regime>.json` | Expected results for one regime, each with its provenance. The only regime is `crr` ([version applicability](README.md#version-applicability)) |
| `tests/derivations/<name>.py` | A script that computes expected values from the documented method, separately from the code under test. `sft_reference.py` computes those of every case here |

- Case IDs are lowercase kebab-case, equal to the fixture's file name and
  never reused.
- A case whose expected values are all `illustrative` starts with
  `illustrative-`, and only such a case may.
- Every fixture has at least one expected file, and every expected file a
  fixture.
- Files are UTF-8 JSON, stored with LF. All data is **synthetic**: never real
  transactions, counterparties, collateral or portfolio extracts
  ([SECURITY.md](../../SECURITY.md)).

<a id="fixture-format"></a>

## 📥 Fixture format

```json
{
  "schema_version": 1,
  "kind": "sft-fixture",
  "id": "illustrative-over-collateralised",
  "synthetic": true,
  "description": "Collateral worth 50% more than the cash lent, so the netted exposure is negative before the floor and E* is exactly 0 while the sums, net and gross stay positive",
  "category": "boundary",
  "calculation_currency_code": "EUR",
  "valuation_date": "2026-09-30",
  "netting_sets": [
    {
      "id": "NS-OVERCOLL",
      "counterparty_id": "BANK-L",
      "inputs": {
        "master_netting_agreement_flag": true,
        "counterparty_class_code": "INST",
        "counterparty_credit_quality_step_count": 1,
        "large_or_illiquid_flag": false,
        "margin_disputes_flag": false,
        "zero_haircut_conditions_flag": false
      },
      "transactions": [
        {
          "id": "OC-T1",
          "product": "reverse_repo",
          "inputs": {
            "start_date": "2026-09-28",
            "maturity_date": "2026-10-28",
            "asset_code": "CASH",
            "market_value_amount": 10000000,
            "currency_code": "EUR"
          }
        }
      ],
      "collateral": [
        {
          "id": "OC-C1",
          "transaction_id": "OC-T1",
          "inputs": {
            "asset_code": "DEBT",
            "issue_id": "DE-BUND-2030",
            "issuer_code": "SOV",
            "credit_quality_step_count": 1,
            "security_maturity_date": "2030-08-15",
            "market_value_amount": 15000000,
            "currency_code": "EUR"
          }
        }
      ]
    }
  ]
}
```

| Rule | Detail |
| --- | --- |
| Envelope | `schema_version` (1), `kind` (`sft-fixture`), `id`, `synthetic` (`true`), `description`, `category`, `calculation_currency_code` and `valuation_date` are required, and no other key is allowed |
| Identifiers | Each netting set has an `id`, unique in the fixture, and a `counterparty_id`. Each transaction and each collateral item has an `id`, unique in the fixture. A collateral item's `transaction_id` names a transaction of the same netting set, or is `null` for collateral held at netting-set level |
| Products | `product` is one of `repo`, `reverse_repo`, `securities_lending`, `securities_borrowing` or `margin_lending`, the products of D4. Naming one does not put it in scope |
| Inputs | Every quantity sits in an `inputs` object, whose keys are lower snake case and end in a unit suffix (below). Which keys exist is decided by the input contract; until it is written, only `illustrative-` cases may exist, and the keys of the prototype are those of [Prototype input keys](#prototype-input-keys) |
| Currencies | `calculation_currency_code` is the currency of results. An object whose `inputs` hold an `_amount` key also holds `currency_code`, the currency of all its amounts, so a currency mismatch is always visible. The prototype's cases give the rate into the calculation currency in `fx_rate` ([Prototype input keys](#prototype-input-keys)) |
| Signs | Amounts are unsigned unless the input contract defines a signed field; direction comes from `product` and the contract, never from a sign convention invented in a case |

**Unit suffixes.** A key without one of these suffixes is rejected:

| Suffix | Value |
| --- | --- |
| `_amount` | Number in the object's `currency_code`, unscaled |
| `_rate`, `_factor` | Decimal number: `0.05`, never `5` meaning 5% |
| `_years` | Number of years |
| `_business_days`, `_count` | Whole number, at least 0 |
| `_date` | Text, ISO `YYYY-MM-DD` |
| `_flag` | `true` or `false` |
| `_code` | Text code; one ending `currency_code` is three upper-case letters (ISO 4217) |
| `_id` | Text identifier |

`null` means not applicable. Files are strict JSON and numbers are finite, in
every category: `NaN`, `Infinity` and a number that overflows to infinity
(such as `1e400`) are rejected. A non-finite input is tested in a VBA test
module instead ([#7](https://github.com/danielep71/K-SFTs/issues/7)). A
file holding only `null`, or anything other than an object, is rejected,
never skipped.

<a id="prototype-input-keys"></a>

## 🔌 Prototype input keys

The input contract does not exist yet, so the keys of the cases that the 0.2.0
prototype runs are fixed here, once. `tools/fixture_keys.py` reads these
tables; the workbook runner (`tools/run_fixtures.py`) and the Python reference
(`tests/derivations/sft_reference.py`) both read the fixtures through them and
share nothing else, so that this document, not either program, defines which
fixture key fills which workbook column and which workbook output answers
which expected quantity. A change to a table is a change to every case.

How a fixture becomes the workbook's input:

- A **transaction** of the fixture is the leg the bank **lent** (`LENT`: cash
  lent, or the securities lent, which is `E`); each **collateral** item that
  names it by `transaction_id` is a leg the bank **received** (`RECEIVED`,
  which is `C`). The prototype has no collateral held at netting-set level:
  a `transaction_id` that names no transaction is refused by the runner and
  the reference. A transaction's own `id` is both the `LegID` and the
  `TransactionID` of its lent leg.
- The workbook repeats on every leg what belongs to the transaction: the
  `NettingSetID` of the containing netting set, the transaction type, the
  start date and the maturity date. A leg is written in the order of its
  transaction, the lent leg first, then the legs received for it, in the
  order of the fixture.
- `valuation_date` is the reporting date and `calculation_currency_code` the
  reporting currency of the workbook's `Params` sheet. The regime is `CRR`;
  every other parameter is the template's, which the runner checks against
  `tests/derivations/prototype/demo-portfolio.json` before it runs a case.
- Currencies are converted with `fx_rate`, the units of `currency_code` per
  one unit of the calculation currency, as the market quotes it (EUR/USD 1.16
  is 1.16 with EUR): an amount is divided by it. It is absent or `null` for the
  calculation currency (rate 1) and required for any other; a currency has
  one rate in a fixture, because the workbook has one FX table.
- A flag is `Y` or `N` on the sheet, a `null` is a blank cell, a date is a
  date and every other value is written as it is. A credit quality step is a
  whole number of 1 to 6 (`_count`, the contract's whole-number suffix), blank
  when unrated.

**Inputs.** `In` is where the key sits in the fixture: `field` (beside `id`),
`inputs`, or `derived`, a column filled from the structure and not from a key.
`Level` `leg` applies to a transaction and to a collateral item.

| Level | Key | In | Sheet | Column | Header on the sheet | Field | Encoding |
| --- | --- | --- | --- | --- | --- | --- | --- |
| fixture | `valuation_date` | field | Params | `AsOfDate` | - | AsOfDate | date |
| fixture | `calculation_currency_code` | field | Params | `ReportingCcy` | - | ReportingCcy | text |
| netting_set | `id` | field | NettingSets | C | NettingSetID | id | text |
| netting_set | `counterparty_id` | field | NettingSets | D | Counterparty | counterparty | text |
| netting_set | `master_netting_agreement_flag` | inputs | NettingSets | E | Eligible master netting agreement (Y/N) | mna | flag |
| netting_set | `settlement_currency_code` | inputs | NettingSets | F | Settlement ccy (blank = reporting) | settlement_ccy | text |
| netting_set | `counterparty_class_code` | inputs | NettingSets | G | Counterparty class (SOV / INST / CORP) | class | text |
| netting_set | `counterparty_credit_quality_step_count` | inputs | NettingSets | H | Counterparty CQS (1-6, blank = unrated) | cqs | count |
| netting_set | `scra_grade_code` | inputs | NettingSets | I | SCRA grade (A / A_ENH / B / C) | scra | text |
| netting_set | `remargin_frequency_business_days` | inputs | NettingSets | J | Remargin frequency N_R (BD) | remargin_bd | count |
| netting_set | `large_or_illiquid_flag` | inputs | NettingSets | K | >5,000 trades or illiquid collateral (Y/N) | large | flag |
| netting_set | `margin_disputes_flag` | inputs | NettingSets | L | Margin disputes (Y/N) | disputes | flag |
| netting_set | `holding_period_override_business_days` | inputs | NettingSets | M | Holding period override (BD) | holding_override | count |
| netting_set | `zero_haircut_conditions_flag` | inputs | NettingSets | N | 0% haircut conditions met (Y/N) | zero_haircut | flag |
| netting_set | `risk_weight_override_rate` | inputs | NettingSets | O | Risk weight override | rw_override | number |
| netting_set | `regime_code` | inputs | NettingSets | P | Regime override (blank = Params) | regime | text |
| transaction | `id` | field | Transactions | C | LegID | leg | text |
| transaction | `id` | field | Transactions | D | TransactionID | tx | text |
| transaction | `product` | field | Transactions | F | Transaction type | type | product |
| transaction | `start_date` | inputs | Transactions | G | Start date | start | date |
| transaction | `maturity_date` | inputs | Transactions | H | Maturity date (blank = open) | maturity | date |
| collateral | `id` | field | Transactions | C | LegID | leg | text |
| collateral | `transaction_id` | field | Transactions | D | TransactionID | tx | text |
| leg | - | derived | Transactions | E | NettingSetID | ns | text |
| leg | - | derived | Transactions | I | Side (LENT / RECEIVED) | side | text |
| leg | `asset_code` | inputs | Transactions | J | Asset type | asset | text |
| leg | `issue_id` | inputs | Transactions | K | Issue ID | issue | text |
| leg | `issuer_code` | inputs | Transactions | L | Issuer type (SOV / INST / CORP / SEC) | issuer | text |
| leg | `credit_quality_step_count` | inputs | Transactions | M | Issue CQS (1-6, blank = unrated) | cqs | count |
| leg | `security_maturity_date` | inputs | Transactions | N | Security maturity date | sec_maturity | date |
| leg | `listing_code` | inputs | Transactions | O | Equity listing (MAIN / LISTED / OTHER) | listing | text |
| leg | `fund_haircut_rate` | inputs | Transactions | P | Fund haircut H10 | fund_h | number |
| leg | `market_value_amount` | inputs | Transactions | Q | Market value | mv | number |
| leg | `currency_code` | inputs | Transactions | R | Currency | ccy | text |
| leg | `fx_rate` | inputs | Params | `FX_Table` | Currency Code | fx | number |

**Products.** A fixture's `product` stands for the workbook's transaction
type. A value that is in neither column is written upper-cased, so that an
`invalid` case can test it.

| Product | Transaction type |
| --- | --- |
| `repo` | REPO |
| `reverse_repo` | REVREPO |
| `securities_lending` | SECLEND |
| `securities_borrowing` | SECBORROW |
| `margin_lending` | MARGINLEND |

**Outputs.** The quantity of an expected output, where the workbook shows it
and which field of the reference's result answers it. `Results` is the sheet
of that name, one row per netting set; `Positions` is read on its
`TRANSACTION` rows, which exist for a netting set calculated without netting,
one per transaction, found by the transaction's `id`. `Unit` `currency` is
the calculation currency; `Domain` `non-negative` makes a negative workbook
value fail before any tolerance applies. The rule IDs are those of the
[traceability](README.md#traceability) table: the first for a netting set
under a master netting agreement, the second for transactions calculated one
by one; `-` is none. The holding period takes `CRR.285.3` for a netting set
flagged large or illiquid and `CRR.285.4` for one flagged with margin
disputes, as the value then follows Article 285. The net exposure, the gross
exposure and the FX term of a netting set declared to meet the 0% haircut
conditions take `CRR.227`, as that article sets their haircuts to 0. The net
and the gross exposure take `CRR.226` otherwise: they are sums of the issue
positions times the haircut scaled by the holding period, and the other
figures of the netting formula take `CRR.220.3`. A quantity the reference
does not compute for a netting set, such as the net exposure of a netting set
without netting or any figure of a refused one, is not expected for it.

| Quantity | Source | Column | Field | Unit | Domain | Rule, netted | Rule, single |
| --- | --- | --- | --- | --- | --- | --- | --- |
| `netting_set_status` | Results | Status | status | text | any | - | - |
| `holding_period_business_days` | Results | Holding period T_M (BD) | holding_bd | business_days | non-negative | CRR.224.2 | CRR.224.2 |
| `exposure_sum_amount` | Results | Sum E (lent) | sum_e | currency | non-negative | CRR.220.3 | CRR.223.5 |
| `collateral_sum_amount` | Results | Sum C (received) | sum_c | currency | non-negative | CRR.220.3 | CRR.223.5 |
| `net_exposure_amount` | Results | Net exposure | net | currency | non-negative | CRR.226 | - |
| `gross_exposure_amount` | Results | Gross exposure | gross | currency | non-negative | CRR.226 | - |
| `issue_count` | Results | N (issues) | n | 1 | non-negative | CRR.220.3 | - |
| `systematic_term_amount` | Results | 0.4 x net | systematic | currency | non-negative | CRR.220.3 | - |
| `idiosyncratic_term_amount` | Results | 0.6 x gross / sqrt(N) | idiosyncratic | currency | non-negative | CRR.220.3 | - |
| `fx_term_amount` | Results | FX term | fx_term | currency | non-negative | CRR.220.3 | CRR.223.1 |
| `fully_adjusted_exposure_amount` | Results | E* (EAD) | e_star | currency | non-negative | CRR.220.3 | CRR.223.5 |
| `transaction_fully_adjusted_exposure_amount` | Positions | E* (transaction) | transaction_e_star | currency | non-negative | - | CRR.223.5 |
| `illustrative_risk_weight_rate` | Results | Risk weight (illustrative) | rw | 1 | non-negative | - | - |
| `illustrative_risk_weighted_amount` | Results | RWA (illustrative) | rwa | currency | non-negative | - | - |
| `illustrative_own_funds_amount` | Results | Own funds requirement (illustrative) | own_funds | currency | non-negative | - | - |

The quantities that start with `illustrative_` are the risk weight, the RWA
and the own funds requirement, which D7 keeps illustrative
([SUPPORT_MATRIX.md](SUPPORT_MATRIX.md)); the exposure value E* and its
intermediate amounts are the supported outputs. They have no rule, which an
`illustrative` value may do.

**Status texts.** `netting_set_status` is the text of the workbook's `Status`
column, compared exactly: `VALID`, `INVALID: 1 input error(s)` (the count of
errors of the netting set), `INCOMPLETE: 1 of 2 transaction(s) rejected` and
`NO TRANSACTIONS`. When the run stops, as it does for a reporting date before
2025-01-01, the workbook shows no netting set; the runner then reads the
first word of the run's result line, `STOPPED`, as the status of every
netting set of the case.

<a id="expected-format"></a>

## 📤 Expected-result format

```json
{
  "schema_version": 1,
  "kind": "sft-expected",
  "fixture": "illustrative-over-collateralised",
  "regime": "CRR",
  "outputs": [
    {
      "quantity": "netting_set_status",
      "netting_set": "NS-OVERCOLL",
      "transaction": null,
      "rule": null,
      "text": "VALID",
      "reference": {
        "class": "illustrative",
        "source": null,
        "locator": null,
        "derivation": "Status of the netting set under SUPPORT_MATRIX.md: the netting set is calculated. Computed by tests/derivations/sft_reference.py from the fixture illustrative-over-collateralised with the parameters of tests/derivations/prototype/demo-portfolio.json; illustrative, not a validation figure.",
        "script": "tests/derivations/sft_reference.py",
        "derived_by": "Daniele Penza",
        "reviewed_by": null,
        "date": "2026-12-01"
      }
    },
    {
      "quantity": "fully_adjusted_exposure_amount",
      "netting_set": "NS-OVERCOLL",
      "transaction": null,
      "rule": "CRR.220.3",
      "value": 0.0,
      "unit": "EUR",
      "tolerance": {
        "absolute": 1e-06,
        "relative": 1e-09
      },
      "reference": {
        "class": "illustrative",
        "source": null,
        "locator": null,
        "derivation": "E* = max(0, sum E - sum C + 0.4 net + 0.6 gross / sqrt(N) + FX term) (CRR Art. 220(3)). Computed by tests/derivations/sft_reference.py from the fixture illustrative-over-collateralised with the parameters of tests/derivations/prototype/demo-portfolio.json and no intermediate rounding; illustrative, not a validation figure.",
        "script": "tests/derivations/sft_reference.py",
        "derived_by": "Daniele Penza",
        "reviewed_by": null,
        "date": "2026-12-01"
      }
    }
  ]
}
```

| Rule | Detail |
| --- | --- |
| Envelope | `schema_version` (1), `kind` (`sft-expected`), `fixture` (an existing case ID), `regime` (a regime of the [version applicability](README.md#version-applicability) table, `CRR`, matching the lower-case file-name suffix) and a non-empty `outputs` list are required |
| Calculation date | The fixture's `valuation_date` selects the version of the controlling text: it must fall within the dates of a row of the version applicability table for the file's regime. A case dated before 1 January 2025 is rejected, because the pre-CRR3 text is not registered. The one exception is an `invalid` case, which may be dated before the earliest registered version so that it can show the refusal of such a date ([SUPPORT_MATRIX.md](SUPPORT_MATRIX.md)); a date after the end of a version or between two versions is rejected in every category |
| Output scope | `netting_set` names a netting set of the fixture; `transaction`, when not `null`, names a transaction of that netting set. A netting-set output has `transaction: null` |
| Quantity | Lower snake case. The quantity names of real cases are fixed with the output contract (D7); until then, those of the output table under [Prototype input keys](#prototype-input-keys). An `illustrative-` case may use a name that starts with `illustrative_` for a value D7 keeps illustrative or a value that only shows the format |
| Number | `value`, `unit` and `tolerance`. `unit` is a currency code for an amount, `1` for a rate or factor, `years` or `business_days` |
| Text | `text`, compared exactly, with no `unit` or `tolerance`. A rejection is a text output whose quantity ends in `_status` |
| Rule | A rule ID under the [traceability](README.md#traceability) convention, `CRR.<article>[.<paragraph>]`. A Basel paragraph is never a rule ID: Basel is a methodological reference, not a calculation regime. It may be `null` only for an `illustrative` value |
| Reference | One per output; see [reference classes](#reference-classes) |

<a id="reference-classes"></a>

## 🏷️ Reference classes

Every expected value carries exactly one class. Only the first two are
numerical-validation references.

| Class | Meaning | Required fields |
| --- | --- | --- |
| `published` | Printed in a registered source, for example a worked example | `source` (a register ID), exact `locator` (paragraph, example, table) |
| `independent` | Computed by an external implementation by another author, registered as a source with an ID starting `IMPL-` | `source` (`IMPL-…`), `locator`, `derivation`, `derived_by` (the implementation and its version) |
| `illustrative` | Shows the format or a behaviour; **not** a validated SFT figure | `derivation` saying why it exists and how the value was obtained |

- A `published` value never cites an `IMPL-` source, and an `independent`
  value always does. A value derived within the project, even from a
  registered text, stays `illustrative`.
- `script`, when not `null`, names a file under `tests/derivations/` that
  computed the value; it must exist.
- `reviewed_by` may be `null`: the code under test and its expected values
  both come from me, and no independent reviewer is required.
- **Examples are never benchmarks.** Derivative SA-CCR examples or thresholds
  are not SFT references; the register holds no such source, so no case can
  cite one.
- Test output reports `illustrative` results separately and never as
  validation.

<a id="tolerance"></a>

## 📏 Tolerance

An actual result `a` matches the expected value `e` when

```text
|a − e| ≤ max(absolute, relative × |e|)
```

Both bounds are stated on every numeric output, as finite numbers of at least
0; there is no hidden default. Both 0 means an exact comparison, for whole
numbers only.

| Reference | `absolute` | `relative` |
| --- | --- | --- |
| `independent` or `illustrative`, full precision | `1e-6` currency units (`1e-9` for a rate or factor) | `1e-9` |
| `published`, rounded | Half a unit of the last printed digit: printed in thousands → `500` | `0` |

- **Near zero** the absolute bound governs: as `|e|` shrinks, the relative
  term vanishes, so an expected `0` is matched within `absolute` only. An
  `absolute` of 0 with an expected 0 therefore demands an exact zero.
- **Domain rules apply before tolerance:** a quantity that must not be
  negative, such as an exposure value, fails if it is negative, however
  small.
- Results are compared unrounded; the engine does not round intermediate
  values (D8).
- **Scaling from the 10-day column** (assumption 9 of
  [PROTOTYPE.md](PROTOTYPE.md#assumptions-and-open-points), DIFF-03). The
  reference scales the 10-day haircut as the engine does, so the
  `illustrative` cases carry the full-precision tolerance. A `published` or
  `independent` value read from the CRR's printed 5-day or 20-day columns
  differs from that scaling by the rounding of the tables, at most
  4.47 × 10⁻⁶ as a decimal; such a case states a tolerance of at least that
  fraction of the amount the haircut applies to, and says so in its
  `derivation`. No case does yet.

<a id="categories"></a>

## 🗂️ Case categories

Each fixture declares one `category`:

| Category | Covers |
| --- | --- |
| `nominal` | Typical inputs within the domain |
| `boundary` | Values on a domain edge: zero amounts, results that must be exactly zero, a haircut or holding period at a regulatory floor, a single transaction, a single security issue |
| `invalid` | Inputs that must be rejected: missing or unknown fields, negative amounts where not allowed, a maturity before the start, an unknown product or currency |

<a id="invalid-inputs"></a>

### Invalid inputs

- An `invalid` case is expected to be **rejected**, never calculated: each of
  its expected files holds at least one `_status` text output, and no numeric
  output for a transaction or netting set it rejects.
- In an `invalid` case the checker still enforces the structure (envelope,
  identifiers, keys, unit suffixes, links between items), but not the domain
  of the values: an unknown product, a value of the wrong type for its suffix,
  a malformed currency code or an amount without `currency_code` are allowed,
  because they are what the case tests. In every other category they are
  rejected.
- The status texts are fixed with the output contract. Until then the
  prototype's are those of [Prototype input keys](#prototype-input-keys):
  `INVALID: 1 input error(s)` for a netting set in the `BCBS` regime or of the
  class `QCCP`, `INCOMPLETE: 1 of 2 transaction(s) rejected` for an
  unsupported asset code, and `STOPPED` for a reporting date before
  2025-01-01, which stops the run. A rejection never substitutes a default
  value ([VBA_HOUSE_STYLE.md](../VBA_HOUSE_STYLE.md#errors)).
- Inputs JSON cannot express (non-finite numbers, wrong VBA types) are tested
  in a VBA test module instead of a fixture.

<a id="completeness-policy"></a>

## ✅ Completeness policy

- A rule in the [traceability](README.md#traceability) table is **validated**
  only when at least one `published` or `independent` case passes for it.
  `illustrative` cases never count.
- Each implemented rule also needs at least one `boundary` case, and each
  public input domain at least one `invalid` case, as a fixture or a VBA test.
- A run of the test harness that does not execute every expected case and
  assertion is **incomplete, not a pass**
  ([#7](https://github.com/danielep71/K-SFTs/issues/7)).
- A release states which rules are validated, under which version of the
  controlling text, and lists
  every rule that is implemented but not validated.

<a id="checking"></a>

## 🔎 Checking

`tools/check_test_cases.py` runs in `python tools/check.py` and checks the
files under `tests/fixtures/` and `tests/expected/`: envelopes, identifiers
and references between them, products, unit suffixes and value types,
currencies, output forms and units, rule IDs, the regime and the
calculation date against the [version applicability](README.md#version-applicability)
table, reference classes and their fields, sources against the
[register](README.md#source-register), scripts,
tolerances (an exact `0` and `0` only for a whole number), the
`illustrative-` naming rule, that only `illustrative-` cases exist until
`docs/contracts/` holds the input contract, that no number anywhere in a
file overflows to infinity, and that each expected file of an `invalid` case
holds a `_status` text output.

The gate `fixture-expected` of `python tools/check.py` runs
`python tests/derivations/sft_reference.py --check`, which writes every
expected file in memory from the fixture and fails if the file on disk
differs, if one is missing or if one has no fixture: an expected value can be
changed only by changing the reference or the fixture, never by hand.

It does not check:

- whether an input key or a quantity name belongs to the input and output
  contract, which does not exist yet;
- that the tolerance bounds follow the table under [Tolerance](#tolerance),
  which is review guidance;
- that an `invalid` case has no numeric output for what it rejects;
- any value: nothing is computed or compared. The expected files are
  compared with the reference by `sft_reference.py --check`, and with the
  engine by `tools/run_fixtures.py` ([below](#running-the-cases)); running
  cases in Excel belongs to the regression harness
  ([#7](https://github.com/danielep71/K-SFTs/issues/7)).

<a id="running-the-cases"></a>

## ▶️ Running the cases

```sh
python tools/run_fixtures.py                          # needs LibreOffice, its Python bridge and openpyxl
python tests/derivations/sft_reference.py --check     # needs Python only: expected files against the reference
python tests/derivations/sft_reference.py --write-expected   # rewrite the expected files after a reviewed change
```

`tools/run_fixtures.py` loads each fixture into the input sheets of
`src/workbook/SFT_Template.xlsx` in a fresh headless LibreOffice document
(the modules and shims of `tools/lo_regression.py`), runs
`M_Main.RunSFT_Silent`, reads `Results` and `Positions`, and compares every
output of the case's expected file with its tolerance. Before a case runs it
checks that each input column of the template carries the header of the
[input table](#prototype-input-keys) and that every template parameter the
case does not set equals the reference's parameter set. It exits 0 only when
every output of every case passes, 1 when one fails or a case could not run,
and 2 when no fixture exists or LibreOffice cannot start.

It writes `test-results/fixture-run.json` (the ignored directory; `--report`
chooses another path): for each case and output the quantity, netting set,
transaction, rule, reference class, unit, expected value, actual value,
difference, tolerance with the bound applied, and status, then the totals,
the totals by reference class, the commit with its dirty flag, the versions
of Python and LibreOffice, and the sole wall-clock field, `generated`. Cases,
and outputs within a case, are in a fixed order, so two runs of the same
commit differ only in `generated`. `illustrative` results are counted apart
and the run states that it validates no rule.

LibreOffice in VBA compatibility mode is not Excel: this run is not Excel
evidence. The workbook is checked in Excel by the harness of
[INSTALLATION.md](../../INSTALLATION.md#running-the-harness) and the
`tools/check_excel_run.py` record, which compare no case. Both the engine and
the reference are mine and written from one specification, so a run that
passes shows that the two agree, not that either is right: only a `published`
or `independent` case ([reference classes](#reference-classes)) can show
that.
