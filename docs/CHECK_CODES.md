# 🏷️ Checks codes

Every line of the **Checks** sheet carries a stable **Code**, the **Field** it concerns and the **Origin** that raised it
([#373](https://github.com/danielep71/K-SFTs/issues/373)), after the five columns it already had:

| Column | Holds |
| --- | --- |
| Severity, Sheet, Row, Reference, Message | As before: the message text may change between versions |
| Code | The rule, as listed below: stable, case-sensitive, never reused for another rule |
| Field | The input column or parameter concerned: a column by its header up to ` (`, a parameter by its code; a layout line names the header expected; blank when the rule spans the row, the table or the run |
| Origin | The procedure that raised the line, `module.procedure` |

The sheet has a filter on its header: filter by Code to see every line of one rule, by Field to see one column, or by
Severity. Each run, Validate inputs and Clear outputs clears the filter criteria before writing, so that no line is hidden.
Scenarios and other consumers match the Code (and the Field when it matters), not the wording of the Message.

A rule shared by several columns keeps one code and names the column in Field: `NS-FLAG` for every Y/N column of
NettingSets. A code changes only when the rule changes; a rule that is removed keeps its code out of use.

## Severity

- **ERROR**: the input is rejected. On Params or a table of Params, or on a layout, the run stops with no results; on
  NettingSets the netting set's E* is withheld (INVALID); on Transactions the transaction is rejected and its netting set
  is INCOMPLETE.
- **WARNING**: accepted with an assumption, which the message states.
- **INFO**: information only; every WHAT-IF line is INFO.

## How it is checked

`python tools/check_codes.py` runs in `python tools/check.py` (the `check-codes` gate). It reads the VBA source and this
page and fails when a call of `LogMsg`, `LegError`, `LegNote`, `NsError` or `Deviation` does not name a code as a
literal first argument (only the wrappers in `CORE_Engine` pass on the code they receive), when a code is not listed
here, when a code listed here is never raised, or when the severity raised is not the one listed. The workbook
scenarios read the Code of every Checks line and fail on one not listed here
([`tools/run_scenarios.py`](../tools/run_scenarios.py)).

## Codes

105 codes, by the sheet they concern.


### Run and layout

| Code | Severity | Field | Meaning | What to do |
| --- | --- | --- | --- | --- |
| `RUN-CLEAN` | INFO |  | The run logged no message: the single line *No issues found.* | Nothing. |
| `RUN-ERROR` | ERROR |  | The run stopped on an unexpected error; the message gives its number and text. Every output is withdrawn. | Read the error, correct the cause and run again; report it if it repeats on valid inputs. |
| `LAYOUT-SHEET` | ERROR |  | A sheet the run needs is missing. | Rebuild the workbook from the template. |
| `LAYOUT-OUTPUT-NAME` | ERROR |  | The workbook name of an output table header is missing or no longer refers to its first header cell in column C. | Undo the change to the sheet, or rebuild from the template. |
| `LAYOUT-HEADER-NAME` | ERROR |  | The workbook name of an input table header (NettingSets, Transactions) is missing or moved. | Undo the change to the sheet, or rebuild from the template. |
| `LAYOUT-HEADER` | ERROR | the expected header | A header of NettingSets or Transactions is not the expected one: a column was inserted, deleted or moved. | Restore the column layout; the Field column names the header expected. |
| `LAYOUT-PARAM-NAME` | ERROR | the parameter | The workbook name of a parameter on Params is missing or broken. | Rebuild from the template. |
| `LAYOUT-TABLE-NAME` | ERROR |  | The workbook name of a table on Params (FX, haircuts, risk weights) is missing or broken. | Rebuild from the template. |
| `LAYOUT-TABLE-HEADER` | ERROR | the expected header | A header of a table on Params is not the expected one. | Restore the header; after the FX change of #397 the message says how to convert old rates. |

### Params

| Code | Severity | Field | Meaning | What to do |
| --- | --- | --- | --- | --- |
| `PRM-ASOF` | ERROR | `AsOfDate` | Reporting date missing or not a date. The run stops. | Enter the reporting date. |
| `PRM-ASOF-EARLY` | ERROR | `AsOfDate` | Reporting date before 2025-01-01, when the CRR as amended by Regulation (EU) 2024/1623 applies. The run stops. | Enter a reporting date from 2025-01-01. |
| `PRM-REPCCY` | ERROR | `ReportingCcy` | Reporting currency not a 3-letter code. The run stops. | Enter an ISO currency code. |
| `PRM-REGIME-BCBS` | ERROR | `Regime` | Regime BCBS is not supported: CRR is the only regime. The run stops. | Set the regime to CRR. |
| `PRM-REGIME` | ERROR | `Regime` | Regime other than CRR. The run stops. | Set the regime to CRR. |
| `PRM-NUMBER` | ERROR | the parameter | A numeric parameter is missing or not a number. The run stops. | Enter a number in the cell the Reference names. |
| `PRM-DAYSYEAR` | ERROR | `DaysPerYear` | Days per year not one of 366, 365, 364 or 360. The run stops. | Choose a value from the list. |
| `PRM-RANGE` | ERROR | the parameter | A parameter is outside its allowed range, given in the message. The run stops. | Enter a value within the range. |
| `PRM-WHOLE` | ERROR | the parameter | A parameter in business days is not a whole number. The run stops. | Enter a whole number. |
| `WHATIF-PARAM` | INFO | the parameter | A parameter differs from the regulatory set: the run is WHAT-IF. | Nothing for a deliberate sensitivity; otherwise enter the regulatory value the message gives. |

### FX, haircut and risk-weight tables

| Code | Severity | Field | Meaning | What to do |
| --- | --- | --- | --- | --- |
| `FX-CCY-ERROR` | ERROR | `Currency Code` | A currency cell of the FX table holds a worksheet error value. The run stops. | Correct the cell. |
| `FX-CCY` | ERROR | `Currency Code` | A currency of the FX table is not a 3-letter code. The run stops. | Enter an ISO currency code. |
| `FX-CCY-DUP` | ERROR | `Currency Code` | A currency is listed twice in the FX table. The run stops. | Remove one of the two rows. |
| `FX-RATE` | ERROR | `Units of ccy per 1 unit of reporting ccy` | An FX rate is missing or not a number. The run stops. | Enter the rate, or press Download prices. |
| `FX-RATE-ZERO` | ERROR | `Units of ccy per 1 unit of reporting ccy` | An FX rate is 0 or below. The run stops. | Enter a rate above 0. |
| `FX-REPCCY` | ERROR | `ReportingCcy` | The reporting currency is not in the FX table. The run stops. | Add it to the FX table with rate 1. |
| `FX-REPCCY-RATE` | ERROR | `Units of ccy per 1 unit of reporting ccy` | The rate of the reporting currency is not 1. The run stops. | Set it to 1; after changing the reporting currency, rebase the rates. |
| `HC-KEY-ERROR` | ERROR | `HC_Key` | A key of the haircut table holds a worksheet error value. The run stops. | Correct the row, or restore the row from the template. |
| `HC-KEY-DUP` | ERROR | `HC_Key` | A key is listed twice in the haircut table. The run stops. | Remove one of the two rows. |
| `HC-VALUE` | ERROR | `Haircut H10` | A haircut is missing or not a number. The run stops. | Enter the haircut, or restore the row from the template. |
| `HC-RANGE` | ERROR | `Haircut H10` | A haircut is outside 0 to 1. The run stops. | Enter a haircut from 0 to 1. |
| `HC-REGIMES` | ERROR | `Regimes` | A haircut row is limited to a regime other than BOTH or CRR. The run stops. | Set Regimes to BOTH or CRR. |
| `HC-EMPTY` | ERROR |  | The haircut table is empty. The run stops. | Restore the table from the template. |
| `RW-KEY-ERROR` | ERROR | `RW_Key` | A key of the risk-weight table holds a worksheet error value. The run stops. | Correct the row, or restore the row from the template. |
| `RW-KEY-DUP` | ERROR | `RW_Key` | A key is listed twice in the risk-weight table. The run stops. | Remove one of the two rows. |
| `RW-VALUE` | ERROR | `Risk weight` | A risk weight is missing or not a number. The run stops. | Enter the risk weight, or restore the row from the template. |
| `RW-RANGE` | ERROR | `Risk weight` | A risk weight is outside 0 to 12.5. The run stops. | Enter a risk weight from 0 to 12.5. |
| `RW-REGIMES` | ERROR | `Regimes` | A risk-weight row is limited to a regime other than BOTH or CRR. The run stops. | Set Regimes to BOTH or CRR. |
| `RW-EMPTY` | ERROR |  | The risk-weight table is empty. The run stops. | Restore the table from the template. |
| `WHATIF-TABLE-MISSING` | INFO |  | A row of the regulatory set is missing from a table: the run is WHAT-IF. | Restore the row from the template, unless the change is deliberate. |
| `WHATIF-TABLE-VALUE` | INFO |  | A table value differs from the regulatory set: the run is WHAT-IF. | Restore the row from the template, unless the change is deliberate. |
| `WHATIF-TABLE-REGIME` | INFO | `Regimes` | A table row is limited to one regime: the run is WHAT-IF. | Restore the row from the template, unless the change is deliberate. |
| `WHATIF-TABLE-EXTRA` | INFO |  | A table holds a row that is not in the regulatory set: the run is WHAT-IF. | Remove the row, unless it is deliberate. |

### NettingSets

| Code | Severity | Field | Meaning | What to do |
| --- | --- | --- | --- | --- |
| `NS-NONE` | ERROR |  | No netting set entered. The run stops. | Enter the netting sets. |
| `NS-ID-MISSING` | ERROR | `NettingSetID` | A row has data but no netting-set ID; the row is not read. | Enter the ID, or clear the row. |
| `NS-ID-DUP` | ERROR | `NettingSetID` | A netting-set ID is entered twice; the first netting set is withheld. | Give each netting set its own ID. |
| `NS-NONE-USABLE` | ERROR |  | No netting set could be read. The run stops. | Correct the rows listed above it. |
| `NS-FLAG` | ERROR | the flag | A Y/N column holds something else: MNA, >5,000 trades, margin disputes or 0% haircut conditions (see Field). The netting set is withheld. | Enter Y or N. |
| `NS-SETTLE` | ERROR | `Settlement ccy` | The settlement currency is not in the FX table. The netting set is withheld. | Add the currency to the FX table, or correct it. |
| `NS-REGIME-BCBS` | ERROR | `Regime override` | Regime override BCBS is not supported. The netting set is withheld. | Clear the override, or set CRR. |
| `NS-REGIME` | ERROR | `Regime override` | Regime override other than blank or CRR. The netting set is withheld. | Clear the override, or set CRR. |
| `NS-CLASS-QCCP` | ERROR | `Counterparty class` | Counterparty class QCCP: exposures to CCPs are out of scope (#414). The netting set is withheld. | Leave CCP exposures out of the workbook. |
| `NS-CLASS` | ERROR | `Counterparty class` | Counterparty class not SOV, INST or CORP. The netting set is withheld. | Choose a class from the list. |
| `NS-CQS` | ERROR | `Counterparty CQS` | Counterparty CQS not blank or a whole number from 1 to 6. The netting set is withheld. | Enter the CQS, or leave it blank for unrated. |
| `NS-SCRA` | ERROR | `SCRA grade` | Unrated institution without a valid SCRA grade. The netting set is withheld. | Enter A, A_ENH, B or C. |
| `NS-SCRA-IGNORED` | WARNING | `SCRA grade` | SCRA grade given for a counterparty that is not an unrated institution; it is ignored. | Clear the grade, or check the class and CQS. |
| `NS-FREQ-NUMBER` | ERROR | `Remargin frequency N_R` | Remargin frequency not a number. The netting set is withheld. | Enter the business days between margin calls. |
| `NS-FREQ-WHOLE` | ERROR | `Remargin frequency N_R` | Remargin frequency not a whole number. The netting set is withheld. | Enter a whole number of business days. |
| `NS-FREQ-RANGE` | ERROR | `Remargin frequency N_R` | Remargin frequency below 1 business day. The netting set is withheld. | Enter 1 or more. |
| `NS-HOLD-NUMBER` | ERROR | `Holding period override` | Holding period override not a number. The netting set is withheld. | Enter a number, or clear it. |
| `NS-HOLD-WHOLE` | ERROR | `Holding period override` | Holding period override not a whole number. The netting set is withheld. | Enter a whole number of business days, or clear it. |
| `NS-HOLD-RANGE` | ERROR | `Holding period override` | Holding period override below 0. The netting set is withheld. | Enter 0 or more, or clear it. |
| `NS-HOLD-BELOW` | WARNING | `Holding period override` | Holding period override below the regulatory minimum; it is not used. | Clear it, or enter the minimum or more. |
| `NS-RW-NUMBER` | ERROR | `Risk weight override` | Risk weight override not a number. The netting set is withheld. | Enter a number, or clear it. |
| `NS-RW-RANGE` | ERROR | `Risk weight override` | Risk weight override outside 0 to 12.5. The netting set is withheld. | Enter a value from 0 to 12.5, or clear it. |
| `NS-RW-OVERRIDE` | WARNING | `Risk weight override` | The risk weight override replaces the risk weight of the table. | Nothing if deliberate; the run is WHAT-IF. |
| `WHATIF-RW-OVERRIDE` | INFO | `Risk weight override` | A risk weight override makes the run WHAT-IF. | Clear the override for a regulatory run. |
| `NS-RW-KEY` | ERROR |  | The risk-weight key of the counterparty is not in the risk-weight table. The netting set is withheld. | Restore the risk-weight table from the template. |
| `NS-ERROR-VALUE` | ERROR | the columns | Cells of the row hold a worksheet error value. The netting set is withheld. | Correct the cells Field names. |
| `NS-ZEROHC-UNMET` | ERROR | `0% haircut conditions met` | 0% haircut declared but its conditions are not met; the message says which. The netting set is withheld. | Correct the legs, or set the flag to N. |
| `NS-ZEROHC-APPLIED` | INFO | `0% haircut conditions met` | 0% haircut applied: the conditions not checked by the engine are taken as declared. | Keep the evidence of the conditions. |
| `NS-ISSUE-DIFFERS` | ERROR |  | One issue is described differently on two legs of the netting set. The netting set is withheld. | Describe the issue the same way on every leg. |

### Transactions

| Code | Severity | Field | Meaning | What to do |
| --- | --- | --- | --- | --- |
| `TX-NONE` | WARNING |  | No transaction entered. | Enter the legs on Transactions. |
| `LEG-ID-MISSING` | ERROR | `LegID` | A row has data but no leg ID. Its transaction is rejected. | Enter the leg ID. |
| `LEG-ID-DUP` | ERROR | `LegID` | A leg ID is entered twice. Its transaction is rejected. | Give each leg its own ID. |
| `LEG-TX-MISSING` | ERROR | `TransactionID` | A leg has no transaction ID. It is rejected. | Enter the transaction ID. |
| `LEG-NS` | ERROR | `NettingSetID` | The netting set of a leg is not on NettingSets. Its transaction is rejected. | Add the netting set, or correct the ID. |
| `LEG-TYPE` | ERROR | `Transaction type` | Transaction type not REPO, REVREPO, SECLEND, SECBORROW or MARGINLEND. The transaction is rejected. | Choose a type from the list. |
| `LEG-START` | ERROR | `Start date` | Start date missing or not a date. The transaction is rejected. | Enter the start date. |
| `LEG-MAT` | ERROR | `Maturity date` | Maturity date not a date. The transaction is rejected. | Enter a date, or leave it blank for an open transaction. |
| `LEG-MAT-ORDER` | ERROR | `Maturity date` | Maturity date before the start date. The transaction is rejected. | Correct the dates. |
| `LEG-SIDE` | ERROR | `Side` | Side not LENT or RECEIVED. The transaction is rejected. | Choose LENT or RECEIVED. |
| `LEG-MV` | ERROR | `Market value` | Market value not a number above 0. The transaction is rejected. | Enter the market value. |
| `LEG-CCY` | ERROR | `Currency` | The currency of a leg is not in the FX table. The transaction is rejected. | Add the currency to the FX table, or correct it. |
| `LEG-ERROR-VALUE` | ERROR | the columns | Cells of the leg hold a worksheet error value. The transaction is rejected. | Correct the cells Field names. |
| `LEG-ASSET` | ERROR | `Asset type` | Asset type not CASH, DEBT, EQUITY, GOLD, FUND or OTHER. The transaction is rejected. | Choose a type from the list. |
| `LEG-ISSUE` | ERROR | `Issue ID` | A non-cash leg has no issue ID. The transaction is rejected. | Enter the ISIN or other issue ID. |
| `LEG-ISSUER` | ERROR | `Issuer type` | Issuer type not SOV, INST, CORP or SEC. The transaction is rejected. | Choose a type from the list. |
| `LEG-CQS` | ERROR | `Issue CQS` | Issue CQS not blank or a whole number from 1 to 6. The transaction is rejected. | Enter the CQS, or leave it blank for unrated. |
| `LEG-SECMAT` | ERROR | `Security maturity date` | Security maturity date missing or not a date for a debt security. The transaction is rejected. | Enter the maturity date of the security. |
| `LEG-SECMAT-PAST` | ERROR | `Security maturity date` | The security matured on or before the reporting date. The transaction is rejected. | Correct the date, or remove the leg. |
| `LEG-LISTING` | ERROR | `Equity listing` | Equity listing not MAIN, LISTED or OTHER. The transaction is rejected. | Choose a listing from the list. |
| `LEG-FUNDH-NUMBER` | ERROR | `Fund haircut H10` | Fund haircut not a number. The transaction is rejected. | Enter the look-through haircut of the fund. |
| `LEG-FUNDH-RANGE` | ERROR | `Fund haircut H10` | Fund haircut outside 0 to 1. The transaction is rejected. | Enter a haircut from 0 to 1. |
| `LEG-INST-UNRATED` | INFO | `Issue CQS` | Unrated institution debt treated as CQS 2-3: the conditions of CRR Art. 197(4) are assumed met. | Check that the conditions hold, or enter the CQS. |
| `LEG-NONELIG-LENT` | INFO |  | A security lent is not eligible collateral: it takes the haircut NonEligibleHaircut. | Nothing; check the asset data if unexpected. |
| `LEG-NONELIG-RECEIVED` | WARNING |  | A security received is not eligible collateral: it is not recognised. | Check the asset data; the exposure is not reduced by it. |
| `LEG-TX-NS` | ERROR | `NettingSetID` | A further leg names another netting set than the first leg of its transaction. The transaction is rejected. | Use one netting set per transaction. |
| `LEG-TX-TYPE` | ERROR | `Transaction type` | A further leg names another transaction type than the first leg. The transaction is rejected. | Use one type per transaction. |
| `LEG-TX-DATES` | ERROR |  | A further leg has another start or maturity date than the first leg. The transaction is rejected. | Use the same dates on every leg. |
| `TX-SIDES` | ERROR | `Side` | A transaction has no leg LENT or no leg RECEIVED. It is rejected. | Enter both sides. |
| `TX-CCY-LENT` | ERROR | `Currency` | Without an eligible master netting agreement, the legs lent of a transaction are in more than one currency. It is rejected. | Split the transaction, or check the MNA flag. |
| `TX-TYPE-SIDES` | WARNING | `Transaction type` | The type does not match the sides (for example SECLEND without a security lent). | Check the type or the sides. |
| `TX-MATURED` | WARNING | `Maturity date` | Maturity before the reporting date; the transaction is still calculated. | Remove matured transactions, or check the dates. |

### Bank files

| Code | Severity | Field | Meaning | What to do |
| --- | --- | --- | --- | --- |
| `BANK-LOAD` | INFO |  | A bank file was loaded on a bank sheet; the message says how many rows. | Nothing. |
| `BANK-ROW` | WARNING | the column at fault | A row of a bank file was not loaded; the message gives the reason. | Correct the file and load it again. |
