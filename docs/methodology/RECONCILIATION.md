# 🔁 Reconciliation with a bank's figures

The workbook compares figures supplied from outside (a bank's file, another
implementation) with its own, one figure at a time: per netting set against
**Results** and per transaction against **LegCalc** and **Positions**
([#365](https://github.com/danielep71/K-SFTs/issues/365)). The comparison is
in `src/core/CORE_Reconcile.bas`, which touches no sheet; the reading and
writing of the sheets is in `src/workbook/M_Reconcile.bas`.

> [!IMPORTANT]
> A bank's figure is a **reference, not a validation**. Agreement shows that
> two implementations give the same number on the same inputs, not that
> either is right; a MATCH is not evidence for a rule of
> [TEST_CASES.md](TEST_CASES.md) and promotes no rule to validated.

<a id="sheets"></a>

## 🗂️ Sheets

| Sheet | Holds |
| --- | --- |
| **BankNettingSets** | The bank's figures per netting set, with the amount scale and the two tolerances above the table |
| **BankTransactions** | The bank's figures per transaction, with its own scale and tolerances |
| **Reconciliation** | One row per figure compared, or per netting set that cannot be compared, with its result class |
| **TransactionReconciliation** | The same per transaction |
| **ReconSummary** | Formulas only: the count of each class, the largest differences and the classes by figure, for the rows the filter of each reconciliation sheet shows |

The bank sheets are inputs: the run never writes them. Their figures are
typed, pasted, or loaded from a CSV, text or Excel file with **Import file**
([BANK_FILES.md](BANK_FILES.md)); **Clear bank figures** empties them. The reconciliation
sheets are outputs: **Run SFT** empties them and writes them again after a
completed run; **Validate inputs**, **Clear outputs** and a run that stops
empty them and say why in the line above the table.

<a id="figures"></a>

## 🔢 Figures compared

| Bank sheet | Figures | Calculator side |
| --- | --- | --- |
| BankNettingSets | Sum E (lent), Sum C (received), Net exposure, Gross exposure, N (issues), 0.4 x net, 0.6 x gross / sqrt(N), FX term, E\* (EAD) | The row of the netting set on Results |
| BankTransactions | Lent / posted (E), Received / held (C) | The sums of the legs of the transaction that LegCalc marks OK |
| BankTransactions | E x (1 + H), C x (1 - H - Hfx), E\* (transaction) | The TRANSACTION row of Positions |

A bank column may be left blank: a blank figure is **not compared**, never
read as zero. A bank row needs its ID; a transaction row may also give its
NettingSetID, which must then equal the calculator's.

<a id="rule"></a>

## 📏 Rule

- Items are matched by ID, ignoring letter case and surrounding spaces.
- Bank amounts are multiplied by the **amount scale** of their sheet (1 for
  units, 1000 for thousands). N, a count, is never scaled.
- For each figure:

  ```text
  difference          = |calculator - bank|
  relative difference = (calculator - bank) / |bank|, with its sign;
                        blank when the bank figure is 0
  MATCH               : difference <= absolute tolerance, or
                        |relative difference| <= relative tolerance
  ```

- N is compared with the relative tolerance only: an absolute tolerance in
  currency units means nothing for a count.
- The scale must be a number greater than 0 and the tolerances numbers of 0
  or more; otherwise the sheet is not reconciled and the line above its
  table says which setting is wrong. The defaults are 1, 1 and 1%.

<a id="classes"></a>

## 🏷️ Result classes

Each bank row is classified in this order; the first class that applies is
its result.

| Order | Class | When |
| --- | --- | --- |
| 1 | `INVALID INPUT` | The row has data but no ID |
| 2 | `DUPLICATE` | The ID is on more than one bank row: none of its rows is compared |
| 3 | `MISSING IN CALCULATOR` | The calculator has no item with this ID |
| 4 | `INVALID INPUT` | The NettingSetID of a transaction row differs from the calculator's |
| 5 | `EXCLUDED` | Every leg of the transaction is excluded on LegCalc, or its netting set is not on Results |
| 6 | `WITHHELD` | The netting set is not VALID on Results, so it has no figures |

A row that passes all six gets one result per figure entered:

| Class | When |
| --- | --- |
| `INVALID INPUT` | The figure is not a number (the other figures of the row are still compared) |
| `NOT APPLICABLE` | The calculator has no such figure: the netting terms of a netting set without a master netting agreement, the haircut figures and E\* of a transaction netted under one |
| `MATCH` | Within a tolerance |
| `DIFFERENCE` | Outside both tolerances |

A row with an ID and no figure is `INVALID INPUT`. Last, every calculator
item that no bank row names is `NOT IN BANK FILE`, listed only when the bank
sheet has rows.

The line above each reconciliation table counts every class, with the scale
and tolerances used; the message after **Run SFT** repeats the figures
compared, MATCH and DIFFERENCE.

<a id="margin"></a>

## 💶 Margin balance

The template has no margin table. A net margin balance of a netting set is
entered as a **cash leg of an existing transaction** of that netting set:
posted margin as `LENT` (it adds to E), received margin as `RECEIVED` (it
adds to C), in the currency of the cash. Under a master netting agreement
the netting-set figures are the same whichever transaction holds the leg;
without one, the leg changes the E\* of the transaction that holds it, which
is what the bank's transaction figures must then show.

<a id="settings"></a>

## ⚙️ Settings

The scale and the two tolerances sit on each bank sheet, above its table
(names `BankNS_Scale`, `BankNS_AbsTol`, `BankNS_RelTol`, `BankTX_Scale`,
`BankTX_AbsTol`, `BankTX_RelTol`), not on Params as #365 proposed: Params
holds the regulatory parameter set, and keeping the settings next to the
figures they apply to leaves every Params name and cell where it was.

<a id="tests"></a>

## 🧪 Tests

The `recon-` scenarios of `tests/scenarios/workbook.json` cover each class,
both tolerances, the scale, the count, the margin legs, a moved bank column,
refused settings, a stopped run and the ReconSummary formulas
(`python tools/run_scenarios.py`, LibreOffice). They are not an Excel run.
