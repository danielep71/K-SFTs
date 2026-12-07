# 📥 Bank files

A bank's figures reach **BankNettingSets** and **BankTransactions** typed,
pasted, or loaded from a file with the **Import file** button of the sheet or
the **Bank figures** menu of the Ribbon
([#366](https://github.com/danielep71/K-SFTs/issues/366)). This page is the
contract of that file: what is read, what is refused, and what the load
writes. The reading and checking is `src/core/CORE_BankFile.bas`, which
touches no sheet; the load itself is `LoadBankFile` in
`src/workbook/M_Reconcile.bas`. What happens to the figures afterwards is
[RECONCILIATION.md](RECONCILIATION.md).

> [!IMPORTANT]
> Loading a file checks its form, not its figures. A loaded figure is
> compared at the next **Run SFT** like a typed one, and a comparison is a
> reference, not a validation
> ([RECONCILIATION.md](RECONCILIATION.md)).

<a id="files"></a>

## 📄 Files read

| Kind | Extensions | Read |
| --- | --- | --- |
| Delimited text | `.csv`, `.txt` | The whole file, at most 50 MB |
| Workbook | `.xlsx`, `.xlsm`, `.xls` | The used range of its first sheet, as values; the workbook is opened read-only, with its macros disabled and its links not updated, and closed without saving. Excel only |

Any other extension is refused without the file being opened.

**Text encoding.** A file that starts with the UTF-8 byte order mark, or whose
bytes are all valid UTF-8, is read as UTF-8; any other file as Windows-1252
(the Western European code page of Excel's own CSV export). Line ends may be
CRLF, LF or CR.

**Delimiter.** Chosen on the header line, outside quotes: the semicolon if the
line holds one, else the comma, else the tab. A field may be enclosed in double
quotes, and then hold the delimiter, a line break, or a quote written twice
(`""`).

<a id="headers"></a>

## 🏷️ Headers

The first line that is not blank is the header. Each header names one column of
the sheet, by the sheet's own header or by an alias. Headers are compared in
lower case with only their letters and digits, so `Sum E (lent)`, `SUM_E_LENT`
and `sum e lent` are one header. The columns may come in any order, and any
column but the ID may be left out.

| Sheet | Column | Aliases |
| --- | --- | --- |
| BankNettingSets | NettingSetID | `netting_set_id`, `ns_id` |
| | Sum E (lent) | `sum_e` |
| | Sum C (received) | `sum_c` |
| | Net exposure | `net_exposure`, `net` |
| | Gross exposure | `gross_exposure`, `gross` |
| | N (issues) | `n`, `issues` |
| | 0.4 x net | `net_term` |
| | 0.6 x gross / sqrt(N) | `gross_term` |
| | FX term | `fx_term` |
| | E\* (EAD) | `e_star`, `ead` |
| | Comment | `comment` |
| BankTransactions | TransactionID | `transaction_id`, `tx_id` |
| | NettingSetID | `netting_set_id`, `ns_id` |
| | Lent / posted (E) | `e`, `lent` |
| | Received / held (C) | `c`, `received` |
| | E x (1 + H) | `e_adjusted` |
| | C x (1 - H - Hfx) | `c_adjusted` |
| | E\* (transaction) | `e_star` |
| | Comment | `comment` |

The aliases are `BN_FILE_ALIASES` and `BT_FILE_ALIASES` in
`src/core/CORE_Config.bas`.

<a id="values"></a>

## 🔢 Values

| Column | A value is |
| --- | --- |
| The IDs, Comment | Text, trimmed. Text that starts with `=` is not loaded, so that no formula reaches the workbook |
| Every figure | A number: an optional sign, digits, and at most one decimal separator, a point or a comma. No thousands separator, currency sign, percent sign or exponent. In a workbook, a number cell is taken as it is |
| Any | Blank: left blank on the sheet. A blank figure is not compared, never read as zero |

The figures are loaded as the file gives them: the amount scale and the
tolerances above the table are not changed, and the scale applies at the run as
for a typed figure.

<a id="refused"></a>

## ⛔ Refused files

Nothing is loaded, and the sheet is left as it was, when:

- the file cannot be read, does not exist, is larger than 50 MB, or has another
  extension;
- the file is a workbook, and a workbook of the same name is open in Excel
  (it would be closed by the load);
- the file is empty, or holds a header and no row;
- a header names no column of the sheet, or two headers name the same column;
- the header has no ID column (NettingSetID, TransactionID);
- a column has values but no header;
- its rows would not fit below the header of the sheet.

A bank sheet whose table has been moved, or whose headers have been changed,
refuses the load too: the file is not read.

<a id="rejected"></a>

## ⚠️ Rejected rows

A row of an accepted file is not loaded when:

- it has no ID;
- a figure is not a number;
- a text value starts with `=`.
- a cell of a workbook holds an error value, such as `#N/A` or `#VALUE!`.

Each rejected row is listed on **Checks** as a WARNING, with the file, its line
and its column in Reference. A blank row is skipped and not counted. A row
repeating an ID is loaded: the reconciliation classes both rows DUPLICATE.

<a id="load"></a>

## 🔁 What a load writes

In this order, once the file has passed every check above:

1. When the sheet already holds figures, the user is asked before they are
   replaced; a No changes nothing.
2. The bank table is emptied, its filter cleared, and the rows loaded are
   written from the first row. The ID and comment columns of those rows are
   formatted as text first, beyond the rows the template formats too, so that
   an ID such as `00123` stays `00123`.
3. The cell above the table records the time, the file's name and the count of
   rows read, loaded and rejected. Only the name of the file is written to the
   workbook, never its folder.
4. The reconciliation sheet of the bank sheet (Reconciliation or
   TransactionReconciliation) is emptied: it compared other figures. Press
   **Run SFT** to compare the new ones.
5. One INFO row, and one WARNING row per rejected row, are added to **Checks**.

**Clear bank figures** empties the table, the load cell and the reconciliation
sheet after a confirmation, and keeps the amount scale and the tolerances.

<a id="tests"></a>

## 🧪 Tests

The `bank-file-*` scenarios of
[`tests/scenarios/workbook.json`](../../tests/scenarios/workbook.json) load
the synthetic files of [`tests/bankfiles/`](../../tests/bankfiles/) and check
the result line of each load, Checks after it, the rows on the bank sheet and
the reconciliation of the next run: the delimiters, the decimal comma, the
encodings, the byte order mark, blank lines before the header, more rows than
the template formats, every refusal above, the rejected rows, a
second load replacing the first, and Clear bank figures. They run in
LibreOffice (`python tools/run_scenarios.py`), which is not Excel; workbook
files, their error values and the file dialog are Excel only, and the Excel
run of the release covers them.
