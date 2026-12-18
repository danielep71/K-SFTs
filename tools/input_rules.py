"""The input rules of the template (#372): what the input sheets shade, and which columns are validated.

tools/build_template.py writes these rules into src/workbook/SFT_Template.xlsx;
tools/check_input_rules.py checks that the template holds them and no others;
tools/run_scenarios.py evaluates them after every workbook scenario and compares them with Checks.

A shading rule is a conditional format, by formula, on one input column. It repeats a rule
the engine already applies when it reads the inputs (src/core/CORE_Engine.bas) and cites the
Checks message of that rule, so that a wrong value shows where it is typed or pasted, before a
run. It shades no value that the engine accepts. A repeated ID is shaded where the engine
rejects it: a leg ID and a code of a Params table on the rows after the first, a netting-set
ID on every row (the engine withholds the first netting set and does not read the others). A
Params table is read down to its first blank code, so a code below it is not shaded.

The formulas are written for the first row of their column, with {r} for that row: every
column reference is absolute and every row reference relative, so that the same text, with
another row, gives the formula of any cell of the column.

Excel does not open a workbook whose conditional format refers to another sheet or holds an
array constant. A table of another sheet is therefore reached through a workbook name
(RANGE_NAMES), and no formula holds a {...} constant.
"""

from __future__ import annotations

from dataclasses import dataclass

NS_ROWS = 200  # input rows of NettingSets
TX_ROWS = 5000  # input rows of Transactions
FX_ROWS = 40  # rows of the FX table on Params: the listed currencies and spare rows below them
SHADE = {"bg_color": "#FFC7CE", "font_color": "#9C0006"}  # light red fill, dark red text

# The parameters of Params, each validated with a rule and an error message
PARAMETERS = ("AsOfDate", "ReportingCcy", "Regime", "DaysPerYear", "HaircutBaseBD", "HoldingRepoBD",
              "HoldingCapitalMarketBD", "HoldingLargeBD", "FXHaircut", "NonEligibleHaircut", "NetWeight",
              "GrossWeight", "IssueCountThreshold", "CapitalRatio")

# The parameters with a regulatory value, which their error message gives
REGULATORY_PARAMETERS = ("HaircutBaseBD", "HoldingRepoBD", "HoldingCapitalMarketBD", "HoldingLargeBD", "FXHaircut",
                         "NonEligibleHaircut", "NetWeight", "GrossWeight", "IssueCountThreshold", "CapitalRatio")
FORMULA_LIMIT = 255  # characters of a formula of a conditional format or a data validation, as Excel's dialogs take

# Workbook names of the tables a rule reads on another sheet
FX_CODES = "FX_Codes"  # the currency codes of the FX table, Params
NETTING_SET_IDS = "NettingSet_IDs"  # the netting-set IDs, NettingSets

TX_TYPES = ("REPO", "REVREPO", "SECLEND", "SECBORROW", "MARGINLEND")
SIDES = ("LENT", "RECEIVED")
ASSETS = ("CASH", "DEBT", "EQUITY", "GOLD", "FUND", "OTHER")
ISSUERS = ("SOV", "INST", "CORP", "SEC")


@dataclass(frozen=True)
class Rows:
    """The data rows of a table, as sheet row numbers."""

    first: int
    last: int


@dataclass(frozen=True)
class Geometry:
    """Where the tables of the input sheets are."""

    netting_sets: Rows
    transactions: Rows
    haircuts: Rows
    risk_weights: Rows
    fx: Rows


@dataclass(frozen=True)
class Rule:
    """A shading rule: the column it shades, its formula, and the Checks message it matches."""

    id: str
    sheet: str
    column: str
    rows: Rows
    formula: str  # without the leading "=", with {r} for the row
    message: str  # a part of the Checks message, unique to the rule on its sheet
    duplicate: bool = False  # shades every row of a repeated ID; the engine reports it on one of them

    @property
    def cells(self) -> str:
        return f"{self.column}{self.rows.first}:{self.column}{self.rows.last}"

    def at(self, row: int) -> str:
        """The formula of the cell of the column on row."""
        return self.formula.replace("{r}", str(row))


@dataclass(frozen=True)
class Validated:
    """An input column and the validation it needs: a rule with an error message, or an input message only."""

    sheet: str
    column: str
    label: str
    rows: Rows
    rule: bool


# ---------------------------------------------------------------------------
# Formula pieces: the engine trims every text and compares codes without case, as "=" does
# ---------------------------------------------------------------------------

def cell(column: str) -> str:
    return f"${column}{{r}}"


def text(ref: str) -> str:
    """The text the engine reads (CORE_Util.SafeStr): trimmed, and blank for a worksheet error value."""
    return f'IFERROR(TRIM({ref}),"")'


def filled(ref: str) -> str:
    """Not blank as the engine reads it: some text once trimmed, or a number."""
    return f"LEN({text(ref)})>0"


def blank(ref: str) -> str:
    return f"LEN({text(ref)})=0"


def one_of(ref: str, codes: tuple[str, ...]) -> str:
    """A code of the list, in upper case as the engine compares it (UTxt): found whole between the bars
    of "|CODE|CODE|", which needs no array and treats no character as a wildcard. A bar in the value is
    made a tilde first, so that LENT|RECEIVED is not found as two codes of the list."""
    listed = "|" + "|".join(codes) + "|"
    return f'ISNUMBER(FIND("|"&SUBSTITUTE(UPPER({text(ref)}),"|","~")&"|","{listed}"))'


def count(area: str, ref: str) -> str:
    """How many cells of area hold the value of ref, as the engine reads both, without case."""
    return f"SUMPRODUCT(--({text(area)}={text(ref)}))"


def earlier(column: str, rows: Rows) -> str:
    """The cells of column from the first row of the table down to the row of the formula."""
    return f"${column}${rows.first}:${column}{{r}}"


def ends_table(ref: str) -> str:
    """A code cell where the engine stops reading a Params table: blank, but not an error value, which it
    reads and reports (the loops of LoadFXTable, LoadHaircutTable and LoadRiskWeightTable)."""
    return f'LEN(IFERROR(TRIM({ref}),"#"))=0'


def read_down_to(column: str, rows: Rows) -> str:
    """A code the engine reads: the table does not end between its first row and this one."""
    return f"SUMPRODUCT(--({ends_table(earlier(column, rows))}))=0"


def read_count(table: str, ref: str) -> str:
    """How many codes of table, in the part the engine reads, are the value of ref: those above the first
    row where the table ends (the row past the table when it does not end)."""
    # A blank ref is found in no table: every blank code is at or below the row where the table ends.
    # Only an error value above it reads as blank too, and that stops the run before any leg is read.
    stop = f'MIN((LEN(IFERROR(TRIM({table}),"#"))>0)*999+ROW({table}))'  # not ends_table, within 255
    return f"SUMPRODUCT(({text(table)}={text(ref)})*(ROW({table})<{stop}))"


def repeated(column: str, rows: Rows) -> str:
    """A code of a Params table already listed above, in the part the engine reads."""
    return (f"AND({filled(cell(column))},{read_down_to(column, rows)},"
            f"{count(earlier(column, rows), cell(column))}>1)")


def row_has_data(first: str, last: str) -> str:
    """The engine reads a row when one of its input columns is not blank (CORE_Util.RowHasData)."""
    return f"SUMPRODUCT(--(LEN({text(f'${first}{{r}}:${last}{{r}}')})>0))>0"


def above_zero(ref: str) -> str:
    """A number above 0, or a text of one (CORE_Util.IsNum). A logical value, which VBA reads as -1, is not:
    TRIM makes it the text TRUE or FALSE, which is no number."""
    return f"IFERROR(--TRIM({ref})>0,FALSE)"


def is_date(ref: str) -> str:
    """A date as CORE_Util.ToSerial reads it, or close to it: a number above 0 or a text Excel reads as a date.

    ToSerial takes a number above 0 or a text yyyy-mm-dd of a calendar date, which Excel also
    reads as a date in every locale; a text Excel reads as a date in another form, which the
    engine refuses, is not shaded. A formula of a conditional format is kept within 255
    characters, so the text is not parsed here.
    """
    return above_zero(ref)


def is_cqs(ref: str) -> str:
    """A whole number from 1 to 6, a number or a numeric text, as the engine tests it (Number = Int(Number),
    1 to 6); a logical value is not, as in above_zero."""
    return f"IFERROR(AND(MOD(--TRIM({ref}),1)=0,ABS(--TRIM({ref})-3.5)<=2.5),FALSE)"


def area(sheet: str | None, column: str, rows: Rows) -> str:
    prefix = f"'{sheet}'!" if sheet else ""
    return f"{prefix}${column}${rows.first}:${column}${rows.last}"


def range_names(g: Geometry) -> dict[str, str]:
    """The workbook names the rules read another sheet through, with what each refers to."""
    return {FX_CODES: area("Params", "C", g.fx), NETTING_SET_IDS: area("NettingSets", "C", g.netting_sets)}


def rules(g: Geometry) -> list[Rule]:
    """Every shading rule of the input sheets, in the order the template lists them."""
    ns, tx = g.netting_sets, g.transactions
    fx_codes = FX_CODES
    ns_data = row_has_data("C", "P")  # NS_NCOLS columns, C to P
    tx_data = row_has_data("C", "R")  # TX_NCOLS columns but the comment, C to R
    debt = f'{text(cell("J"))}="DEBT"'
    found: list[Rule] = [
        # NettingSets (CORE_Engine.LoadNettingSets, ReadNettingSet)
        Rule("ns-duplicate", "NettingSets", "C", ns,
             f"AND({filled(cell('C'))},{count(area(None, 'C', ns), cell('C'))}>1)",
             "Netting-set ID also entered on row", duplicate=True),
        Rule("ns-settlement-currency", "NettingSets", "F", ns,
             f"AND({filled(cell('F'))},{read_count(fx_codes, cell('F'))}=0)", "Settlement currency"),
        Rule("ns-cqs", "NettingSets", "H", ns,
             f"AND({ns_data},{filled(cell('H'))},NOT({is_cqs(cell('H'))}))",
             "Counterparty CQS must be blank or a whole number from 1 to 6"),
        # Transactions (CORE_Engine.ReadLeg, ReadLegAsset)
        Rule("tx-duplicate", "Transactions", "C", tx,
             f"AND({filled(cell('C'))},{count(earlier('C', tx), cell('C'))}>1)", "Leg ID entered twice"),
        Rule("tx-netting-set", "Transactions", "E", tx,
             f"AND({tx_data},OR({blank(cell('E'))},{count(NETTING_SET_IDS, cell('E'))}=0))",
             "not on NettingSets"),
        Rule("tx-type", "Transactions", "F", tx, f"AND({tx_data},NOT({one_of(cell('F'), TX_TYPES)}))",
             "is not REPO, REVREPO, SECLEND, SECBORROW or MARGINLEND"),
        Rule("tx-start", "Transactions", "G", tx, f"AND({tx_data},NOT({is_date(cell('G'))}))",
             "Start date missing or not a date"),
        Rule("tx-maturity", "Transactions", "H", tx,
             f"AND({tx_data},{filled(cell('H'))},NOT({is_date(cell('H'))}))", "Maturity date not a date"),
        Rule("tx-side", "Transactions", "I", tx, f"AND({tx_data},NOT({one_of(cell('I'), SIDES)}))",
             "Side must be LENT or RECEIVED"),
        Rule("tx-asset", "Transactions", "J", tx, f"AND({tx_data},NOT({one_of(cell('J'), ASSETS)}))",
             "is not CASH, DEBT, EQUITY, GOLD, FUND or OTHER"),
        Rule("tx-issuer", "Transactions", "L", tx, f"AND({tx_data},{debt},NOT({one_of(cell('L'), ISSUERS)}))",
             "Issuer type must be SOV, INST, CORP or SEC"),
        Rule("tx-cqs", "Transactions", "M", tx,
             f"AND({tx_data},{debt},{filled(cell('M'))},NOT({is_cqs(cell('M'))}))",
             "Issue CQS must be blank or a whole number from 1 to 6"),
        Rule("tx-security-maturity", "Transactions", "N", tx,
             f"AND({tx_data},{debt},NOT({is_date(cell('N'))}))", "Security maturity date missing or not a date"),
        Rule("tx-market-value", "Transactions", "Q", tx, f"AND({tx_data},NOT({above_zero(cell('Q'))}))",
             "Market value must be a number above 0"),
        Rule("tx-currency", "Transactions", "R", tx,
             f"AND({tx_data},{read_count(fx_codes, cell('R'))}=0)", "not in the FX table"),
        # Params (CORE_Engine.LoadHaircutTable, LoadRiskWeightTable, LoadFXTable)
        Rule("hc-duplicate", "Params", "C", g.haircuts, repeated("C", g.haircuts), "Haircut key listed twice"),
        Rule("rw-duplicate", "Params", "C", g.risk_weights, repeated("C", g.risk_weights),
             "Risk-weight key listed twice"),
        Rule("fx-duplicate", "Params", "C", g.fx, repeated("C", g.fx), "Currency listed twice in the FX table"),
        Rule("fx-code", "Params", "C", g.fx,
             f"AND({filled(cell('C'))},{read_down_to('C', g.fx)},LEN({text(cell('C'))})<>3)",
             "FX currency must be a 3-letter code"),
    ]
    return found


def validated(g: Geometry) -> list[Validated]:
    """Every input column the engine reads, and whether its validation needs a rule and an error message.

    A column with a closed list or a numeric or date domain needs a rule; an ID or a free text
    an input message only. The parameters of Params are listed by PARAMETERS.
    """
    ns, tx = g.netting_sets, g.transactions
    columns = [
        ("NettingSets", ns, [("C", "NettingSetID", True), ("D", "Counterparty", False),
                             ("E", "Master netting agreement", True), ("F", "Settlement currency", True),
                             ("G", "Counterparty class", True), ("H", "Counterparty CQS", True),
                             ("I", "SCRA grade", True), ("J", "Remargin frequency", True),
                             ("K", "Large or illiquid", True), ("L", "Margin disputes", True),
                             ("M", "Holding period override", True), ("N", "0% haircut conditions", True),
                             ("O", "Risk weight override", True), ("P", "Regime override", True)]),
        ("Transactions", tx, [("C", "LegID", True), ("D", "TransactionID", False), ("E", "NettingSetID", False),
                              ("F", "Transaction type", True), ("G", "Start date", True),
                              ("H", "Maturity date", True), ("I", "Side", True), ("J", "Asset type", True),
                              ("K", "Issue ID", False), ("L", "Issuer type", True), ("M", "Issue CQS", True),
                              ("N", "Security maturity date", True), ("O", "Equity listing", True),
                              ("P", "Fund haircut H10", True), ("Q", "Market value", True), ("R", "Currency", True),
                              ("S", "Comment", False)]),
        ("Params", g.haircuts, [("C", "Haircut key", True), ("H", "Haircut H10", True), ("I", "Regimes", True)]),
        ("Params", g.risk_weights, [("C", "Risk-weight key", True), ("F", "Risk weight", True),
                                    ("G", "Regimes", True)]),
        ("Params", g.fx, [("C", "FX currency", True), ("E", "FX rate", True)]),
    ]
    return [Validated(sheet, column, label, rows, rule)
            for sheet, rows, entries in columns for column, label, rule in entries]
