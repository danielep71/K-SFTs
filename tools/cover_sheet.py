"""Write the Cover sheet of the workbook template, and check it (#423, #428).

The Cover is the first sheet of src/workbook/SFT_Template.xlsx and the one
the template opens on. It holds no input of the calculation and no figure of
its own:

* a notice in row 2 (workbook name Cover_Notice) says that macros are
  disabled; with macros enabled the workbook hides its row when it opens and
  shows it again for every save, so that a reader who opens a saved file
  without macros sees it (M_Main.OpenOnCover, CoverNoticeBeforeSave,
  CoverNoticeAfterSave);
* a text block on the left: the version label from VERSION, the title, the
  subtitle and the regulatory basis;
* the key facts, formulas only, so that they hold with macros disabled: the
  reporting date, currency and regime of Params, and the state of the last
  run, E* and the VALID netting sets, read from the names Home and the
  Dashboard already use (workbook name Cover_Status);
* three internal links (Home, Dashboard, README), which work without macros;
* two unlocked cells for the entity and the classification printed on the
  cover (Cover_Entity, Cover_Classification), blank in the template. They are
  on the Cover, not on Params, because the values of Params are part of the
  input fingerprint of the run: a name typed there would show the results as
  out of date;
* a mosaic of filled cells on the right, taken cell by cell from the owner's
  cover design and kept in tools/cover-mosaic.txt (#428): wide blocks in a
  slate-blue palette, fading from white on the left, the full height of the
  page. The grid is the design's too: columns of 11 px, rows of 13 px.

The Cover carries no navigation bar (tools/navigation_bar.py lists it in the
bar's Start section of every other sheet) and prints on one landscape page,
without header or footer.

``build_template.py`` calls ``write``; ``problems`` checks the committed
template and is part of the ``sheet-layout`` gate (check_sheet_layout.py).
"""

from __future__ import annotations

import re
import zipfile
from collections.abc import Callable
from pathlib import Path
from typing import Any
from xml.etree import ElementTree

TEMPLATE = "src/workbook/SFT_Template.xlsx"
VERSION_FILE = "VERSION"
MOSAIC_FILE = "tools/cover-mosaic.txt"
SHEET = "Cover"

# ------------------------------------------------------------------ design ----
NAVY = "#1F3864"                 # the tab colour of the cover role
INK, LINK, GREY, LIGHT_GREY, RULE = "#01305C", "#164FA1", "#595959", "#7F7F7F", "#BFBFBF"
NOTICE_TEXT, NOTICE_FILL = "#9C5700", "#FFEB9C"   # not FFF2CC, the fill of an input cell

# Rows and columns are numbered as Excel shows them, from 1 (column C is 3).
MARGIN_PX, GRID_PX = 26, 11      # columns A and B; every grid column
GRID_COLUMNS = 191               # C to GK
FIRST = 3                        # column C
DEFAULT_ROW = 9.75               # points: 13 px
LAST_ROW = 87
LAST_COLUMN = FIRST + GRID_COLUMNS - 1
TEXT_LAST = 50                   # AX: the last column of the text block, before the mosaic
CAPTION_LAST = 15                # O: the captions of the key facts
VALUE_FIRST = 16                 # P: the values of the key facts
LINK_LAST = 20                   # T: the links
FIELD_FIRST, FIELD_LAST = 11, 40  # K to AN: the entity and the classification
MOSAIC_LEFT, MOSAIC_RIGHT = 52, 192  # AZ to GJ, as the design has it
MOSAIC_TOP, MOSAIC_BOTTOM = 1, 86

# Each key fact, link and field takes two rows, so that every row keeps the design's 13 px and the mosaic its
# proportions; the title, the subtitle and the basis take the design's taller rows.
NOTICE_ROW = 2
LABEL_ROW = 15                   # rows 15 and 16
TITLE_ROW, SUBTITLE_ROW, BASIS_ROW = 18, 21, 24
STATUS_ROW = 27                  # rows 27 to 38
LINK_ROW = 41                    # rows 41 to 46
FIELD_ROW = 49                   # rows 49 to 52
SPAN = 2

NOTICE = ("Macros are disabled: the workbook can be read and every link works; the commands of the K-SFTs tab "
          "need macros enabled.")
TITLE = "K-SFTs"
SUBTITLE = "Exposure value E* of securities financing transactions"
BASIS = "EU CRR, Financial Collateral Comprehensive Method (Art. 220, 223-224, 226-227)"
# The date and time of the last run or validation, from the run line of Results; blank for none.
STAMP = ('IF(LEFT(Results_RunInfo,9)="Last run ",MID(Results_RunInfo,10,19),'
         'IF(LEFT(Results_RunInfo,16)="Last validation ",MID(Results_RunInfo,17,19),""))')
STATUS = (  # label, formula, number format (None: General)
    ("Reporting date", 'IF(ISNUMBER(AsOfDate),AsOfDate,"Not set")', "yyyy-mm-dd"),
    ("Reporting currency", 'IF(ReportingCcy="","Not set",ReportingCcy)', None),
    ("Regime", 'IF(Regime="","Not set",Regime)', None),
    ("Last run", f'IF(Home_State="NOT RUN","No run yet",Home_State&IF({STAMP}="",""," at "&{STAMP}))', None),
    ("E* of the VALID netting sets", 'IF(Home_State="COMPLETED",Dashboard_EStar,"-")', "#,##0"),
    ("VALID netting sets", 'IF(Home_State="COMPLETED",Dashboard_Valid&" of "&Dashboard_NettingSets,"-")', None),
)
LINKS = (("Start here: Home", "Home"), ("Dashboard", "Dashboard"), ("README", "README"))
FIELDS = (
    ("Entity", "Cover_Entity",
     "The entity the workbook is prepared for, shown and printed on the cover. Leave it blank for none."),
    ("Classification", "Cover_Classification",
     "The classification shown and printed on the cover, such as Internal or Confidential. Leave it blank for "
     "none."),
)
NAME_NOTICE = "Cover_Notice"
NAME_STATUS = "Cover_Status"
NAMES = (NAME_NOTICE, NAME_STATUS) + tuple(name for _, name, _ in FIELDS)

MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


# ------------------------------------------------------------------ mosaic ----
def mosaic(root: Path) -> dict[tuple[int, int], str]:
    """The colour (RRGGBB) of every filled cell of the design's mosaic, by (row, column), from MOSAIC_FILE."""
    cells: dict[tuple[int, int], str] = {}
    for number, line in enumerate((root / MOSAIC_FILE).read_text(encoding="utf-8").splitlines(), 1):
        if not line or line.startswith("#"):
            continue
        row_text, *runs = line.split(" ")
        row = int(row_text)
        for run in runs:
            found = re.fullmatch(r"(\d+):([0-9A-F]{6})(?:\*(\d+))?", run)
            if found is None:
                raise ValueError(f"{MOSAIC_FILE}:{number}: not a run: {run!r}")
            column, colour, count = int(found.group(1)), found.group(2), int(found.group(3) or 1)
            for offset in range(count):
                cells[(row, column + offset)] = colour
    return cells


def heights() -> dict[int, float]:
    """The height in points of every row of the Cover that is not DEFAULT_ROW."""
    return {NOTICE_ROW: 18.0, TITLE_ROW: 36.0, SUBTITLE_ROW: 24.0, BASIS_ROW: 15.0}


# ------------------------------------------------------------------- write ----
def version(root: Path) -> str:
    return (root / VERSION_FILE).read_text(encoding="utf-8").strip()


def write(wb: Any, ws: Any, fmt: Callable[..., Any], root: Path, cached: dict[str, object]) -> int:
    """Write the Cover on the xlsxwriter worksheet `ws` of `wb`, from the checkout `root` (its VERSION and the
    mosaic); `fmt` makes a cell format in the template's font, `cached` maps a key fact's label to the value
    Excel shows for the template. Return the number of shades of the mosaic."""
    ws.set_tab_color(NAVY)
    ws.hide_gridlines(2)
    ws.hide_row_col_headers()
    ws.set_default_row(DEFAULT_ROW)
    ws.set_column_pixels(0, 1, MARGIN_PX)
    ws.set_column_pixels(FIRST - 1, LAST_COLUMN - 1, GRID_PX)
    ws.set_column(LAST_COLUMN, 16383, None, None, {"hidden": True})
    for row, height in heights().items():
        ws.set_row(row - 1, height)

    def put(row: int, column: int, text: str, style: Any) -> None:
        ws.write_string(row - 1, column - 1, text, style)

    def block(row: int, first: int, last: int, style: Any) -> None:
        """Merge the two rows of an item from column `first` to `last`, its text written after."""
        ws.merge_range(row - 1, first - 1, row + SPAN - 2, last - 1, "", style)

    # The macro notice: a band across the grid, over the mosaic's row, hidden by the workbook's code when macros
    # run.
    band = fmt(bg_color=NOTICE_FILL)
    for column in range(FIRST + 1, LAST_COLUMN + 1):
        ws.write_blank(NOTICE_ROW - 1, column - 1, None, band)
    put(NOTICE_ROW, FIRST, "\u26a0  " + NOTICE, fmt(font_size=9, bold=True, font_color=NOTICE_TEXT,
                                                     bg_color=NOTICE_FILL, valign="vcenter"))

    # The text block, in the design's colours and sizes.
    label = fmt(font_size=9, bold=True, font_color=LINK, valign="bottom")
    block(LABEL_ROW, FIRST, TEXT_LAST, label)
    put(LABEL_ROW, FIRST, "K-SFTs   \u00b7   VERSION %s" % version(root), label)
    put(TITLE_ROW, FIRST, TITLE, fmt(font_size=27, bold=True, font_color=INK, valign="bottom"))
    put(SUBTITLE_ROW, FIRST, SUBTITLE, fmt(font_size=16, font_color=INK, valign="bottom"))
    put(BASIS_ROW, FIRST, BASIS, fmt(font_size=10, font_color=GREY, valign="bottom"))

    # The key facts: formulas, with the values Excel shows for the template cached.
    caption_style = fmt(font_size=9, font_color=LIGHT_GREY, valign="vcenter")
    for index, (caption, formula, number) in enumerate(STATUS):
        row = STATUS_ROW + SPAN * index
        block(row, FIRST, CAPTION_LAST, caption_style)
        put(row, FIRST, caption, caption_style)
        style = fmt(font_size=10, bold=True, font_color=INK, align="left", valign="vcenter",
                    num_format=number or "General")
        block(row, VALUE_FIRST, TEXT_LAST, style)
        ws.write_formula(row - 1, VALUE_FIRST - 1, "=" + formula, style, cached[caption])

    # The links: internal hyperlinks, which work without macros.
    link = fmt(font_size=10, bold=True, font_color=LINK, valign="vcenter")
    for index, (caption, target) in enumerate(LINKS):
        row = LINK_ROW + SPAN * index
        block(row, FIRST, LINK_LAST, link)
        ws.write_url(row - 1, FIRST - 1, f"internal:'{target}'!A1", link, caption + "   \u203a", f"Go to {target}")

    # The entity and the classification: two unlocked cells with an input message, blank in the template.
    field_label = fmt(font_size=8, font_color=LIGHT_GREY, valign="bottom")
    field = fmt(font_size=9, bold=True, font_color=INK, align="left", valign="bottom", bottom=1, bottom_color=RULE,
                locked=False)
    for index, (caption, name, prompt) in enumerate(FIELDS):
        row = FIELD_ROW + SPAN * index
        block(row, FIRST, FIELD_FIRST - 1, field_label)
        put(row, FIRST, caption, field_label)
        block(row, FIELD_FIRST, FIELD_LAST, field)
        ws.data_validation(row - 1, FIELD_FIRST - 1, row - 1, FIELD_FIRST - 1,
                           {"validate": "any", "input_title": caption, "input_message": prompt})
        wb.define_name(name, f"='{SHEET}'!${column_letter(FIELD_FIRST)}${row}:"
                             f"${column_letter(FIELD_LAST)}${row + SPAN - 1}")

    # The mosaic of the design, but in the row of the notice, whose band covers it.
    cells = {position: colour for position, colour in mosaic(root).items() if position[0] != NOTICE_ROW}
    shades = {colour: fmt(bg_color="#" + colour) for colour in sorted(set(cells.values()))}
    for (row, column), colour in sorted(cells.items()):
        ws.write_blank(row - 1, column - 1, None, shades[colour])

    # Names, printing and protection.
    wb.define_name(NAME_NOTICE, f"='{SHEET}'!${column_letter(FIRST)}${NOTICE_ROW}")
    wb.define_name(NAME_STATUS, f"='{SHEET}'!${column_letter(VALUE_FIRST)}${STATUS_ROW}:"
                                f"${column_letter(TEXT_LAST)}${STATUS_ROW + SPAN * len(STATUS) - 1}")
    ws.set_landscape()
    ws.set_paper(9)
    ws.fit_to_pages(1, 1)
    ws.print_area(0, 0, LAST_ROW - 1, LAST_COLUMN - 1)
    ws.center_horizontally()
    ws.center_vertically()
    ws.set_margins(0.25, 0.25, 0.25, 0.25)
    return len(shades)


def pixels(width: float) -> int:
    """The width in pixels of a column of the given stored width, at the template's 7-pixel character."""
    return int(round(width * 7))


def column_letter(number: int) -> str:
    letters = ""
    while number:
        number, rest = divmod(number - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


# ------------------------------------------------------------------- check ----
def cell_number(reference: str) -> tuple[int, int]:
    """(row, column) of an A1 reference, from 1."""
    match = re.fullmatch(r"([A-Z]+)(\d+)", reference)
    if match is None:
        raise ValueError(f"not a cell: {reference}")
    column = 0
    for letter in match.group(1):
        column = column * 26 + ord(letter) - 64
    return int(match.group(2)), column


class Cover:
    """The committed template's Cover, read as XML: its cells, unlocked cells, fills, links and the workbook's
    names."""

    def __init__(self, root: Path):
        with zipfile.ZipFile(root / TEMPLATE) as package:
            self.workbook = ElementTree.fromstring(package.read("xl/workbook.xml"))
            self.sheets = [(item.attrib["name"], item.attrib[RID]) for item in self.workbook.iter(MAIN + "sheet")]
            rels = ElementTree.fromstring(package.read("xl/_rels/workbook.xml.rels"))
            targets = {item.attrib["Id"]: item.attrib["Target"] for item in rels.iter(REL + "Relationship")}
            self.part = "xl/" + targets[self.sheets[0][1]].lstrip("/").removeprefix("xl/") if self.sheets else ""
            sheet = ElementTree.fromstring(package.read(self.part)) if self.part else ElementTree.Element("x")
            strings = ["".join(text.text or "" for text in item.iter(MAIN + "t"))
                       for item in ElementTree.fromstring(package.read("xl/sharedStrings.xml")).iter(MAIN + "si")]
            styles = ElementTree.fromstring(package.read("xl/styles.xml"))
            formats, fill_list = styles.find(MAIN + "cellXfs"), styles.find(MAIN + "fills")
            assert formats is not None and fill_list is not None
            solid = [next((colour.attrib.get("rgb", "")[-6:] for pattern in fill.iter(MAIN + "patternFill")
                           if pattern.attrib.get("patternType") == "solid"
                           for colour in pattern.iter(MAIN + "fgColor")), "")
                     for fill in fill_list.iter(MAIN + "fill")]
            colours = [solid[int(item.attrib.get("fillId", "0"))] for item in formats.iter(MAIN + "xf")]
            unlocked = [any(protection.attrib.get("locked", "1") == "0" for protection in item.iter(MAIN + "protection"))
                        for item in formats.iter(MAIN + "xf")]
            rels_part = self.part.replace("worksheets/", "worksheets/_rels/") + ".rels"
            self.drawing = rels_part in package.namelist() and "drawing" in package.read(rels_part).decode()
        self.cells: dict[tuple[int, int], tuple[str, str]] = {}  # (row, column): (text or formula, kind)
        self.unlocked: set[tuple[int, int]] = set()
        self.fills: dict[tuple[int, int], str] = {}  # (row, column): RRGGBB of a solid fill
        for cell in sheet.iter(MAIN + "c"):
            position = cell_number(cell.attrib["r"])
            if colours[int(cell.attrib.get("s", "0"))]:
                self.fills[position] = colours[int(cell.attrib.get("s", "0"))].upper()
            if unlocked[int(cell.attrib.get("s", "0"))]:
                self.unlocked.add(position)
            formula, value = cell.find(MAIN + "f"), cell.find(MAIN + "v")
            if formula is not None:
                self.cells[position] = (formula.text or "", "formula")
            elif value is not None:
                kind = "text" if cell.attrib.get("t") == "s" else "value"
                self.cells[position] = (strings[int(value.text or "0")] if kind == "text" else value.text or "", kind)
        self.links = {link.attrib.get("ref"): link.attrib.get("location", "") for link in sheet.iter(MAIN + "hyperlink")}
        self.names = {item.attrib["name"]: item.text or "" for item in self.workbook.iter(MAIN + "definedName")
                      if "localSheetId" not in item.attrib}


def expected_texts(release: str) -> dict[tuple[int, int], str]:
    """The text of every text cell of the Cover, by (row, column)."""
    texts = {(NOTICE_ROW, FIRST): "\u26a0  " + NOTICE, (LABEL_ROW, FIRST): "K-SFTs   \u00b7   VERSION %s" % release,
             (TITLE_ROW, FIRST): TITLE, (SUBTITLE_ROW, FIRST): SUBTITLE, (BASIS_ROW, FIRST): BASIS}
    texts.update({(STATUS_ROW + SPAN * i, FIRST): caption for i, (caption, _, _) in enumerate(STATUS)})
    texts.update({(LINK_ROW + SPAN * i, FIRST): caption + "   \u203a" for i, (caption, _) in enumerate(LINKS)})
    texts.update({(FIELD_ROW + SPAN * i, FIRST): caption for i, (caption, _, _) in enumerate(FIELDS)})
    return texts


def content_problems(cover: Cover, release: str) -> list[str]:
    """The texts, the formulas of the key facts, and nothing else in a cell."""
    found = []
    texts = expected_texts(release)
    for (row, column), text in texts.items():
        if cover.cells.get((row, column)) != (text, "text"):
            found.append(f"{SHEET}!{column_letter(column)}{row}: must read {text!r}")
    for index, (caption, formula, _) in enumerate(STATUS):
        row = STATUS_ROW + SPAN * index
        if cover.cells.get((row, VALUE_FIRST)) != (formula, "formula"):
            found.append(f"{SHEET}!{column_letter(VALUE_FIRST)}{row}: the {caption} must be the formula {formula}")
    known = set(texts) | {(STATUS_ROW + SPAN * i, VALUE_FIRST) for i in range(len(STATUS))}
    for (row, column), (text, kind) in sorted(cover.cells.items()):
        if (row, column) not in known:
            found.append(f"{SHEET}!{column_letter(column)}{row}: holds {kind} {text!r}, which the Cover does not have")
    return found


def lock_problems(cover: Cover) -> list[str]:
    """Only the entity and the classification are unlocked, and all of their cells are."""
    fields = {(row, column) for row in range(FIELD_ROW, FIELD_ROW + SPAN * len(FIELDS))
              for column in range(FIELD_FIRST, FIELD_LAST + 1)}
    return ([f"{SHEET}!{column_letter(column)}{row}: unlocked; only the entity and the classification are"
             for row, column in sorted(cover.unlocked - fields)]
            + [f"{SHEET}!{column_letter(column)}{row}: locked; the entity and the classification are unlocked"
               for row, column in sorted(fields - cover.unlocked)])


def mosaic_problems(cover: Cover, root: Path) -> list[str]:
    """The fills of the Cover outside the notice are the design's mosaic, cell by cell, and nothing else."""
    expected = {position: colour for position, colour in mosaic(root).items() if position[0] != NOTICE_ROW}
    actual = {position: colour for position, colour in cover.fills.items() if position[0] != NOTICE_ROW}
    wrong = sorted(position for position in set(expected) | set(actual)
                   if expected.get(position) != actual.get(position))
    found = [f"{SHEET}!{column_letter(column)}{row}: filled {actual.get((row, column)) or 'with nothing'}, the "
             f"mosaic of {MOSAIC_FILE} has {expected.get((row, column)) or 'no fill'}" for row, column in wrong[:10]]
    if len(wrong) > 10:
        found.append(f"{SHEET}: {len(wrong) - 10} more cells differ from the mosaic of {MOSAIC_FILE}")
    return found


def reference_problems(cover: Cover) -> list[str]:
    """The links open sheets of the template; the workbook names exist and those of the Cover refer to it."""
    found = []
    sheets = [name for name, _ in cover.sheets]
    for index, (_, target) in enumerate(LINKS):
        reference = f"{column_letter(FIRST)}{LINK_ROW + SPAN * index}"
        if cover.links.get(reference) != f"'{target}'!A1" or target not in sheets:
            found.append(f"{SHEET}!{reference}: must link to {target}!A1, a sheet of the template")
    for name in NAMES:
        if not re.match(rf"'?{SHEET}'?!", cover.names.get(name, "")):
            found.append(f"{TEMPLATE}: the workbook name {name} must refer to the {SHEET}")
    formulas = re.sub(r'"[^"]*"', "", " ".join(formula for _, formula, _ in STATUS))  # without the texts
    for name in sorted(set(re.findall(r"\b([A-Za-z][A-Za-z_]*)\b(?!\()", formulas))):
        if name not in cover.names:
            found.append(f"{TEMPLATE}: the key facts read the workbook name {name}, which is missing")
    return found


def problems(root: Path) -> list[str]:
    """What the committed template's Cover lacks, against this module: first sheet and the one the template
    opens on, without a drawing; the version label of VERSION, the notice and the other texts; the key facts as
    formulas of existing names; the links to sheets of the template; only the two fields unlocked; the mosaic of
    MOSAIC_FILE; the names."""
    cover = Cover(root)
    if not cover.sheets or cover.sheets[0][0] != SHEET:
        return [f"{TEMPLATE}: {SHEET} must be the first sheet"]
    found = []
    view = cover.workbook.find(f"{MAIN}bookViews/{MAIN}workbookView")
    if view is not None and view.attrib.get("activeTab", "0") != "0":
        found.append(f"{TEMPLATE}: the template must open on {SHEET}")
    if cover.drawing:
        found.append(f"{SHEET}: carries a drawing; the Cover has no navigation bar and no button")
    return (found + content_problems(cover, version(root)) + lock_problems(cover) + mosaic_problems(cover, root)
            + reference_problems(cover))
