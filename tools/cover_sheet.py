"""Write the Cover sheet of the workbook template, and check it (#423).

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
* a mosaic of filled cells on the right, in shades of the navy of the
  template, darkening from left to right and fading out at its edges. It is
  drawn from a fixed seed, so it is the same at every build.

The Cover carries no navigation bar (tools/navigation_bar.py lists it in the
bar's Start section of every other sheet) and prints on one landscape page,
without header or footer.

``build_template.py`` calls ``write``; ``problems`` checks the committed
template and is part of the ``sheet-layout`` gate (check_sheet_layout.py).
"""

from __future__ import annotations

import random
import re
import zipfile
from collections.abc import Callable
from pathlib import Path
from typing import Any
from xml.etree import ElementTree

TEMPLATE = "src/workbook/SFT_Template.xlsx"
VERSION_FILE = "VERSION"
SHEET = "Cover"

# ------------------------------------------------------------------ design ----
NAVY, BLUE, GREY, LIGHT_GREY, RULE = "#1F3864", "#265A99", "#595959", "#7F7F7F", "#BFBFBF"
NOTICE_TEXT, NOTICE_FILL = "#9C5700", "#FFEB9C"   # not FFF2CC, the fill of an input cell
RAMP = ((0.0, "FFFFFF"), (0.30, "DCE4EF"), (0.55, "9DB2CF"), (0.75, "5F82B0"), (0.90, "265A99"), (1.0, "1F3864"))
LEVELS = 40                      # shades of the mosaic: each is one fill and one cell format
SEED = 423
TILES_ACROSS, TILES_DOWN = 17, 11

# Rows and columns are numbered as Excel shows them, from 1 (column C is 3).
MARGIN_WIDTH = 3                 # characters, as xlsxwriter takes them: columns A and B, 26 px
GRID_WIDTH = 1                   # every grid column: 12 px
MARGIN_PX, GRID_PX = 26, 12
GRID_COLUMNS = 118               # C to DP
FIRST = 3                        # column C
DEFAULT_ROW = 9.0                # points: about 12 px
LAST_ROW = 58
LAST_COLUMN = FIRST + GRID_COLUMNS - 1
TEXT_LAST = FIRST + 29           # AF: the last column of the text block
VALUE_FIRST = FIRST + 13         # P: the values of the key facts
FIELD_FIRST = FIRST + 6          # I: the entity and the classification
MOSAIC_LEFT = FIRST + 30         # AG
MOSAIC_RIGHT = FIRST + GRID_COLUMNS - 2
MOSAIC_TOP, MOSAIC_BOTTOM = 6, LAST_ROW - 4

NOTICE_ROW = 2
LABEL_ROW = 17
STATUS_ROW = 22
LINK_ROW = 29
FIELD_ROW = 33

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
def hex_rgb(colour: str) -> tuple[int, int, int]:
    return int(colour[0:2], 16), int(colour[2:4], 16), int(colour[4:6], 16)


def ramp(level: float) -> str:
    """The colour of a level from 0 (white) to 1 (navy), between the stops of RAMP."""
    for (low, low_colour), (high, high_colour) in zip(RAMP, RAMP[1:]):
        if level <= high:
            share = (level - low) / (high - low)
            a, b = hex_rgb(low_colour), hex_rgb(high_colour)
            return "".join("%02X" % round(a[i] + (b[i] - a[i]) * share) for i in range(3))
    return RAMP[-1][1]


def smooth(edge0: float, edge1: float, x: float) -> float:
    t = min(1.0, max(0.0, (x - edge0) / (edge1 - edge0)))
    return t * t * (3 - 2 * t)


def tiles() -> list[list[float]]:
    generator = random.Random(SEED)
    return [[generator.random() for _ in range(TILES_ACROSS)] for _ in range(TILES_DOWN)]


def level(u: float, v: float, grid: list[list[float]]) -> float:
    """The mosaic's level at a point of the unit square, rounded to one of LEVELS shades: tiles that darken to
    the right, fading out over the left 42% and at the other edges."""
    if not (0 <= u < 1 and 0 <= v < 1):
        return 0.0
    tile = grid[int(v * TILES_DOWN)][int(u * TILES_ACROSS)]
    value = min(1.0, max(0.0, 0.12 + 0.80 * u ** 1.15 + (tile - 0.5) * 0.38))
    fade = smooth(0.0, 0.42, u) * (1 - smooth(0.955, 1.0, u)) * smooth(0.0, 0.07, v) * (1 - smooth(0.93, 1.0, v))
    return float(round(value * fade * LEVELS) / LEVELS)


def heights() -> dict[int, float]:
    """The height of every row of the Cover, in points."""
    result = {row: DEFAULT_ROW for row in range(1, LAST_ROW + 1)}
    result.update({NOTICE_ROW: 21.0, LABEL_ROW: 15.0, LABEL_ROW + 1: 44.0, LABEL_ROW + 2: 21.0,
                   LABEL_ROW + 3: 16.0})
    result.update({STATUS_ROW + i: 16.0 for i in range(len(STATUS))})
    result.update({LINK_ROW + i: 17.0 for i in range(len(LINKS))})
    result.update({FIELD_ROW + i: 16.0 for i in range(len(FIELDS))})
    return result


def mosaic(taken: set[tuple[int, int]]) -> dict[tuple[int, int], str]:
    """The colour of every filled cell of the mosaic, by (row, column), leaving out the cells in `taken`; each
    cell is placed by its centre in pixels, so that taller text rows keep the tiles' proportions."""
    grid, rows = tiles(), heights()
    tops, y = {}, 0.0
    for row in range(1, LAST_ROW + 1):
        tops[row] = y
        y += rows[row] * 4 / 3
    top_px, bottom_px = tops[MOSAIC_TOP], tops[MOSAIC_BOTTOM]
    cells = {}
    for row in range(1, LAST_ROW + 1):
        v = (tops[row] + rows[row] * 2 / 3 - top_px) / (bottom_px - top_px)
        for column in range(MOSAIC_LEFT, MOSAIC_RIGHT + 1):
            u = (column - MOSAIC_LEFT + 0.5) / (MOSAIC_RIGHT - MOSAIC_LEFT + 1)
            shade = level(u, v, grid)
            if shade > 0 and (row, column) not in taken:
                cells[(row, column)] = ramp(shade)
    return cells


# ------------------------------------------------------------------- write ----
def version(root: Path) -> str:
    return (root / VERSION_FILE).read_text(encoding="utf-8").strip()


def write(wb: Any, ws: Any, fmt: Callable[..., Any], release: str, cached: dict[str, object]) -> int:
    """Write the Cover on the xlsxwriter worksheet `ws` of `wb`; `fmt` makes a cell format in the template's
    font, `cached` maps a key fact's label to the value Excel shows for the template. Return the number of
    shades of the mosaic."""
    ws.set_tab_color(NAVY)
    ws.hide_gridlines(2)
    ws.hide_row_col_headers()
    ws.set_default_row(DEFAULT_ROW)
    ws.set_column(0, 1, MARGIN_WIDTH)
    ws.set_column(FIRST - 1, LAST_COLUMN - 1, GRID_WIDTH)
    ws.set_column(LAST_COLUMN, 16383, None, None, {"hidden": True})
    for row, height in heights().items():
        if height != DEFAULT_ROW:
            ws.set_row(row - 1, height)

    def put(row: int, column: int, text: str, style: Any) -> None:
        ws.write_string(row - 1, column - 1, text, style)

    # The macro notice: a band across the grid, hidden by the workbook's code when macros run.
    band = fmt(bg_color=NOTICE_FILL)
    for column in range(FIRST + 1, LAST_COLUMN + 1):
        ws.write_blank(NOTICE_ROW - 1, column - 1, None, band)
    put(NOTICE_ROW, FIRST, "\u26a0  " + NOTICE, fmt(font_size=10, bold=True, font_color=NOTICE_TEXT,
                                                     bg_color=NOTICE_FILL))

    # The text block.
    put(LABEL_ROW, FIRST, "K-SFTs   \u00b7   VERSION %s" % release, fmt(font_size=9, bold=True, font_color=BLUE))
    put(LABEL_ROW + 1, FIRST, TITLE, fmt(font_size=32, bold=True, font_color=NAVY))
    put(LABEL_ROW + 2, FIRST, SUBTITLE, fmt(font_size=13, font_color=NAVY))
    put(LABEL_ROW + 3, FIRST, BASIS, fmt(font_size=10, font_color=GREY))

    # The key facts: formulas, with the values Excel shows for the template cached.
    label = fmt(font_size=9, font_color=LIGHT_GREY)
    for index, (caption, formula, number) in enumerate(STATUS):
        row = STATUS_ROW + index
        put(row, FIRST, caption, label)
        style = fmt(font_size=10, bold=True, font_color=NAVY, align="left", num_format=number or "General")
        ws.merge_range(row - 1, VALUE_FIRST - 1, row - 1, TEXT_LAST - 1, "", style)
        ws.write_formula(row - 1, VALUE_FIRST - 1, "=" + formula, style, cached[caption])

    # The links: internal hyperlinks, which work without macros.
    link = fmt(font_size=10, bold=True, font_color=BLUE)
    for index, (caption, target) in enumerate(LINKS):
        ws.write_url(LINK_ROW + index - 1, FIRST - 1, f"internal:'{target}'!A1", link, caption + "   \u203a",
                     f"Go to {target}")

    # The entity and the classification: two unlocked cells with an input message, blank in the template.
    field_label = fmt(font_size=8, font_color=LIGHT_GREY)
    field = fmt(font_size=9, bold=True, font_color=NAVY, align="left", bottom=1, bottom_color=RULE, locked=False)
    for index, (caption, name, prompt) in enumerate(FIELDS):
        row = FIELD_ROW + index
        put(row, FIRST, caption, field_label)
        ws.merge_range(row - 1, FIELD_FIRST - 1, row - 1, TEXT_LAST - 1, "", field)
        ws.data_validation(row - 1, FIELD_FIRST - 1, row - 1, FIELD_FIRST - 1,
                           {"validate": "any", "input_title": caption, "input_message": prompt})
        wb.define_name(name, f"='{SHEET}'!${column_letter(FIELD_FIRST)}${row}:${column_letter(TEXT_LAST)}${row}")

    # The mosaic, in the cells that hold nothing else.
    taken = {(row, column) for row in range(1, LAST_ROW + 1) for column in range(1, LAST_COLUMN + 1)
             if row == NOTICE_ROW}
    shades = {colour: fmt(bg_color="#" + colour) for colour in sorted(set(mosaic(taken).values()))}
    for (row, column), colour in mosaic(taken).items():
        ws.write_blank(row - 1, column - 1, None, shades[colour])

    # Names, printing and protection.
    wb.define_name(NAME_NOTICE, f"='{SHEET}'!${column_letter(FIRST)}${NOTICE_ROW}")
    wb.define_name(NAME_STATUS, f"='{SHEET}'!${column_letter(VALUE_FIRST)}${STATUS_ROW}:"
                                f"${column_letter(VALUE_FIRST)}${STATUS_ROW + len(STATUS) - 1}")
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
    """The committed template's Cover, read as XML: its cells, unlocked cells, links and the workbook's names."""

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
            formats = ElementTree.fromstring(package.read("xl/styles.xml")).find(MAIN + "cellXfs")
            assert formats is not None
            unlocked = [any(protection.attrib.get("locked", "1") == "0" for protection in item.iter(MAIN + "protection"))
                        for item in formats.iter(MAIN + "xf")]
            rels_part = self.part.replace("worksheets/", "worksheets/_rels/") + ".rels"
            self.drawing = rels_part in package.namelist() and "drawing" in package.read(rels_part).decode()
        self.cells: dict[tuple[int, int], tuple[str, str]] = {}  # (row, column): (text or formula, kind)
        self.unlocked: set[tuple[int, int]] = set()
        for cell in sheet.iter(MAIN + "c"):
            position = cell_number(cell.attrib["r"])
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
             (LABEL_ROW + 1, FIRST): TITLE, (LABEL_ROW + 2, FIRST): SUBTITLE, (LABEL_ROW + 3, FIRST): BASIS}
    texts.update({(STATUS_ROW + i, FIRST): caption for i, (caption, _, _) in enumerate(STATUS)})
    texts.update({(LINK_ROW + i, FIRST): caption + "   \u203a" for i, (caption, _) in enumerate(LINKS)})
    texts.update({(FIELD_ROW + i, FIRST): caption for i, (caption, _, _) in enumerate(FIELDS)})
    return texts


def content_problems(cover: Cover, release: str) -> list[str]:
    """The texts, the formulas of the key facts, and nothing else in a cell."""
    found = []
    texts = expected_texts(release)
    for (row, column), text in texts.items():
        if cover.cells.get((row, column)) != (text, "text"):
            found.append(f"{SHEET}!{column_letter(column)}{row}: must read {text!r}")
    for index, (caption, formula, _) in enumerate(STATUS):
        if cover.cells.get((STATUS_ROW + index, VALUE_FIRST)) != (formula, "formula"):
            found.append(f"{SHEET}!{column_letter(VALUE_FIRST)}{STATUS_ROW + index}: the {caption} must be the "
                         f"formula {formula}")
    known = set(texts) | {(STATUS_ROW + i, VALUE_FIRST) for i in range(len(STATUS))}
    for (row, column), (text, kind) in sorted(cover.cells.items()):
        if (row, column) not in known:
            found.append(f"{SHEET}!{column_letter(column)}{row}: holds {kind} {text!r}, which the Cover does not have")
    return found


def lock_problems(cover: Cover) -> list[str]:
    """Only the entity and the classification are unlocked, and all of their cells are."""
    fields = {(FIELD_ROW + i, column) for i in range(len(FIELDS)) for column in range(FIELD_FIRST, TEXT_LAST + 1)}
    return ([f"{SHEET}!{column_letter(column)}{row}: unlocked; only the entity and the classification are"
             for row, column in sorted(cover.unlocked - fields)]
            + [f"{SHEET}!{column_letter(column)}{row}: locked; the entity and the classification are unlocked"
               for row, column in sorted(fields - cover.unlocked)])


def reference_problems(cover: Cover) -> list[str]:
    """The links open sheets of the template; the workbook names exist and those of the Cover refer to it."""
    found = []
    sheets = [name for name, _ in cover.sheets]
    for index, (_, target) in enumerate(LINKS):
        reference = f"{column_letter(FIRST)}{LINK_ROW + index}"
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
    formulas of existing names; the links to sheets of the template; only the two fields unlocked; the names."""
    cover = Cover(root)
    if not cover.sheets or cover.sheets[0][0] != SHEET:
        return [f"{TEMPLATE}: {SHEET} must be the first sheet"]
    found = []
    view = cover.workbook.find(f"{MAIN}bookViews/{MAIN}workbookView")
    if view is not None and view.attrib.get("activeTab", "0") != "0":
        found.append(f"{TEMPLATE}: the template must open on {SHEET}")
    if cover.drawing:
        found.append(f"{SHEET}: carries a drawing; the Cover has no navigation bar and no button")
    return (found + content_problems(cover, version(root)) + lock_problems(cover) + reference_problems(cover))
