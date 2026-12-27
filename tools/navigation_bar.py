"""Draw the sheet navigation bar into the workbook template, or check it (#341).

Every sheet of src/workbook/SFT_Template.xlsx but the Cover (NO_BAR) carries a
vertical bar of linked shapes in column A, listing every sheet in the sections
of SECTIONS:

* column A is 18 wide and filled with the colour of the brand band, column B is
  a 2-wide gutter, so no table, header or input cell moves (build_template.py
  writes both; this tool checks them);
* the first two sections (Start and Inputs) form a top block anchored in row 1,
  within the frozen rows, so it never scrolls; the last frozen row is raised
  only as far as that block needs. A sheet that freezes more rows takes more
  whole sections into the top block, in order, so that no section is split by
  the freeze line;
* the other sections form a second block anchored on the first row below the
  frozen rows; it scrolls with the rows and holds one section at least;
* columns A and B are frozen on every sheet, so the bar stays in view when the
  sheet scrolls horizontally;
* each button carries an internal hyperlink to its sheet, so the bar works
  with macros disabled; the current sheet is highlighted and not linked; the
  shapes are not printed;
* a small triangle in B1 hides or shows the bar, column A and all its shapes,
  on every sheet at once: ◀ while the bar is shown, ▶ while it is hidden, in
  the same place. Both run M_Main.ToggleNavigationBar.

The package is edited as XML after xlsxwriter has written it, so every other
part of the template is kept byte for byte. ``build_template.py`` calls
``draw``; ``python tools/navigation_bar.py`` checks the committed template.
"""

from __future__ import annotations

import argparse
import math
import posixpath
import re
import sys
import zipfile
from collections.abc import Callable, Iterator
from pathlib import Path
from xml.sax.saxutils import escape

TEMPLATE = "src/workbook/SFT_Template.xlsx"
MAIN_MODULE = "src/workbook/M_Main.bas"  # names the groups and the triangles for the VBA

# The sections of the bar, in tab order. The sheets of the template, in order, must be exactly these.
SECTIONS: list[tuple[str, list[str]]] = [
    ("Start", ["Cover", "Home"]),
    ("Inputs", ["Params", "NettingSets", "Transactions"]),
    ("Outputs", ["Dashboard", "Results", "Positions", "LegCalc", "Checks"]),
    ("Reconciliation", ["BankNettingSets", "Reconciliation", "BankTransactions", "TransactionReconciliation",
                        "ReconSummary"]),
    ("Tests", ["TestCatalogue", "FormulaTest"]),
    ("Reference", ["Basel_vs_CRR", "README"]),
]
# The sheets listed in the bar that carry none: the Cover, a front page (tools/cover_sheet.py, #423).
NO_BAR = {"Cover"}
# A sheet name too long for its button is shown shortened; the tooltip keeps the sheet's title.
LABELS = {"TransactionReconciliation": "TransactionRecon"}

# ------------------------------------------------------------------ design ----
NAV_COL_WIDTH = 18               # characters, as build_template.py writes column A
GUTTER_WIDTH = 2                 # characters, column B
PX = 9525                        # EMU per pixel at 96 dpi
BAR_X = 6                        # left margin of the bar inside column A, px
BAR_W = 118                      # bar width, px
PAD_TOP = 6
PAD_BOTTOM = 3
HEAD_H = 17
BTN_H = 21
BTN_GAP = 2
SECTION_GAP = 7
STRIP_W = 3
TOP_ROWS = 3                     # rows frozen at least on every sheet
FROZEN_COLS = 2                  # columns frozen on every sheet: the bar and the triangle's gutter
NAV_COL_PX = 131                 # column A in pixels, for the triangles' position on the sheet

FONT = "Aptos"
HEAD_COLOR = "FFC000"            # gold of the brand text
BTN_FILL = "262626"
BTN_TEXT = "D9D9D9"
CUR_FILL = "265A99"              # title band blue
CUR_TEXT = "FFFFFF"
CUR_STRIP = "FFC000"
DARK_STRIP = "8FAADC"            # used when a tab colour would vanish on the button

GROUP_TOP = "NavBarTop"
GROUP_REST = "NavBar"
TOGGLE_HIDE = "NavBarHide"       # ◀ in B1, shown while the bar is shown
TOGGLE_SHOW = "NavBarShow"       # ▶ in B1, in the same place, shown while the bar is hidden
TOGGLE_MACRO = "[0]!ToggleNavigationBar"
TOGGLE_W = 9
TOGGLE_X = 5                     # from the left of column B, px
TOGGLE_H = 12
TOGGLE_COLOR = BTN_TEXT
TITLE_ROWS = (1, 2)              # the title lines: the brand and the sheet's title
TITLE_COLUMN = "C"               # where they sit, right of the frozen margin

NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_DRAWING = NS_R + "/drawing"
REL_HYPERLINK = NS_R + "/hyperlink"
EMPTY_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
              '</Relationships>')
ANCHOR = re.compile(r"<xdr:(oneCellAnchor|absoluteAnchor|twoCellAnchor)>(?:(?!</xdr:\1>).)*?</xdr:\1>", re.S)
RELATIONSHIP = re.compile(r"<Relationship\b[^>]*/>")
Block = list[tuple[str, list[tuple[str, str]]]]


def need(pattern: str, text: str, flags: int = 0) -> re.Match[str]:
    """re.search that fails with the pattern named, instead of returning None."""
    found = re.search(pattern, text, flags)
    if found is None:
        raise ValueError(f"not found: {pattern}")
    return found


def unescape(text: str) -> str:
    return (text.replace("&apos;", "'").replace("&quot;", '"').replace("&lt;", "<")
            .replace("&gt;", ">").replace("&amp;", "&"))


def menu_of(tips: dict[str, str]) -> Block:
    """SECTIONS with each sheet's tooltip: [(section title, [(sheet name, tooltip), ...]), ...]."""
    return [(title, [(sheet, tips.get(sheet, sheet)) for sheet in items]) for title, items in SECTIONS]


def blocks(menu: Block) -> tuple[Block, Block]:
    """The bar's two blocks: Start and Inputs in the frozen rows; the rest below, in order."""
    return menu[:2], menu[2:]


def fill(menu: Block, room: float) -> tuple[Block, Block]:
    """The blocks of a sheet whose frozen rows are `room` pixels high: Start and Inputs, then as many more
    whole sections as fit, in order; the second block keeps one section at least."""
    top, rest = blocks(menu)
    while len(rest) > 1 and visible_height(top + rest[:1]) <= room:
        top, rest = top + rest[:1], rest[1:]
    return top, rest


# --------------------------------------------------------------- package -----
class Package:
    def __init__(self, path: Path):
        with zipfile.ZipFile(path) as package:
            self.order = [info.filename for info in package.infolist()]
            self.entries = {name: package.read(name) for name in self.order}

    def text(self, name: str) -> str:
        return self.entries[name].decode("utf-8")

    def has(self, name: str) -> bool:
        return name in self.entries

    def put(self, name: str, text: str) -> None:
        if name not in self.entries:
            self.order.append(name)
        self.entries[name] = text.encode("utf-8")

    def write(self, path: Path) -> None:
        temporary = path.with_suffix(".tmp")
        with zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as output:
            for name in self.order:
                output.writestr(zipfile.ZipInfo(name, (1980, 1, 1, 0, 0, 0)), self.entries[name],
                                compress_type=zipfile.ZIP_DEFLATED)
        temporary.replace(path)


def relationships(xml: str) -> dict[str, tuple[str, str]]:
    found = {}
    for element in RELATIONSHIP.findall(xml):
        found[need(r'Id="([^"]+)"', element).group(1)] = (
            need(r'Type="([^"]+)"', element).group(1), need(r'Target="([^"]+)"', element).group(1))
    return found


def next_id(xml: str) -> str:
    numbers = [int(n) for n in re.findall(r'Id="rId(\d+)"', xml)]
    return "rId%d" % (max(numbers, default=0) + 1)


def rels_path(part: str) -> str:
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")


def sheets_of(package: Package) -> list[tuple[str, str]]:
    """The sheets and their parts, in tab order."""
    workbook = package.text("xl/workbook.xml")
    targets = relationships(package.text("xl/_rels/workbook.xml.rels"))
    found = []
    for element in re.findall(r"<sheet\b[^>]*/>", workbook):
        name = unescape(need(r'\bname="([^"]+)"', element).group(1))
        target = targets[need(r'\br:id="([^"]+)"', element).group(1)][1]
        found.append((name, target.lstrip("/") if target.startswith("/")
                      else posixpath.normpath(posixpath.join("xl", target))))
    return found


def drawing_of(package: Package, part: str) -> tuple[str, str] | None:
    """The drawing part of a sheet part, and the relationship that names it; None when it has none."""
    element = re.search(r'<drawing r:id="([^"]+)"/>', package.text(part))
    if not element or not package.has(rels_path(part)):
        return None
    target = relationships(package.text(rels_path(part)))[element.group(1)][1]
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target)), element.group(1)


# ---------------------------------------------------------------- drawing ----
def shape(shape_id: int, name: str, x: int, y: int, w: int, h: int, fill_colour: str | None, text: str = "",
          color: str = "", bold: bool = False, size: int = 900, link: str | None = None, tip: str = "",
          anchor: str = "ctr", inset: int = 0, spacing: int = 0) -> str:
    click = ""
    if link:
        click = '<a:hlinkClick xmlns:r="%s" r:id="%s" tooltip="%s"/>' % (NS_R, link, escape(tip, {'"': "&quot;"}))
    fill_xml = '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % fill_colour if fill_colour else "<a:noFill/>"
    body = ""
    if text:
        run = ('<a:rPr lang="en-GB" sz="%d" b="%d"%s><a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
               '<a:latin typeface="%s"/><a:cs typeface="%s"/></a:rPr>') % (
                   size, 1 if bold else 0, ' spc="%d"' % spacing if spacing else "", color, FONT, FONT)
        body = ('<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="none" lIns="%d" tIns="0" '
                'rIns="0" bIns="%d" rtlCol="0" anchor="%s"/><a:lstStyle/><a:p><a:pPr algn="l"/>'
                '<a:r>%s<a:t>%s</a:t></a:r></a:p></xdr:txBody>') % (
                    inset * PX, 2 * PX if anchor == "b" else 0, anchor, run, escape(text))
    return ('<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="%d" name="%s">%s</xdr:cNvPr>'
            '<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>%s<a:ln><a:noFill/></a:ln></xdr:spPr>%s</xdr:sp>') % (
                shape_id, name, click, x, y, w, h, fill_xml, body)


def block_height(block: Block) -> int:
    """The height of the group that draws the block, in pixels, as group() draws it."""
    height = PAD_TOP
    for index, (_, items) in enumerate(block):
        height += (SECTION_GAP if index else 0) + HEAD_H + len(items) * (BTN_H + BTN_GAP)
    return height - BTN_GAP + PAD_BOTTOM


def visible_height(block: Block) -> int:
    """The height down to the bottom of the block's last button: the padding below it is transparent and may
    cross the freeze line."""
    return block_height(block) - PAD_BOTTOM


def strip_colour(rgb: str) -> str:
    red, green, blue = (int(rgb[i:i + 2], 16) for i in (0, 2, 4))
    return DARK_STRIP if 0.2126 * red + 0.7152 * green + 0.0722 * blue < 70 else rgb


def group(name: str, block: Block, sheet: str, ids: Iterator[int], link_for: Callable[[str], str],
          colours: dict[str, str], row: int, y0: int) -> str:
    """One block of the bar, anchored at the top of `row` (0-based), whose top lies `y0` EMU down the sheet."""
    x0, children, y = BAR_X * PX, [], PAD_TOP
    for index, (title, items) in enumerate(block):
        if index:
            y += SECTION_GAP
        children.append(shape(next(ids), "Nav_Section_" + re.sub(r"\W", "", title.title()), x0, y0 + y * PX,
                              BAR_W * PX, HEAD_H * PX, None, title.upper(), HEAD_COLOR, True, 700,
                              anchor="b", inset=4, spacing=30))
        y += HEAD_H
        for target, tip in items:
            current = target == sheet
            link = None if current else link_for(target)
            children.append(shape(next(ids), "Nav_" + target, x0, y0 + y * PX, BAR_W * PX, BTN_H * PX,
                                  CUR_FILL if current else BTN_FILL, LABELS.get(target, target),
                                  CUR_TEXT if current else BTN_TEXT, current, 900, link, tip, inset=10))
            children.append(shape(next(ids), "Nav_" + target + "_Mark", x0, y0 + y * PX, STRIP_W * PX, BTN_H * PX,
                                  CUR_STRIP if current else strip_colour(colours.get(target, "1F3864"))))
            y += BTN_H + BTN_GAP
    height = (y - BTN_GAP + PAD_BOTTOM) * PX
    xml = ('<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="%d" name="%s" descr="Sheet navigation"/><xdr:cNvGrpSpPr/>'
           '</xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/>'
           '<a:chOff x="%d" y="%d"/><a:chExt cx="%d" cy="%d"/></a:xfrm></xdr:grpSpPr>%s</xdr:grpSp>') % (
               next(ids), name, x0, y0, BAR_W * PX, height, x0, y0, BAR_W * PX, height, "".join(children))
    return ('<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>%d</xdr:colOff><xdr:row>%d</xdr:row>'
            '<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="%d" cy="%d"/>%s'
            '<xdr:clientData fPrintsWithSheet="0"/></xdr:oneCellAnchor>') % (x0, row, BAR_W * PX, height, xml)


def toggle(shape_id: int, name: str, points_left: bool, row_px: int) -> str:
    """One triangle at the far left of B1, centred on row 1 of row_px pixels, running ToggleNavigationBar: the
    one that hides the bar when it is shown, the one that shows it when it is hidden."""
    x, y, hidden = TOGGLE_X, (row_px - TOGGLE_H) // 2, not points_left
    tip, base = (0, TOGGLE_W) if points_left else (TOGGLE_W, 0)
    path = ('<a:path w="%d" h="%d"><a:moveTo><a:pt x="%d" y="0"/></a:moveTo><a:lnTo><a:pt x="%d" y="%d"/></a:lnTo>'
            '<a:lnTo><a:pt x="%d" y="%d"/></a:lnTo><a:close/></a:path>') % (
                TOGGLE_W, TOGGLE_H, base, tip, TOGGLE_H // 2, base, TOGGLE_H)
    what = "Hide the navigation bar" if points_left else "Show the navigation bar"
    sp = ('<xdr:sp macro="%s" textlink=""><xdr:nvSpPr><xdr:cNvPr id="%d" name="%s" descr="%s"%s/><xdr:cNvSpPr/>'
          '</xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
          '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
          '<a:pathLst>%s</a:pathLst></a:custGeom><a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
          '<a:ln><a:noFill/></a:ln></xdr:spPr></xdr:sp>') % (
              TOGGLE_MACRO, shape_id, name, what, ' hidden="1"' if hidden else "",
              (NAV_COL_PX + x) * PX, y * PX, TOGGLE_W * PX, TOGGLE_H * PX, path, TOGGLE_COLOR)
    return ('<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>%d</xdr:colOff><xdr:row>0</xdr:row>'
            '<xdr:rowOff>%d</xdr:rowOff></xdr:from><xdr:ext cx="%d" cy="%d"/>%s'
            '<xdr:clientData fPrintsWithSheet="0"/></xdr:oneCellAnchor>') % (
                x * PX, y * PX, TOGGLE_W * PX, TOGGLE_H * PX, sp)


def strip_bar(drawing: str, drawing_rels: str) -> tuple[str, str]:
    """Remove the bar's anchors and the hyperlinks only they used, so that drawing twice changes nothing."""
    names = "|".join((GROUP_TOP, GROUP_REST, TOGGLE_HIDE, TOGGLE_SHOW))
    drawing = ANCHOR.sub(lambda m: "" if re.search(r'name="(%s)"' % names, m.group(0)) else m.group(0), drawing)
    used = set(re.findall(r'r:id="([^"]+)"', drawing))
    for element in RELATIONSHIP.findall(drawing_rels):
        rid = need(r'Id="([^"]+)"', element).group(1)
        if REL_HYPERLINK in element and rid not in used:
            drawing_rels = drawing_rels.replace(element, "")
    return drawing, drawing_rels


# ------------------------------------------------------------------ sheets ----
def raise_row(xml: str, row: int, points: float) -> str:
    """Make row `row` at least `points` high."""
    element = need(r'<row r="%d"[^>]*?/?>' % row, xml)
    text = element.group(0)
    height = re.search(r'\bht="([\d.]+)"', text)
    if height and float(height.group(1)) >= points:
        return xml
    value = ("%.2f" % points).rstrip("0").rstrip(".")
    if height:
        new = text.replace(height.group(0), 'ht="%s"' % value)
    else:
        new = re.sub(r"(/?>)$", ' ht="%s" customHeight="1"\\1' % value, text)
    if "customHeight" not in new:
        new = re.sub(r"(/?>)$", ' customHeight="1"\\1', new)
    return xml[:element.start()] + new + xml[element.end():]


def row_offset_points(xml: str, rows: int) -> float:
    """The height in points of the first `rows` rows."""
    default = float(need(r'defaultRowHeight="([\d.]+)"', xml).group(1))
    heights = {int(r): float(h) for r, h in re.findall(r'<row r="(\d+)"[^>]*?\bht="([\d.]+)"', xml)}
    hidden = {int(r) for r in re.findall(r'<row r="(\d+)"[^>]*?\bhidden="1"', xml)}
    return sum(heights.get(r, default) for r in range(1, rows + 1) if r not in hidden)


def first_visible_row(xml: str, after: int) -> int:
    hidden = {int(r) for r in re.findall(r'<row r="(\d+)"[^>]*?\bhidden="1"', xml)}
    row = after + 1
    while row in hidden:
        row += 1
    return row


def frozen_panes(xml: str) -> tuple[int, int]:
    """The frozen columns and rows of a sheet; the bar needs columns A and B and rows 1 to 3 at least."""
    pane = need(r"<pane\b[^>]*/>", xml).group(0)
    columns, rows = (int(float(m.group(1))) if (m := re.search(r'\b%s="([\d.]+)"' % key, pane)) else 0
                     for key in ("xSplit", "ySplit"))
    if columns < FROZEN_COLS or rows < TOP_ROWS:
        raise ValueError(f"{columns} columns and {rows} rows are frozen; the bar needs {FROZEN_COLS} and {TOP_ROWS}")
    return columns, rows


def draw_sheet(package: Package, name: str, part: str, menu: Block, colours: dict[str, str],
               top_points: float) -> str:
    """Draw the bar on one sheet; return what was done."""
    xml = package.text(part)
    _, frozen = frozen_panes(xml)
    xml = raise_row(xml, frozen, top_points - row_offset_points(xml, frozen - 1))
    rest_row = first_visible_row(xml, frozen)
    top, rest = fill(menu, row_offset_points(xml, frozen) * 4 / 3)
    found = drawing_of(package, part)
    if found is None:
        raise ValueError(f"{name}: no drawing; build_template.py draws the buttons before the bar")
    drawing_part, _ = found
    rels_part = rels_path(drawing_part)
    drawing = package.text(drawing_part)
    drawing_rels = package.text(rels_part) if package.has(rels_part) else EMPTY_RELS
    drawing, drawing_rels = strip_bar(drawing, drawing_rels)
    state = {"rels": drawing_rels}

    def link_for(target: str) -> str:
        rid = next_id(state["rels"])
        state["rels"] = state["rels"].replace("</Relationships>", '<Relationship Id="%s" Type="%s" '
                                              'Target="#\'%s\'!A1"/></Relationships>' % (
                                                  rid, REL_HYPERLINK, target.replace("'", "''")))
        return rid

    start = max([int(i) for i in re.findall(r'<xdr:cNvPr id="(\d+)"', drawing)], default=1) + 1
    ids = iter(range(start, start + 10000))
    rest_y = int(round(row_offset_points(xml, rest_row - 1) * 12700))
    row_px = int(round(row_offset_points(xml, 1) * 4 / 3))
    anchors = (group(GROUP_TOP, top, name, ids, link_for, colours, 0, 0)
               + group(GROUP_REST, rest, name, ids, link_for, colours, rest_row - 1, rest_y)
               + toggle(next(ids), TOGGLE_HIDE, True, row_px)
               + toggle(next(ids), TOGGLE_SHOW, False, row_px))
    drawing = drawing.replace("</xdr:wsDr>", anchors + "</xdr:wsDr>", 1)
    package.put(part, xml)
    package.put(drawing_part, drawing)
    package.put(rels_part, state["rels"])
    return "%-26s frozen rows %d, %d sections on top, second block from row %d" % (name, frozen, len(top), rest_row)


def draw(path: Path, tips: dict[str, str] | None = None) -> list[str]:
    """Draw the bar on every sheet of the template at `path`; `tips` maps a sheet to its tooltip."""
    package = Package(path)
    menu = menu_of(tips or {})
    sheets = sheets_of(package)
    listed = [sheet for _, items in SECTIONS for sheet in items]
    if listed != [name for name, _ in sheets]:
        raise ValueError(f"SECTIONS lists {listed}, the template's sheets are {[name for name, _ in sheets]}")
    top_points = math.ceil(visible_height(blocks(menu)[0]) * 0.75 * 4) / 4
    colours = {}
    for name, part in sheets:
        found = re.search(r'<tabColor rgb="FF([0-9A-F]{6})"', package.text(part))
        colours[name] = found.group(1) if found else "1F3864"
    report = [draw_sheet(package, name, part, menu, colours, top_points) for name, part in sheets
              if name not in NO_BAR]
    package.write(path)
    return report


# ------------------------------------------------------------------- check ----
def cell_text_free(xml: str, reference: str) -> bool:
    """True when the cell exists and holds no value."""
    element = re.search(r'<c r="%s"(?: [^>]*?)?(?:/>|>.*?</c>)' % reference, xml, re.S)
    return element is not None and "<v>" not in element.group(0)


def sheet_problems(package: Package, name: str, part: str) -> list[str]:
    found: list[str] = []
    sheet_xml = package.text(part)
    drawing_info = drawing_of(package, part)
    if drawing_info is None:
        return [f"{name}: no navigation bar"]
    drawing_part, _ = drawing_info
    drawing = package.text(drawing_part)
    links = relationships(package.text(rels_path(drawing_part))) if package.has(rels_path(drawing_part)) else {}
    for group_name in (GROUP_TOP, GROUP_REST, TOGGLE_HIDE, TOGGLE_SHOW):
        if drawing.count('name="%s"' % group_name) != 1:
            found.append(f"{name}: {group_name} missing or repeated")
    for toggle_name, hidden in ((TOGGLE_HIDE, False), (TOGGLE_SHOW, True)):
        anchor = next((m.group(0) for m in ANCHOR.finditer(drawing) if 'name="%s"' % toggle_name in m.group(0)), "")
        if anchor and ('macro="%s"' % TOGGLE_MACRO not in anchor
                       or "<xdr:col>1</xdr:col>" not in anchor or "<xdr:row>0</xdr:row>" not in anchor
                       or ('hidden="1"' in anchor) != hidden):
            found.append(f"{name}: {toggle_name} is not in B1, running {TOGGLE_MACRO}, "
                         f"{'hidden' if hidden else 'shown'}")
    for row in TITLE_ROWS:
        if not cell_text_free(sheet_xml, "B%d" % row) or not re.search(
                r'<c r="%s%d"[^>]*t="s"><v>' % (TITLE_COLUMN, row), sheet_xml):
            found.append(f"{name}: the title of row {row} is not in {TITLE_COLUMN}{row}")
    try:
        frozen_panes(sheet_xml)
    except ValueError as error:
        found.append(f"{name}: {error}")
    column_a = re.search(r'<col min="1" max="1" width="([\d.]+)"[^>]*style="\d+"', sheet_xml)
    if not column_a or int(float(column_a.group(1))) != NAV_COL_WIDTH:
        found.append(f"{name}: column A is not {NAV_COL_WIDTH} wide with the brand band's format")
    targets = [need(r"^#'(.*)'!A1$", links[rid][1]).group(1).replace("''", "'")
               for rid in re.findall(r'<a:hlinkClick [^>]*r:id="([^"]+)"', drawing)
               if rid in links and links[rid][0] == REL_HYPERLINK and links[rid][1].startswith("#")]
    expected = [sheet for _, items in SECTIONS for sheet in items if sheet != name]
    if targets != expected:
        found.append(f"{name}: the bar links {targets}, expected {expected}")
    if drawing.count('fill="%s"' % CUR_FILL) + drawing.count('val="%s"' % CUR_FILL) != 1:
        found.append(f"{name}: the current sheet is not marked exactly once")
    return found


def module_problems(root: Path) -> list[str]:
    """M_Main names the groups and the triangles as this tool draws them, and has the macro."""
    module = root / MAIN_MODULE
    if not module.is_file():
        return [f"{MAIN_MODULE} is missing"]
    text = module.read_bytes().decode("cp1252")
    found = []
    for constant, expected in (("NAV_GROUP_TOP", GROUP_TOP), ("NAV_GROUP_REST", GROUP_REST),
                               ("NAV_TOGGLE_HIDE", TOGGLE_HIDE), ("NAV_TOGGLE_SHOW", TOGGLE_SHOW)):
        match = re.search(r'Private Const %s\s+As String\s*=\s*"([^"]*)"' % constant, text)
        if not match or match.group(1) != expected:
            found.append(f'{MAIN_MODULE}: {constant} must be "{expected}", the name tools/navigation_bar.py draws')
    if not re.search(r"\nPublic Sub ToggleNavigationBar\(\)\r?\n", text):
        found.append(f"{MAIN_MODULE}: Public Sub ToggleNavigationBar() is missing; the triangles run it")
    return found


def problems(root: Path) -> list[str]:
    """Every sheet of the committed template but those of NO_BAR holds both blocks and both triangles, linking
    every other sheet."""
    package = Package(root / TEMPLATE)
    found = module_problems(root)
    sheets = sheets_of(package)
    listed = [sheet for _, items in SECTIONS for sheet in items]
    if listed != [name for name, _ in sheets]:
        found.append(f"{TEMPLATE}: the sheets are {[name for name, _ in sheets]}, SECTIONS lists {listed}")
        return found
    for name, part in sheets:
        if name in NO_BAR:
            if drawing_of(package, part) is not None:
                found.append(f"{name}: carries a drawing, but has no navigation bar")
            continue
        found += sheet_problems(package, name, part)
    return found


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    args = parser.parse_args()
    found = problems(args.root.resolve())
    for problem in found:
        print(problem, file=sys.stderr)
    if not found:
        print(f"{TEMPLATE}: every sheet but the Cover carries the navigation bar")
    return 1 if found else 0


if __name__ == "__main__":
    sys.exit(main())
