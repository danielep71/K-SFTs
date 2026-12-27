#!/usr/bin/env python3
"""Check the workbook template against its layout standard (#340).

tools/sheet-layout.json states the standard that
docs/LAYOUT.md explains; tools/build_template.py reads the sheet
order and the one-page sheets from it. This reads
src/workbook/SFT_Template.xlsx as XML and checks every sheet:

- the sheet order is that of the standard's groups, every sheet listed once;
- the tab color is that of the sheet's role; gridlines are off and the zoom
  is 100%;
- column A (the navigation bar) and column B (the gutter of its triangle)
  have their widths, and the panes are frozen below the banner or below the
  only table header, after columns A and B and at most two key columns;
- every non-empty cell of a header row is bold, white and of the role's
  header font size, on the role's header fill (an input override on its own
  fill), and no other row of the sheet looks like a header;
- the sheet prints landscape, one page wide, on one page for the summary
  sheets, from column C (without the navigation bar), repeating its rows
  down to its table header (or its banner) when it prints on several pages,
  with the standard's footer (file and sheet, page of the total, print date);
  and it is protected;
- every font of a cell format is the standard's font;
- every data validation has an input message, and one with a rule an error
  message too;
- the Cover, of the role "cover" (#423), is checked by its own rules instead
  of those of the banner, the bar, the header rows and the print area above:
  tab color, gridlines and headings off, zoom 100%, no frozen panes, columns
  A and B as margins, one landscape page from A1 without header or footer,
  protected; and its content against tools/cover_sheet.py (cover_sheet.problems).

Static: Excel is not run. Whether a sheet looks right in Excel is checked by
hand in the Excel run.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from xml.etree import ElementTree

import cover_sheet
import navigation_bar
from vba_lexer import Finding, report

ROOT = Path(__file__).resolve().parents[1]
STANDARD = "tools/sheet-layout.json"
TEMPLATE = "src/workbook/SFT_Template.xlsx"
MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
WHITE = "FFFFFF"
CELL = re.compile(r"^([A-Z]+)(\d+)$")


def load_standard(root: Path = ROOT) -> dict[str, Any]:
    data: dict[str, Any] = json.loads((root / STANDARD).read_text(encoding="utf-8"))
    return data


def sheets_of(standard: dict[str, Any]) -> list[dict[str, Any]]:
    """The sheets of the standard, in tab order."""
    return [sheet for group in standard["groups"] for sheet in group["sheets"]]


_STANDARD = load_standard()
SHEET_ORDER = [sheet["name"] for sheet in sheets_of(_STANDARD)]
ONE_PAGE = {sheet["name"] for sheet in sheets_of(_STANDARD) if sheet.get("one_page")}
FOOTER = str(_STANDARD["footer"])


@dataclass(frozen=True)
class Style:
    """What a cell format shows: its font and its solid fill."""

    font: str
    size: float
    bold: bool
    color: str
    fill: str


def rgb(element: ElementTree.Element | None) -> str:
    """The six hex digits of a color element, or an empty string."""
    value = element.attrib.get("rgb", "") if element is not None else ""
    return value[-6:].upper()


def styles(package: zipfile.ZipFile) -> tuple[list[Style], set[str]]:
    """The cell formats, by index, and the names of the fonts they use."""
    root = ElementTree.fromstring(package.read("xl/styles.xml"))
    fonts = []
    for font in root.iter(MAIN + "font"):
        family = font.find(MAIN + "name")
        points = font.find(MAIN + "sz")
        fonts.append((family.attrib["val"] if family is not None else "",
                      float(points.attrib["val"]) if points is not None else 0.0,
                      font.find(MAIN + "b") is not None, rgb(font.find(MAIN + "color"))))
    fills = []
    for fill in root.iter(MAIN + "fill"):
        pattern = fill.find(MAIN + "patternFill")
        solid = pattern is not None and pattern.attrib.get("patternType") == "solid"
        fills.append(rgb(pattern.find(MAIN + "fgColor")) if solid and pattern is not None else "")
    cell_xfs = root.find(MAIN + "cellXfs")
    formats = []
    used: set[str] = set()
    for xf in cell_xfs if cell_xfs is not None else []:
        name, size, bold, color = fonts[int(xf.attrib.get("fontId", "0"))]
        formats.append(Style(name, size, bold, color, fills[int(xf.attrib.get("fillId", "0"))]))
        used.add(name)
    return formats, used


def print_names(package: zipfile.ZipFile) -> dict[str, dict[str, str]]:
    """The names local to each sheet, by sheet name: the print area and titles among them."""
    workbook = ElementTree.fromstring(package.read("xl/workbook.xml"))
    sheets = [sheet.attrib["name"] for sheet in workbook.iter(MAIN + "sheet")]
    names: dict[str, dict[str, str]] = {sheet: {} for sheet in sheets}
    for item in workbook.iter(MAIN + "definedName"):
        if "localSheetId" in item.attrib:
            names[sheets[int(item.attrib["localSheetId"])]][item.attrib["name"]] = item.text or ""
    return names


def sheet_parts(package: zipfile.ZipFile) -> dict[str, str]:
    """Sheet name: part name, in tab order."""
    workbook = ElementTree.fromstring(package.read("xl/workbook.xml"))
    rels = ElementTree.fromstring(package.read("xl/_rels/workbook.xml.rels"))
    target = {item.attrib["Id"]: item.attrib["Target"] for item in rels.iter(REL + "Relationship")}
    return {sheet.attrib["name"]: "xl/" + target[sheet.attrib[RID]].lstrip("/").removeprefix("xl/")
            for sheet in workbook.iter(MAIN + "sheet")}


def column_width(sheet: ElementTree.Element, number: int) -> float | None:
    for column in sheet.iter(MAIN + "col"):
        if int(column.attrib["min"]) <= number <= int(column.attrib["max"]):
            return float(column.attrib.get("width", "0"))
    return None


def header_like(style: Style) -> bool:
    """A format that shows a table header: bold white text on a fill."""
    return style.bold and style.color == WHITE and bool(style.fill) and style.size <= 12


def column_number(letters: str) -> int:
    number = 0
    for letter in letters:
        number = number * 26 + ord(letter) - 64
    return number


def header_cells(spec: dict[str, Any]) -> dict[int, tuple[int, int]]:
    """Header row: its first and last column. A row given as a number is a header across the sheet;
    one given as a range ("C30:F30") only there, beside cells of another table."""
    cells = {}
    for entry in spec["header_rows"]:
        if isinstance(entry, int):
            cells[entry] = (1, 16384)
        else:
            first, last = (CELL.match(part) for part in entry.split(":"))
            assert first and last and first.group(2) == last.group(2), entry
            cells[int(first.group(2))] = (column_number(first.group(1)), column_number(last.group(1)))
    return cells


def title_rows(spec: dict[str, Any], standard: dict[str, Any]) -> int:
    """The last row a sheet repeats on every printed page: its table header when it has one table,
    else the banner."""
    rows = list(header_cells(spec))
    return rows[0] if len(rows) == 1 else int(standard["banner_rows"])


BANNER_ROWS = int(_STANDARD["banner_rows"])
TITLE_ROWS = {sheet["name"]: title_rows(sheet, _STANDARD) for sheet in sheets_of(_STANDARD)}


def check_headers(name: str, sheet: ElementTree.Element, spec: dict[str, Any], standard: dict[str, Any],
                  formats: list[Style], findings: list[Finding]) -> None:
    role = standard["roles"][spec["role"]]
    header_rows = header_cells(spec)
    fills = {role["header_fill"], role.get("override_fill", role["header_fill"])}
    seen: set[int] = set()
    for row in sheet.iter(MAIN + "row"):
        number = int(row.attrib["r"])
        for cell in row.iter(MAIN + "c"):
            if cell.find(MAIN + "v") is None and cell.find(MAIN + "is") is None:
                continue
            style = formats[int(cell.attrib.get("s", "0"))]
            where = f"{name}!{cell.attrib['r']}"
            match = CELL.match(cell.attrib["r"])
            column = column_number(match.group(1)) if match else 0
            first, last = header_rows.get(number, (0, -1))
            if first <= column <= last:
                seen.add(number)
                if not (style.bold and style.color == WHITE and style.fill in fills
                        and style.size == role["header_font_size"]):
                    findings.append(Finding(TEMPLATE, None, f"{where}: a header cell must be bold, white, "
                                            f"{role['header_font_size']:g} pt on {role['header_fill']}"))
            elif number > standard["banner_rows"] and header_like(style):
                findings.append(Finding(TEMPLATE, None, f"{where}: formatted as a header, but row {number} "
                                        f"is not a header row of {STANDARD}"))
    for number in sorted(set(header_rows) - seen):
        findings.append(Finding(TEMPLATE, None, f"{name}: header row {number} of {STANDARD} has no header"))


def check_view(name: str, sheet: ElementTree.Element, spec: dict[str, Any], standard: dict[str, Any],
               findings: list[Finding]) -> None:
    view = sheet.find(f"{MAIN}sheetViews/{MAIN}sheetView")
    if view is None or view.attrib.get("showGridLines") != "0":
        findings.append(Finding(TEMPLATE, None, f"{name}: gridlines must be off"))
    if view is not None and int(view.attrib.get("zoomScale", "100")) != standard["zoom"]:
        findings.append(Finding(TEMPLATE, None, f"{name}: zoom must be {standard['zoom']}%"))
    pane = view.find(MAIN + "pane") if view is not None else None
    if pane is None or pane.attrib.get("state") != "frozen":
        findings.append(Finding(TEMPLATE, None, f"{name}: panes must be frozen"))
        return
    expected_row = title_rows(spec, standard)
    if int(float(pane.attrib.get("ySplit", "0"))) != expected_row:
        findings.append(Finding(TEMPLATE, None, f"{name}: panes must be frozen below row {expected_row}"))
    columns = int(float(pane.attrib.get("xSplit", "0")))
    frozen = navigation_bar.FROZEN_COLS
    if not frozen <= columns <= frozen + standard["max_key_columns"]:
        findings.append(Finding(TEMPLATE, None, f"{name}: panes must be frozen after column B and at most "
                                f"{standard['max_key_columns']} key columns"))


def check_page(name: str, sheet: ElementTree.Element, spec: dict[str, Any], standard: dict[str, Any],
               names: dict[str, str], findings: list[Finding]) -> None:
    setup = sheet.find(MAIN + "pageSetup")
    fit = sheet.find(f"{MAIN}sheetPr/{MAIN}pageSetUpPr")
    if setup is None or setup.attrib.get("orientation") != "landscape":
        findings.append(Finding(TEMPLATE, None, f"{name}: must print landscape"))
    height = "1" if spec.get("one_page") else "0"
    if (fit is None or fit.attrib.get("fitToPage") != "1" or setup is None
            or setup.attrib.get("fitToWidth", "1") != "1" or setup.attrib.get("fitToHeight", "1") != height):
        pages = "on one page" if spec.get("one_page") else "one page wide"
        findings.append(Finding(TEMPLATE, None, f"{name}: must print {pages}"))
    area = re.fullmatch(r"'?[^!]+'?!\$C\$1:\$[A-Z]+\$\d+", names.get("_xlnm.Print_Area", ""))
    if area is None:
        findings.append(Finding(TEMPLATE, None, f"{name}: the print area must start in C1, without the "
                                "navigation bar"))
    titles = names.get("_xlnm.Print_Titles", "")
    expected = "" if spec.get("one_page") else f"$1:${title_rows(spec, standard)}"
    if titles.split("!")[-1] != expected:
        rows = f"rows 1 to {title_rows(spec, standard)}" if expected else "no rows"
        findings.append(Finding(TEMPLATE, None, f"{name}: the printed pages must repeat {rows}"))
    footer = sheet.find(f"{MAIN}headerFooter/{MAIN}oddFooter")
    if footer is None or footer.text != standard["footer"]:
        findings.append(Finding(TEMPLATE, None, f"{name}: the footer must be {standard['footer']!r} (file and "
                                "sheet, page of the total, print date)"))
    protection = sheet.find(MAIN + "sheetProtection")
    if protection is None or protection.attrib.get("sheet") != "1":
        findings.append(Finding(TEMPLATE, None, f"{name}: must be protected"))


def check_validations(name: str, sheet: ElementTree.Element, findings: list[Finding]) -> None:
    for item in sheet.iter(MAIN + "dataValidation"):
        cells = item.attrib.get("sqref", "?")
        if not item.attrib.get("promptTitle") or not item.attrib.get("prompt"):
            findings.append(Finding(TEMPLATE, None, f"{name}!{cells}: a validation needs an input message"))
        if item.attrib.get("type", "none") != "none" and not (item.attrib.get("errorTitle")
                                                              and item.attrib.get("error")):
            findings.append(Finding(TEMPLATE, None, f"{name}!{cells}: a validation rule needs an error message"))


def check_filter(name: str, sheet: ElementTree.Element, findings: list[Finding]) -> None:
    """A filter on a protected sheet must be usable: its protection allows filtering (#373)."""
    protection = sheet.find(MAIN + "sheetProtection")
    if sheet.find(MAIN + "autoFilter") is not None and protection is not None \
            and protection.attrib.get("autoFilter", "1") != "0":
        findings.append(Finding(TEMPLATE, None, f"{name}: the sheet has a filter, so its protection must allow "
                                                "filtering"))


def check_cover(name: str, sheet: ElementTree.Element, spec: dict[str, Any], standard: dict[str, Any],
                names: dict[str, str], findings: list[Finding]) -> None:
    """The page rules of the Cover, which has no banner, bar, header row or frozen pane (#423)."""
    role = standard["roles"][spec["role"]]
    if rgb(sheet.find(f"{MAIN}sheetPr/{MAIN}tabColor")) != role["tab_color"]:
        findings.append(Finding(TEMPLATE, None, f"{name}: the tab color of a cover is {role['tab_color']}"))
    view = sheet.find(f"{MAIN}sheetViews/{MAIN}sheetView")
    if view is None or view.attrib.get("showGridLines") != "0" or view.attrib.get("showRowColHeaders") != "0":
        findings.append(Finding(TEMPLATE, None, f"{name}: gridlines and headings must be off"))
    if view is not None and int(view.attrib.get("zoomScale", "100")) != standard["zoom"]:
        findings.append(Finding(TEMPLATE, None, f"{name}: zoom must be {standard['zoom']}%"))
    if view is not None and view.find(MAIN + "pane") is not None:
        findings.append(Finding(TEMPLATE, None, f"{name}: a cover has no frozen panes"))
    for number, width, label in ((1, cover_sheet.MARGIN_PX, "column A"), (2, cover_sheet.MARGIN_PX, "column B"),
                                 (cover_sheet.FIRST, cover_sheet.GRID_PX, "the grid")):
        actual = column_width(sheet, number)
        if actual is None or cover_sheet.pixels(actual) != width:
            findings.append(Finding(TEMPLATE, None, f"{name}: {label} must be {width} px wide"))
    setup = sheet.find(MAIN + "pageSetup")
    fit = sheet.find(f"{MAIN}sheetPr/{MAIN}pageSetUpPr")
    if (setup is None or setup.attrib.get("orientation") != "landscape" or fit is None
            or fit.attrib.get("fitToPage") != "1" or setup.attrib.get("fitToWidth", "1") != "1"
            or setup.attrib.get("fitToHeight", "1") != "1"):
        findings.append(Finding(TEMPLATE, None, f"{name}: must print landscape on one page"))
    if re.fullmatch(r"'?[^!]+'?!\$A\$1:\$[A-Z]+\$\d+", names.get("_xlnm.Print_Area", "")) is None:
        findings.append(Finding(TEMPLATE, None, f"{name}: the print area must start in A1"))
    if any("".join(item.itertext()) for item in sheet.iter(MAIN + "headerFooter")):
        findings.append(Finding(TEMPLATE, None, f"{name}: a cover prints without header or footer"))
    protection = sheet.find(MAIN + "sheetProtection")
    if protection is None or protection.attrib.get("sheet") != "1":
        findings.append(Finding(TEMPLATE, None, f"{name}: must be protected"))
    check_validations(name, sheet, findings)


def check_sheet(name: str, sheet: ElementTree.Element, spec: dict[str, Any], standard: dict[str, Any],
                formats: list[Style], names: dict[str, str], findings: list[Finding]) -> None:
    role = standard["roles"][spec["role"]]
    if spec["role"] == "cover":
        check_cover(name, sheet, spec, standard, names, findings)
        return
    if rgb(sheet.find(f"{MAIN}sheetPr/{MAIN}tabColor")) != role["tab_color"]:
        findings.append(Finding(TEMPLATE, None, f"{name}: the tab color of a {spec['role']} sheet is "
                                f"{role['tab_color']}"))
    for number, width, label in ((1, navigation_bar.NAV_COL_WIDTH, "column A (navigation bar)"),
                                 (2, navigation_bar.GUTTER_WIDTH, "column B (gutter)")):
        actual = column_width(sheet, number)
        if actual is None or int(actual) != width:
            findings.append(Finding(TEMPLATE, None, f"{name}: {label} must be {width} characters wide"))
    check_view(name, sheet, spec, standard, findings)
    check_headers(name, sheet, spec, standard, formats, findings)
    check_page(name, sheet, spec, standard, names, findings)
    check_validations(name, sheet, findings)
    check_filter(name, sheet, findings)


def check(root: Path) -> tuple[list[Finding], int]:
    findings: list[Finding] = []
    standard = load_standard(root)
    specs = {sheet["name"]: sheet for sheet in sheets_of(standard)}
    if len(specs) != len(sheets_of(standard)):
        findings.append(Finding(STANDARD, None, "a sheet is listed twice"))
    for spec in specs.values():
        if spec["role"] not in standard["roles"]:
            findings.append(Finding(STANDARD, None, f"{spec['name']}: unknown role {spec['role']}"))
            return findings, 0
    with zipfile.ZipFile(root / TEMPLATE) as package:
        parts = sheet_parts(package)
        formats, fonts = styles(package)
        if list(parts) != list(specs):
            findings.append(Finding(TEMPLATE, None, f"the sheet order must be that of {STANDARD}: "
                                    f"{', '.join(specs)}"))
        for font in sorted(fonts - {standard["font"]}):
            findings.append(Finding(TEMPLATE, None, f"font {font}: every cell format uses {standard['font']}"))
        names = print_names(package)
        for name, part in parts.items():
            if name in specs:
                check_sheet(name, ElementTree.fromstring(package.read(part)), specs[name], standard, formats,
                            names[name], findings)
    if any(spec["role"] == "cover" for spec in specs.values()):
        findings.extend(Finding(TEMPLATE, None, problem) for problem in cover_sheet.problems(root))
    return findings, len(parts)


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=ROOT)
    args = parser.parse_args(argv)
    findings, count = check(args.root.resolve())
    return report("sheet-layout", findings, f"{count} sheet(s) of {TEMPLATE} against {STANDARD}")


if __name__ == "__main__":
    sys.exit(main())
