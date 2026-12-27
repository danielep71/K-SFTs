"""Tests of the tab order, the title bands and the buttons of the workbook template.

Every command on a sheet is a rounded-rectangle shape with its macro assigned, in the title row of the sheet,
and the template holds no form control. The commands of a sheet form one group, anchored to a cell, right of the
title and of the frozen columns, ending at least 8 px left of 1,368 px from the left edge of the sheet. No sheet has
a Help button: the help of a sheet is the Ribbon's Sheet help. The title texts are in C1 and C2, without indent. The sheet order is the template's contract: Home first, README last.
"""

from __future__ import annotations

import posixpath
import re
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "src" / "workbook" / "SFT_Template.xlsx"
MAIN_MODULE = ROOT / "src" / "workbook" / "M_Main.bas"
MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"

TAB_ORDER = ["Cover", "Home", "Params", "NettingSets", "Transactions", "Dashboard", "Results", "Positions", "LegCalc",
             "Checks", "BankNettingSets", "Reconciliation", "BankTransactions", "TransactionReconciliation",
             "ReconSummary", "TestCatalogue", "FormulaTest", "Basel_vs_CRR", "README"]
BANNER_SHEETS = [sheet for sheet in TAB_ORDER if sheet != "Cover"]  # the Cover has no banner, button or bar (#423)
NAVY, BLUE = "1F3864", "DDEBF7"  # BLUE: the light fill of a secondary command, with navy text
HELP_BUTTON = "btn_Help"  # the shape no sheet has: the Ribbon's Sheet help runs ShowSheetHelp
COMMANDS = (("btn_RunSFT", "RunSFT", "Run SFT", NAVY), ("btn_ValidateInputs", "ValidateInputs", "Validate inputs", NAVY),
            ("btn_ClearOutputs", "ClearOutputs", "Clear outputs", BLUE))
# Sheet: (name, macro, label, fill) of each command shape, in order from the left.
# RUN_SHEETS carry the three commands of a run; the two bank sheets load or clear their own figures (#366).
RUN_SHEETS = {"NettingSets": COMMANDS, "Transactions": COMMANDS, "Results": COMMANDS}
BANK_COMMANDS = {
    sheet: (("btn_ImportFile", f"Load{sheet}", "Import file", NAVY), ("btn_ClearBank", f"Clear{sheet}", "Clear bank figures", BLUE))
    for sheet in ("BankNettingSets", "BankTransactions")}
COMMAND_SHEETS = RUN_SHEETS | BANK_COMMANDS
# The one button outside the title row: Download prices, beside the FX table of Params (#397).
PRICE_SHEET = {"Params": (("btn_DownloadClosingPrices", "DownloadClosingPrices", "Download prices", NAVY),)}
EMU = 9525
GAP_PX = 8
COMMANDS_RIGHT_PX = 1368  # the commands end at least GAP_PX left of this place from the left edge of every sheet
TITLE_ROW_BOTTOM_PX = 32 + 35  # row 2 is 26.1 pt
PX_PER_UNIT = 8  # 11 pt metrics, as the layout is drawn
SMALLEST_PX_PER_UNIT = 7  # the 10 pt metrics of the template's own font, the narrowest a column can come out
TITLE_PX_PER_CHARACTER = 16  # the 18 pt bold title, rounded up so that a wide title still counts as covered


def sheet_parts(package: zipfile.ZipFile) -> dict[str, str]:
    """Sheet name: part name, in tab order."""
    workbook = ElementTree.fromstring(package.read("xl/workbook.xml"))
    rels = ElementTree.fromstring(package.read("xl/_rels/workbook.xml.rels"))
    target = {item.attrib["Id"]: item.attrib["Target"] for item in rels.iter(REL + "Relationship")}
    return {sheet.attrib["name"]: "xl/" + target[sheet.attrib[RID]].lstrip("/").removeprefix("xl/")
            for sheet in workbook.iter(MAIN + "sheet")}


def drawing_of(package: zipfile.ZipFile, part: str) -> str:
    """The drawing part of a sheet part."""
    sheet = package.read(part).decode("utf-8")
    drawing = re.search(r'<drawing r:id="(rId\d+)"', sheet)
    assert drawing is not None, part
    rels = ElementTree.fromstring(package.read(posixpath.join(posixpath.dirname(part), "_rels",
                                                              posixpath.basename(part) + ".rels")))
    for item in rels.iter(REL + "Relationship"):
        if item.attrib["Id"] == drawing.group(1):
            return posixpath.normpath(posixpath.join(posixpath.dirname(part), item.attrib["Target"]))
    raise AssertionError(part)


def shape_name(shape: ElementTree.Element) -> str:
    properties = shape.find(f"{XDR}nvSpPr/{XDR}cNvPr")
    return properties.attrib.get("name", "") if properties is not None else ""


def column_lefts(sheet: str, px_per_unit: int, count: int = 60) -> list[int]:
    """The left edge in pixels of columns 1 to count (index 0 is column A)."""
    match = re.search(r'<sheetFormatPr[^>]*defaultColWidth="([\d.]+)"', sheet)
    default = int(float(match.group(1)) * px_per_unit) if match else 72
    widths: dict[int, int] = {}
    for low, high, attributes in re.findall(r'<col min="(\d+)" max="(\d+)"([^>]*)/>', sheet):
        width = re.search(r'width="([\d.]+)"', attributes)
        pixels = 0 if 'hidden="1"' in attributes or width is None else int(float(width.group(1)) * px_per_unit)
        for column in range(int(low), min(int(high), count) + 1):
            widths[column] = pixels
    lefts = [0]
    for column in range(1, count):
        lefts.append(lefts[-1] + widths.get(column, default))
    return lefts


def band_last_column(sheet: str) -> int:
    """The last column (1-based) with a title band in row 1."""
    row = re.search(r'<row r="1"[^>]*>(.*?)</row>', sheet, re.S)
    assert row is not None
    last = 0
    for letters in re.findall(r'<c r="([A-Z]+)1"', row.group(1)):
        index = 0
        for letter in letters:
            index = index * 26 + ord(letter) - 64
        last = max(last, index)
    return last


class TemplateButtonTests(unittest.TestCase):
    package: zipfile.ZipFile
    parts: dict[str, str]

    @classmethod
    def setUpClass(cls) -> None:
        cls.package = zipfile.ZipFile(TEMPLATE)
        cls.parts = sheet_parts(cls.package)

    @classmethod
    def tearDownClass(cls) -> None:
        cls.package.close()

    def sheet(self, name: str) -> str:
        return self.package.read(self.parts[name]).decode("utf-8")

    def drawing(self, name: str) -> ElementTree.Element:
        return ElementTree.fromstring(self.package.read(drawing_of(self.package, self.parts[name])))

    def test_the_tab_order_is_the_contract(self) -> None:
        self.assertEqual(list(self.parts), TAB_ORDER)

    def test_the_title_texts_are_in_c1_and_c2_without_indent(self) -> None:
        strings = [re.sub("<[^>]+>", "", item) for item in
                   re.findall(r"<si>(.*?)</si>", self.package.read("xl/sharedStrings.xml").decode("utf-8"), re.S)]
        styles = self.package.read("xl/styles.xml").decode("utf-8")
        formats = re.findall(r"<xf [^>]*?(?:/>|>.*?</xf>)", re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", styles, re.S).group(1),  # type: ignore[union-attr]
                             re.S)
        for name in BANNER_SHEETS:
            sheet = self.sheet(name)
            for blank in ("B1", "B2"):
                self.assertIsNone(re.search(rf'<c r="{blank}"[^>]*t="s"', sheet), f"{name}: text in {blank}")
            brand = re.search(r'<c r="C1" s="(\d+)" t="s"><v>(\d+)</v>', sheet)
            assert brand is not None, f"{name}: no text in C1"
            self.assertEqual(strings[int(brand.group(2))], "K-SFTs", name)
            self.assertIn('horizontal="left"', formats[int(brand.group(1))], name)
            self.assertNotIn("indent=", formats[int(brand.group(1))], name)
            title = re.search(r'<c r="C2" s="(\d+)" t="s"><v>(\d+)</v>', sheet)
            assert title is not None, f"{name}: no title in C2"
            self.assertTrue(strings[int(title.group(2))], name)
            self.assertIn('horizontal="left"', formats[int(title.group(1))], name)
            self.assertNotIn("indent=", formats[int(title.group(1))], name)

    def test_no_sheet_holds_a_form_control(self) -> None:
        names = self.package.namelist()
        self.assertFalse([n for n in names if "vmlDrawing" in n or "ctrlProps" in n], names)
        for name in self.parts:
            self.assertNotIn("<legacyDrawing", self.sheet(name), name)
            self.assertNotIn("<controls", self.sheet(name), name)

    def test_every_sheet_has_the_expected_shapes_with_their_macros(self) -> None:
        for name in BANNER_SHEETS:
            expected = (COMMAND_SHEETS | PRICE_SHEET).get(name, ())
            found = []
            for shape in self.drawing(name).iter(XDR + "sp"):
                if shape_name(shape).startswith("btn_"):
                    text = "".join(item.text or "" for item in shape.iter(A + "t"))
                    fill = shape.find(f"{XDR}spPr/{A}solidFill/{A}srgbClr")
                    assert fill is not None
                    geometry = shape.find(f"{XDR}spPr/{A}prstGeom")
                    assert geometry is not None
                    self.assertEqual(geometry.attrib["prst"], "roundRect", name)
                    found.append((shape_name(shape), shape.attrib["macro"], text, fill.attrib["val"]))
            self.assertEqual(found, [(a, f"[0]!{b}", c, d) for a, b, c, d in expected], name)

    def test_every_macro_of_a_button_is_a_public_procedure_of_m_main(self) -> None:
        source = MAIN_MODULE.read_bytes().decode("cp1252")
        for macro in {macro for shapes in (COMMAND_SHEETS | PRICE_SHEET).values() for _, macro, _, _ in shapes}:
            self.assertRegex(source, rf"\nPublic Sub {macro}\(\)\r?\n", macro)

    def test_shape_identifiers_are_unique_in_each_drawing(self) -> None:
        for name in BANNER_SHEETS:
            ids = re.findall(r'<xdr:cNvPr id="(\d+)"', self.package.read(drawing_of(self.package, self.parts[name])
                                                                         ).decode("utf-8"))
            self.assertEqual(len(ids), len(set(ids)), name)

    def test_no_sheet_has_a_help_button(self) -> None:
        # The help of a sheet is the Ribbon's Sheet help; a Help shape on the sheet would only repeat it.
        for name in BANNER_SHEETS:
            shapes = [shape_name(shape) for shape in self.drawing(name).iter(XDR + "sp")]
            self.assertNotIn(HELP_BUTTON, shapes, name)
            self.assertFalse([anchor for anchor in self.drawing(name) if anchor.tag == XDR + "absoluteAnchor"], name)

    def test_the_commands_sit_in_one_group_clear_of_the_title_and_the_frozen_columns(self) -> None:
        for name in BANNER_SHEETS:
            # The groups of the navigation bar (tools/navigation_bar.py) are not commands.
            groups = [anchor for anchor in self.drawing(name)
                      if anchor.find(f"{XDR}grpSp/{XDR}nvGrpSpPr/{XDR}cNvPr[@name='btn_Group']") is not None]
            if name in PRICE_SHEET:
                continue  # beside the FX table: test_the_price_button_sits_beside_the_fx_table
            if name not in COMMAND_SHEETS:
                self.assertEqual(groups, [], name)
                continue
            sheet = self.sheet(name)
            self.assertEqual(len(groups), 1, name)
            anchor = groups[0]
            self.assertEqual(anchor.tag, XDR + "oneCellAnchor", name)
            self.assertEqual(anchor.findtext(f"{XDR}from/{XDR}row"), "1", name)
            self.assertEqual(anchor.find(f"{XDR}grpSp/{XDR}nvGrpSpPr/{XDR}cNvPr").attrib["name"], "btn_Group", name)  # type: ignore[union-attr]
            column = int(anchor.findtext(f"{XDR}from/{XDR}col") or "0")
            offset = int(anchor.findtext(f"{XDR}from/{XDR}colOff") or "0") // EMU
            # Excel cuts an offset wider than its column to the next column's edge.
            lefts = column_lefts(sheet, PX_PER_UNIT)
            self.assertLessEqual(offset, lefts[column + 1] - lefts[column], f"{name}: offset wider than its column")
            start = lefts[column] + offset
            # They start after the frozen columns: a group across the freeze would be cut when the sheet scrolls.
            frozen = re.search(r'<pane xSplit="(\d+)"', sheet)
            if frozen:
                self.assertGreaterEqual(start, lefts[int(frozen.group(1))], name)
            title = re.search(r'<c r="C2"[^>]*t="s"[^>]*><v>(\d+)</v>', sheet)
            assert title is not None
            strings = [re.sub("<[^>]+>", "", item) for item in
                       re.findall(r"<si>(.*?)</si>", self.package.read("xl/sharedStrings.xml").decode("utf-8"), re.S)]
            self.assertGreater(start, lefts[2] + TITLE_PX_PER_CHARACTER * len(strings[int(title.group(1))]), name)
            # The title row is frozen, so that the buttons never scroll away.
            self.assertGreaterEqual(int(re.search(r'<pane [^>]*ySplit="(\d+)"', sheet).group(1)), 2, name)  # type: ignore[union-attr]
            edge = start
            for shape in anchor.iter(XDR + "sp"):
                offset_x = shape.find(f"{XDR}spPr/{A}xfrm/{A}off")
                extent = shape.find(f"{XDR}spPr/{A}xfrm/{A}ext")
                assert offset_x is not None and extent is not None
                left = start + int(offset_x.attrib["x"]) // EMU
                if shape is not next(anchor.iter(XDR + "sp")):
                    self.assertEqual(left - edge, GAP_PX, f"{name}: {shape_name(shape)}")
                edge = left + int(extent.attrib["cx"]) // EMU
            # The last command ends at least GAP_PX left of the right limit of the commands.
            self.assertLessEqual(edge + GAP_PX, COMMANDS_RIGHT_PX, name)

    def test_the_price_button_sits_beside_the_fx_table_clear_of_the_date_stamp(self) -> None:
        # On the row of the FX rates title, from column E, ending before the stamp
        # of the source and the date of the rates in G; the source is chosen in D, left of the button.
        strings = [re.sub("<[^>]+>", "", item) for item in
                   re.findall(r"<si>(.*?)</si>", self.package.read("xl/sharedStrings.xml").decode("utf-8"), re.S)]
        sheet = self.sheet("Params")
        title = next(int(row) for row, index in re.findall(r'<c r="C(\d+)"[^>]*t="s"[^>]*><v>(\d+)</v>', sheet)
                     if strings[int(index)] == "FX rates")
        groups = [anchor for anchor in self.drawing("Params")
                  if anchor.find(f"{XDR}grpSp/{XDR}nvGrpSpPr/{XDR}cNvPr[@name='btn_Group']") is not None]
        self.assertEqual(len(groups), 1)
        anchor = groups[0]
        self.assertEqual(anchor.tag, XDR + "oneCellAnchor")
        self.assertEqual(int(anchor.findtext(f"{XDR}from/{XDR}row") or "-1") + 1, title)
        lefts = column_lefts(sheet, PX_PER_UNIT)
        start = lefts[int(anchor.findtext(f"{XDR}from/{XDR}col") or "0")] + \
            int(anchor.findtext(f"{XDR}from/{XDR}colOff") or "0") // EMU
        extent = anchor.find(f"{XDR}ext")
        assert extent is not None
        self.assertTrue(lefts[4] <= start < lefts[5], (start, lefts[4:6]))  # it starts in column E
        self.assertLessEqual(start + int(extent.attrib["cx"]) // EMU, lefts[6])  # and ends before G
        self.assertIn(f'<c r="G{title}"', sheet)  # the stamp
        self.assertIn(f'<c r="D{title}"', sheet)  # the source

    def test_every_sheet_freezes_its_title_rows_so_that_the_buttons_never_scroll(self) -> None:
        for name in BANNER_SHEETS:
            pane = re.search(r'<pane [^>]*ySplit="(\d+)"', self.sheet(name))
            self.assertIsNotNone(pane, name)
            assert pane is not None
            self.assertGreaterEqual(int(pane.group(1)), 2, name)


if __name__ == "__main__":
    unittest.main()
