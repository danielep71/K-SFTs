"""Tests of check_sheet_layout.py: the template passes, and each departure from
the layout standard is reported."""

from __future__ import annotations

import json
import re
import shutil
import tempfile
import unittest
import zipfile
from collections.abc import Callable
from pathlib import Path

import check_sheet_layout
from check_sheet_layout import STANDARD, TEMPLATE, check

ROOT = Path(__file__).resolve().parents[1]


def rewrite(path: Path, part: str, change: Callable[[str], str]) -> None:
    """Rewrite one part of a package in place."""
    with zipfile.ZipFile(path) as package:
        items = [(item, package.read(item.filename)) for item in package.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as package:
        for item, data in items:
            if item.filename == part:
                text = data.decode("utf-8")
                changed = change(text)
                assert changed != text, part
                data = changed.encode("utf-8")
            package.writestr(item, data)


class LayoutTest(unittest.TestCase):
    def setUp(self) -> None:
        self.folder = Path(tempfile.mkdtemp(prefix="sheet-layout-"))
        for path in (STANDARD, TEMPLATE, "VERSION", "tools/cover-mosaic.txt"):
            (self.folder / path).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy(ROOT / path, self.folder / path)
        with zipfile.ZipFile(ROOT / TEMPLATE) as package:
            self.parts = check_sheet_layout.sheet_parts(package)

    def tearDown(self) -> None:
        shutil.rmtree(self.folder)

    def sheet(self, name: str, change: Callable[[str], str]) -> None:
        rewrite(self.folder / TEMPLATE, self.parts[name], change)

    def standard(self, change: Callable[[dict[str, object]], None]) -> None:
        path = self.folder / STANDARD
        data = json.loads(path.read_text(encoding="utf-8"))
        change(data)
        path.write_text(json.dumps(data), encoding="utf-8")

    def assertFinding(self, text: str) -> None:
        findings = [str(item) for item in check(self.folder)[0]]
        self.assertTrue(any(text in item for item in findings), findings)

    def test_the_template_follows_the_standard(self) -> None:
        findings, count = check(ROOT)
        self.assertEqual([str(item) for item in findings], [])
        self.assertEqual(count, len(check_sheet_layout.SHEET_ORDER))

    def test_the_builder_reads_the_standard(self) -> None:
        source = (ROOT / "tools/build_template.py").read_text(encoding="utf-8")
        self.assertIn("TAB_ORDER == layout.SHEET_ORDER", source)
        self.assertIn("layout.ONE_PAGE", source)
        self.assertIn("set_footer(layout.FOOTER)", source)
        self.assertEqual(check_sheet_layout.ONE_PAGE, {"Cover", "Home", "Dashboard", "ReconSummary"})

    def test_sheet_order(self) -> None:
        def swap(data: dict[str, object]) -> None:
            groups = data["groups"]
            assert isinstance(groups, list)
            sheets = groups[1]["sheets"]
            sheets[0], sheets[1] = sheets[1], sheets[0]
        self.standard(swap)
        self.assertFinding("the sheet order must be that of")

    def test_tab_color(self) -> None:
        self.sheet("Results", lambda xml: xml.replace('<tabColor rgb="FF2E75B6"/>', '<tabColor rgb="FFBF9000"/>'))
        self.assertFinding("Results: the tab color of a output sheet is 2E75B6")

    def test_gridlines_and_zoom(self) -> None:
        self.sheet("Checks", lambda xml: xml.replace('showGridLines="0"', 'showGridLines="1" zoomScale="85"', 1))
        self.assertFinding("Checks: gridlines must be off")
        self.assertFinding("Checks: zoom must be 100%")

    def test_frozen_panes(self) -> None:
        self.sheet("NettingSets", lambda xml: re.sub(r'ySplit="\d+"', 'ySplit="3"', xml, count=1))
        self.assertFinding("NettingSets: panes must be frozen below row 6")
        self.sheet("Positions", lambda xml: re.sub(r'xSplit="\d+"', 'xSplit="6"', xml, count=1))
        self.assertFinding("Positions: panes must be frozen after column B")

    def test_navigation_columns(self) -> None:
        self.sheet("LegCalc", lambda xml: re.sub(r'(<col min="1" max="1" width=")[\d.]+', r'\g<1>8.7109375',
                                                 xml, count=1))
        self.assertFinding("LegCalc: column A (navigation bar) must be 18 characters wide")

    def test_header_rows(self) -> None:
        def moved(data: dict[str, object]) -> None:
            groups = data["groups"]
            assert isinstance(groups, list)
            groups[2]["sheets"][1]["header_rows"] = [7]
        self.standard(moved)
        self.assertFinding("Results: header row 7 of tools/sheet-layout.json has no header")
        self.assertFinding("Results!C6: formatted as a header, but row 6 is not a header row")

    def test_printing_and_protection(self) -> None:
        self.sheet("Transactions", lambda xml: xml.replace('orientation="landscape"', 'orientation="portrait"'))
        self.assertFinding("Transactions: must print landscape")
        self.sheet("Dashboard", lambda xml: xml.replace('fitToHeight="0"', '').replace(
            "<pageSetup ", '<pageSetup fitToHeight="0" ', 1))
        self.assertFinding("Dashboard: must print on one page")
        self.sheet("README", lambda xml: re.sub(r"<sheetProtection [^>]*/>", "", xml))
        self.assertFinding("README: must be protected")

    def test_print_area_and_titles(self) -> None:
        rewrite(self.folder / TEMPLATE, "xl/workbook.xml",
                lambda xml: xml.replace(">Transactions!$C$1:", ">Transactions!$A$1:", 1))
        self.assertFinding("Transactions: the print area must start in C1")
        rewrite(self.folder / TEMPLATE, "xl/workbook.xml",
                lambda xml: re.sub(r"Results!\$1:\$\d+", "Results!$1:$3", xml, count=1))
        self.assertFinding("Results: the printed pages must repeat rows 1 to 6")

    def test_footer(self) -> None:
        self.assertIn("&P of &N", check_sheet_layout.FOOTER)
        self.sheet("Checks", lambda xml: re.sub(r"<headerFooter>.*?</headerFooter>", "", xml, flags=re.S))
        self.assertFinding("Checks: the footer must be")
        self.sheet("Params", lambda xml: xml.replace("Page &amp;P of &amp;N", "Page &amp;P", 1))
        self.assertFinding("Params: the footer must be")

    def test_a_filter_must_be_usable_on_the_protected_sheet(self) -> None:
        self.sheet("Checks", lambda xml: xml.replace(' autoFilter="0"', "", 1))
        self.assertFinding("Checks: the sheet has a filter, so its protection must allow filtering")

    def test_validation_messages(self) -> None:
        self.sheet("NettingSets", lambda xml: re.sub(r' errorTitle="[^"]*" error="[^"]*"', "", xml, count=1))
        self.assertFinding("a validation rule needs an error message")

    def test_one_font(self) -> None:
        rewrite(self.folder / TEMPLATE, "xl/styles.xml",
                lambda xml: xml.replace('<name val="Aptos"/>', '<name val="Calibri"/>', 1))
        self.assertFinding("font Calibri: every cell format uses Aptos")


class PrintMacroTests(unittest.TestCase):
    """With macros, every print first ends the print area at the last row with a value."""

    def test_before_print_fits_the_print_areas(self) -> None:
        workbook = (ROOT / "src/workbook/ThisWorkbook.cls").read_bytes().decode("cp1252")
        handler = re.search(r"Private Sub Workbook_BeforePrint\(Cancel As Boolean\)(.*?)End Sub", workbook, re.S)
        self.assertIsNotNone(handler)
        assert handler is not None
        self.assertIn("M_Main.FitPrintAreas", handler.group(1))
        main = (ROOT / "src/workbook/M_Main.bas").read_bytes().decode("cp1252")
        self.assertRegex(main, r"\r\nPublic Sub FitPrintAreas\(\)\r\n")
        body = re.search(r"\r\nPrivate Sub FitPrintArea\(ByVal Sheet As Worksheet\)(.*?)\r\nEnd Sub", main, re.S)
        self.assertIsNotNone(body)
        assert body is not None
        # A one-page sheet keeps its area; the search reads values, from the end, by rows; a picture is whole
        for needed in ("FitToPagesTall", "SearchDirection:=xlPrevious", "SearchOrder:=xlByRows", "PrintTitleRows",
                       "MSO_PICTURE", "BottomRightCell.Row"):
            self.assertIn(needed, body.group(1))
        # Excel does not tell the handler what it prints: Print Entire Workbook prints unselected sheets
        fit_all = re.search(r"\r\nPublic Sub FitPrintAreas\(\)(.*?)\r\nEnd Sub", main, re.S)
        assert fit_all is not None
        self.assertIn("For Each Sheet In ThisWorkbook.Worksheets", fit_all.group(1))
        self.assertNotIn("SelectedSheets", fit_all.group(1))
        # The header of the last run (#402): "&" doubled, written only when it changes
        self.assertIn('VBA.Replace$(PrintHeaderText(), "&", "&&")', fit_all.group(1))
        self.assertIn("If Sheet.Name <> SH_COVER And Sheet.PageSetup.LeftHeader <> Header Then",
                      fit_all.group(1))
        self.assertIn("Sheet.PageSetup.LeftHeader = Header", fit_all.group(1))
        self.assertRegex(main, r"\r\nPublic Function PrintHeaderText\(\) As String\r\n")

    def test_the_print_area_of_readme_holds_its_picture(self) -> None:
        with zipfile.ZipFile(TEMPLATE) as package:
            workbook = package.read("xl/workbook.xml").decode("utf-8")
            pictures = [package.read(name).decode("utf-8") for name in package.namelist()
                        if name.startswith("xl/drawings/drawing") and name.endswith(".xml")]
        area = re.search(r">README!\$C\$1:\$[A-Z]+\$(\d+)<", workbook)
        assert area is not None
        bottoms = [int(row) + 1 for drawing in pictures for anchor in re.findall(r"<xdr:twoCellAnchor.*?</xdr:twoCellAnchor>",
                                                                                drawing, re.S)
                   if "<xdr:pic>" in anchor for row in re.findall(r"<xdr:to>.*?<xdr:row>(\d+)</xdr:row>", anchor, re.S)]
        self.assertTrue(bottoms)
        self.assertGreaterEqual(int(area.group(1)), max(bottoms))


if __name__ == "__main__":
    unittest.main()
