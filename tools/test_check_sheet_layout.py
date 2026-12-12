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
        for path in (STANDARD, TEMPLATE):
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
        self.assertEqual(check_sheet_layout.ONE_PAGE, {"Home", "Dashboard", "ReconSummary"})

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

    def test_validation_messages(self) -> None:
        self.sheet("NettingSets", lambda xml: re.sub(r' errorTitle="[^"]*" error="[^"]*"', "", xml, count=1))
        self.assertFinding("a validation rule needs an error message")

    def test_one_font(self) -> None:
        rewrite(self.folder / TEMPLATE, "xl/styles.xml",
                lambda xml: xml.replace('<name val="Aptos"/>', '<name val="Calibri"/>', 1))
        self.assertFinding("font Calibri: every cell format uses Aptos")


if __name__ == "__main__":
    unittest.main()
