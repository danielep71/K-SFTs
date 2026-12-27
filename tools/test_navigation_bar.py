"""Tests of the navigation bar of the workbook template (#341).

Every sheet of the template carries a bar of linked shapes in column A, in two blocks (the first in the frozen
rows), and two triangles in B1 that hide and show it. The template is checked as committed; the drawing and the
checks are also exercised on a small package, so that a defect in either shows up here and not only in the
template.
"""

from __future__ import annotations

import re
import shutil
import tempfile
import unittest
import zipfile
from pathlib import Path

import navigation_bar as bar

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / bar.TEMPLATE
TAB_ORDER = ["Cover", "Home", "Params", "NettingSets", "Transactions", "Dashboard", "Results", "Positions", "LegCalc",
             "Checks", "BankNettingSets", "Reconciliation", "BankTransactions", "TransactionReconciliation",
             "ReconSummary", "TestCatalogue", "FormulaTest", "Basel_vs_CRR", "README"]


class NavigationBarTests(unittest.TestCase):
    package: bar.Package
    sheets: list[tuple[str, str]]

    @classmethod
    def setUpClass(cls) -> None:
        cls.package = bar.Package(TEMPLATE)
        cls.sheets = [(name, part) for name, part in bar.sheets_of(cls.package) if name not in bar.NO_BAR]

    def drawing(self, part: str) -> str:
        found = bar.drawing_of(self.package, part)
        assert found is not None
        return self.package.text(found[0])

    def test_the_sections_are_the_tab_order(self) -> None:
        self.assertEqual([sheet for _, items in bar.SECTIONS for sheet in items], TAB_ORDER)
        self.assertEqual([name for name, _ in bar.sheets_of(self.package)], TAB_ORDER)
        self.assertEqual([name for name, _ in self.sheets], [name for name in TAB_ORDER if name != "Cover"])

    def test_the_cover_carries_no_bar_and_is_listed_first(self) -> None:
        self.assertEqual(bar.NO_BAR, {"Cover"})
        self.assertEqual(bar.SECTIONS[0], ("Start", ["Cover", "Home"]))
        cover = dict(bar.sheets_of(self.package))["Cover"]
        self.assertIsNone(bar.drawing_of(self.package, cover))

    def test_the_committed_template_has_no_problem(self) -> None:
        self.assertEqual(bar.problems(ROOT), [])

    def test_the_first_two_sections_sit_in_the_frozen_rows_and_the_rest_below(self) -> None:
        for name, part in self.sheets:
            sheet = self.package.text(part)
            _, frozen = bar.frozen_panes(sheet)
            top = re.search(r'name="NavBarTop".*?</xdr:oneCellAnchor>', self.drawing(part), re.S)
            self.assertIsNotNone(top, name)
            rest = re.search(r'<xdr:row>(\d+)</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="\d+" '
                             r'cy="\d+"/><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="\d+" name="NavBar"',
                             self.drawing(part))
            self.assertIsNotNone(rest, name)
            assert rest is not None
            self.assertEqual(int(rest.group(1)), frozen, f"{name}: the second block starts below the frozen rows")
            # The top block, down to the bottom of its last button, fits the frozen rows.
            assert top is not None
            top_sections = len(re.findall(r'name="Nav_Section_', top.group(0)))
            self.assertGreaterEqual(top_sections, 2, name)
            height_pt = bar.row_offset_points(sheet, frozen)
            top_menu, _ = bar.fill(bar.menu_of({}), height_pt * 4 / 3)
            self.assertEqual(top_sections, len(top_menu), name)
            self.assertLessEqual(bar.visible_height(top_menu) * 0.75, height_pt + 0.01, name)

    def test_every_sheet_links_every_other_sheet_once_and_marks_its_own(self) -> None:
        for name, part in self.sheets:
            drawing = self.drawing(part)
            self.assertEqual(drawing.count(f'name="Nav_{name}"'), 1, name)
            current = re.search(rf'name="Nav_{name}".*?</xdr:sp>', drawing, re.S)
            assert current is not None
            self.assertNotIn("hlinkClick", current.group(0), name)
            self.assertIn(bar.CUR_FILL, current.group(0), name)

    def test_the_triangles_run_the_toggle_in_b1_and_only_one_is_shown(self) -> None:
        for name, part in self.sheets:
            drawing = self.drawing(part)
            for toggle, hidden in ((bar.TOGGLE_HIDE, False), (bar.TOGGLE_SHOW, True)):
                anchor = next(m.group(0) for m in bar.ANCHOR.finditer(drawing) if f'name="{toggle}"' in m.group(0))
                self.assertIn('macro="[0]!ToggleNavigationBar"', anchor, name)
                self.assertIn("<xdr:col>1</xdr:col>", anchor, name)
                self.assertIn("<xdr:row>0</xdr:row>", anchor, name)
                self.assertIn("<xdr:clientData fPrintsWithSheet=\"0\"/>", anchor, name)
                self.assertEqual('hidden="1"' in anchor, hidden, f"{name}: {toggle}")

    def test_columns_a_and_b_are_frozen_and_the_data_columns_did_not_move(self) -> None:
        for name, part in self.sheets:
            sheet = self.package.text(part)
            columns, rows = bar.frozen_panes(sheet)
            self.assertGreaterEqual(columns, 2, name)
            self.assertGreaterEqual(rows, 3, name)
            # Column A is the bar, B the gutter, the tables start in C.
            self.assertRegex(sheet, r'<col min="1" max="1" width="18\.\d+" style="\d+" customWidth="1"/>', name)
            self.assertRegex(sheet, r'<col min="2" max="2" width="2\.\d+" customWidth="1"/>', name)

    def test_the_shapes_are_not_printed_and_the_ids_are_unique(self) -> None:
        for name, part in self.sheets:
            drawing = self.drawing(part)
            for anchor in bar.ANCHOR.finditer(drawing):
                if re.search(r'name="(NavBar|NavBarTop|NavBarHide|NavBarShow)"', anchor.group(0)):
                    self.assertIn('fPrintsWithSheet="0"', anchor.group(0), name)
            ids = re.findall(r'<xdr:cNvPr id="(\d+)"', drawing)
            self.assertEqual(len(ids), len(set(ids)), name)

    def test_the_links_are_internal_and_need_no_macro(self) -> None:
        for name, part in self.sheets:
            found = bar.drawing_of(self.package, part)
            assert found is not None
            rels = bar.relationships(self.package.text(bar.rels_path(found[0])))
            targets = [target for kind, target in rels.values() if kind == bar.REL_HYPERLINK]
            self.assertEqual(len(targets), len(TAB_ORDER) - 1, name)
            for target in targets:
                self.assertRegex(target, r"^#'[^']+'!A1$", name)


class DrawingTests(unittest.TestCase):
    def setUp(self) -> None:
        self.directory = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.directory)
        self.path = Path(self.directory) / "t.xlsx"
        shutil.copy(TEMPLATE, self.path)

    def test_drawing_again_changes_nothing(self) -> None:
        tips = {"Params": "Parameters"}
        bar.draw(self.path, tips)
        before = bar.Package(self.path).entries
        bar.draw(self.path, tips)
        after = bar.Package(self.path).entries
        self.assertEqual(before, after)

    def test_a_sheet_that_loses_its_bar_is_reported(self) -> None:
        package = bar.Package(self.path)
        _, part = bar.sheets_of(package)[1]
        found = bar.drawing_of(package, part)
        assert found is not None
        package.put(found[0], package.text(found[0]).replace('name="NavBarHide"', 'name="Other"'))
        broken = Path(self.directory) / "root"
        (broken / "src/workbook").mkdir(parents=True)
        package.write(broken / bar.TEMPLATE)
        shutil.copy(ROOT / bar.MAIN_MODULE, broken / bar.MAIN_MODULE)
        self.assertTrue(any("NavBarHide missing" in problem for problem in bar.problems(broken)))

    def test_sections_that_do_not_list_the_sheets_are_refused(self) -> None:
        original = bar.SECTIONS
        bar.SECTIONS = original[:-1]
        self.addCleanup(setattr, bar, "SECTIONS", original)
        with self.assertRaises(ValueError):
            bar.draw(self.path, {})

    def test_a_bar_drawn_on_the_cover_is_reported(self) -> None:
        package = bar.Package(self.path)
        cover, home = bar.sheets_of(package)[0][1], bar.sheets_of(package)[1][1]
        home_rels = bar.rels_path(home)
        package.put(bar.rels_path(cover), package.text(home_rels))
        package.put(cover, package.text(cover).replace("</worksheet>", '<drawing r:id="rId900"/></worksheet>'))
        broken = Path(self.directory) / "root"
        (broken / "src/workbook").mkdir(parents=True)
        package.write(broken / bar.TEMPLATE)
        shutil.copy(ROOT / bar.MAIN_MODULE, broken / bar.MAIN_MODULE)
        self.assertIn("Cover: carries a drawing, but has no navigation bar", bar.problems(broken))

    def test_a_template_without_the_frozen_margin_is_refused(self) -> None:
        sheet = '<sheetViews><sheetView><pane ySplit="3" state="frozen"/></sheetView></sheetViews>'
        with self.assertRaises(ValueError):
            bar.frozen_panes(sheet)

    def test_the_package_is_a_zip_with_the_same_parts(self) -> None:
        with zipfile.ZipFile(self.path) as package:
            self.assertEqual(len(package.namelist()), len(set(package.namelist())))


class ModuleTests(unittest.TestCase):
    def test_m_main_names_the_shapes_as_the_tool_draws_them(self) -> None:
        self.assertEqual(bar.module_problems(ROOT), [])


if __name__ == "__main__":
    unittest.main()
