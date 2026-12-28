"""Tests of cover_sheet.py: the committed Cover passes, it is built the same way every time, and each departure
from it is reported (#423)."""

from __future__ import annotations

import re
import shutil
import tempfile
import unittest
import zipfile
from collections.abc import Callable
from pathlib import Path

import cover_sheet
import navigation_bar

ROOT = Path(__file__).resolve().parents[1]
COVER_PART = "xl/worksheets/sheet1.xml"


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


class CommittedCoverTest(unittest.TestCase):
    def test_the_committed_template_passes(self) -> None:
        self.assertEqual(cover_sheet.problems(ROOT), [])

    def test_the_cover_is_the_first_sheet_and_the_template_opens_on_it(self) -> None:
        cover = cover_sheet.Cover(ROOT)
        self.assertEqual(cover.sheets[0][0], "Cover")
        self.assertEqual(cover.part, COVER_PART)
        view = cover.workbook.find(f"{cover_sheet.MAIN}bookViews/{cover_sheet.MAIN}workbookView")
        assert view is not None
        self.assertEqual(view.attrib.get("activeTab", "0"), "0")

    def test_the_cover_carries_no_bar_and_is_listed_in_the_start_section(self) -> None:
        self.assertFalse(cover_sheet.Cover(ROOT).drawing)
        self.assertIn("Cover", navigation_bar.NO_BAR)
        self.assertEqual(navigation_bar.SECTIONS[0][1][0], "Cover")

    def test_the_key_facts_are_formulas_of_workbook_names_only(self) -> None:
        cover = cover_sheet.Cover(ROOT)
        for index, (caption, formula, _) in enumerate(cover_sheet.STATUS):
            with self.subTest(caption):
                self.assertEqual(cover.cells[(cover_sheet.STATUS_ROW + cover_sheet.SPAN * index,
                                              cover_sheet.VALUE_FIRST)],
                                 (formula, "formula"))
                # No figure of its own: a number appears only as a position or a length within a text function
                self.assertNotRegex(re.sub(r'"[^"]*"|(LEFT|MID)\([^)]*\)', "", formula), r"\d")
        self.assertIn('Home_State="COMPLETED"', cover_sheet.STATUS[4][1])
        self.assertIn('"No run yet"', cover_sheet.STATUS[3][1])

    def test_only_the_entity_and_the_classification_are_unlocked(self) -> None:
        cover = cover_sheet.Cover(ROOT)
        fields = {(row, column) for row in range(cover_sheet.FIELD_ROW, 53)
                  for column in range(cover_sheet.FIELD_FIRST, cover_sheet.FIELD_LAST + 1)}
        self.assertEqual(cover.unlocked, fields)

    def test_the_names_refer_to_the_cover(self) -> None:
        names = cover_sheet.Cover(ROOT).names
        self.assertEqual(names["Cover_Notice"], "'Cover'!$C$2")
        self.assertEqual(names["Cover_Status"], "'Cover'!$P$27:$AX$38")
        self.assertEqual(names["Cover_Entity"], "'Cover'!$K$49:$AN$50")
        self.assertEqual(names["Cover_Classification"], "'Cover'!$K$51:$AN$52")

    def test_the_vba_names_the_notice_as_the_template(self) -> None:
        config = (ROOT / "src/core/CORE_Config.bas").read_bytes().decode("cp1252")
        self.assertRegex(config, r'Public Const NM_COVER_NOTICE As String = "Cover_Notice"')
        self.assertRegex(config, r'Public Const SH_COVER\s+As String = "Cover"')
        self.assertRegex(config, r'Public Const SH_SUMMARIES\s+As String = "ReconSummary,Dashboard,Home,Cover"')


class MosaicTest(unittest.TestCase):
    def test_the_mosaic_is_the_design_cell_by_cell(self) -> None:
        cells = cover_sheet.mosaic(ROOT)
        self.assertEqual(len(cells), 12045)
        self.assertEqual(len(set(cells.values())), 357)
        self.assertEqual(cells[(1, 52)], "FEFEFE")
        self.assertNotIn("FFFFFF", cells.values())

    def test_the_mosaic_stays_right_of_the_text_and_on_the_page(self) -> None:
        cells = cover_sheet.mosaic(ROOT)
        rows, columns = {row for row, _ in cells}, {column for _, column in cells}
        self.assertEqual((min(columns), max(columns)), (cover_sheet.MOSAIC_LEFT, cover_sheet.MOSAIC_RIGHT))
        self.assertEqual((min(rows), max(rows)), (cover_sheet.MOSAIC_TOP, cover_sheet.MOSAIC_BOTTOM))
        self.assertGreater(cover_sheet.MOSAIC_LEFT, cover_sheet.TEXT_LAST + 1)
        self.assertLessEqual(cover_sheet.MOSAIC_RIGHT, cover_sheet.LAST_COLUMN)
        self.assertLessEqual(cover_sheet.MOSAIC_BOTTOM, cover_sheet.LAST_ROW)

    def test_the_template_holds_the_mosaic_but_in_the_row_of_the_notice(self) -> None:
        fills = cover_sheet.Cover(ROOT).fills
        notice = {position: colour for position, colour in fills.items() if position[0] == cover_sheet.NOTICE_ROW}
        self.assertEqual(set(notice.values()), {cover_sheet.NOTICE_FILL[1:]})
        expected = {position: colour for position, colour in cover_sheet.mosaic(ROOT).items()
                    if position[0] != cover_sheet.NOTICE_ROW}
        self.assertEqual({position: colour for position, colour in fills.items()
                          if position[0] != cover_sheet.NOTICE_ROW}, expected)

    def test_a_run_that_is_not_a_run_is_refused(self) -> None:
        folder = Path(tempfile.mkdtemp(prefix="mosaic-"))
        self.addCleanup(shutil.rmtree, folder)
        (folder / cover_sheet.MOSAIC_FILE).parent.mkdir(parents=True)
        (folder / cover_sheet.MOSAIC_FILE).write_text("# comment\n3 52:ABCDEF*2 54:zzzzzz\n", encoding="utf-8")
        with self.assertRaisesRegex(ValueError, r"cover-mosaic.txt:2: not a run: '54:zzzzzz'"):
            cover_sheet.mosaic(folder)


class DepartureTest(unittest.TestCase):
    def setUp(self) -> None:
        self.folder = Path(tempfile.mkdtemp(prefix="cover-"))
        self.addCleanup(shutil.rmtree, self.folder)
        for path in (cover_sheet.TEMPLATE, cover_sheet.VERSION_FILE, cover_sheet.MOSAIC_FILE):
            (self.folder / path).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy(ROOT / path, self.folder / path)

    def assertProblem(self, text: str) -> None:
        found = cover_sheet.problems(self.folder)
        self.assertTrue(any(text in problem for problem in found), found)

    def test_a_version_that_moved_on_makes_the_label_stale(self) -> None:
        (self.folder / cover_sheet.VERSION_FILE).write_text("9.9.9\n", encoding="utf-8")
        self.assertProblem("Cover!C15: must read 'K-SFTs   \u00b7   VERSION 9.9.9'")

    def test_a_text_changed_by_hand_is_reported(self) -> None:
        rewrite(self.folder / cover_sheet.TEMPLATE, "xl/sharedStrings.xml",
                lambda xml: xml.replace(f"<t>{cover_sheet.SUBTITLE}</t>", "<t>Another subtitle</t>", 1))
        self.assertProblem(f"Cover!C21: must read {cover_sheet.SUBTITLE!r}")

    def test_a_key_fact_typed_over_its_formula_is_reported(self) -> None:
        rewrite(self.folder / cover_sheet.TEMPLATE, COVER_PART,
                lambda xml: re.sub(r'<c r="P33"([^>]*)><f>.*?</f>', r'<c r="P33"\1><f>"COMPLETED"</f>', xml, count=1))
        self.assertProblem("Cover!P33: the Last run must be the formula")

    def test_a_link_to_another_place_is_reported(self) -> None:
        rewrite(self.folder / cover_sheet.TEMPLATE, COVER_PART,
                lambda xml: xml.replace("location=\"'README'!A1\"", "location=\"'Gone'!A1\"", 1))
        self.assertProblem("Cover!C45: must link to README!A1")

    def test_a_missing_name_of_the_key_facts_is_reported(self) -> None:
        rewrite(self.folder / cover_sheet.TEMPLATE, "xl/workbook.xml",
                lambda xml: re.sub(r'<definedName name="Dashboard_Valid">[^<]*</definedName>', "", xml, count=1))
        self.assertProblem("the key facts read the workbook name Dashboard_Valid, which is missing")

    def test_a_fill_of_the_mosaic_changed_by_hand_is_reported(self) -> None:
        mosaic = self.folder / cover_sheet.MOSAIC_FILE
        mosaic.parent.mkdir(parents=True, exist_ok=True)
        text = (ROOT / cover_sheet.MOSAIC_FILE).read_text(encoding="utf-8")
        mosaic.write_text(text.replace("\n40 ", "\n40 51:123456 ", 1), encoding="utf-8")
        self.assertProblem("Cover!AY40: filled with nothing, the mosaic of tools/cover-mosaic.txt has 123456")

    def test_a_template_opening_on_another_sheet_is_reported(self) -> None:
        rewrite(self.folder / cover_sheet.TEMPLATE, "xl/workbook.xml",
                lambda xml: xml.replace("<workbookView ", '<workbookView activeTab="1" ', 1))
        self.assertProblem("the template must open on Cover")


class BuilderTest(unittest.TestCase):
    def test_the_builder_writes_the_cover_first_and_skips_its_print_setup_and_shapes(self) -> None:
        source = (ROOT / "tools/build_template.py").read_text(encoding="utf-8")
        self.assertIn('TAB_ORDER = ["Cover", "Home",', source)
        self.assertIn("cover_sheet.write(wb, SHEETS[\"Cover\"]", source)
        self.assertEqual(source.count("if sheet_name == cover_sheet.SHEET:"), 2)
        self.assertIn('"Cover": "shCover"', source)


if __name__ == "__main__":
    unittest.main()
