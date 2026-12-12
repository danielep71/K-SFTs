"""Tests of the FX table of Params in the workbook template (#397).

The rates are quoted as the market quotes them: units of each currency per 1 unit of the reporting currency. The
template lists the euro and the currencies of the ECB reference rates of the demo portfolio, with a Pair label, and
spare input rows below them, unlocked and validated, so that a currency can be added with the sheet protected.
Download prices writes the rates from the source chosen beside it; hidden cells keep the date, the source and the
fingerprint of the rates it wrote, and a stamp states them.
The rebase, Download prices and the fingerprint read the rows of the table as a run reads them, past a currency cell
that holds a worksheet error.
"""

from __future__ import annotations

import json
import re
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree

from test_template_buttons import sheet_parts

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "src" / "workbook" / "SFT_Template.xlsx"
DEMO = ROOT / "tests" / "derivations" / "prototype" / "demo-portfolio.json"
CONFIG = ROOT / "src" / "core" / "CORE_Config.bas"
MAIN_MODULE = ROOT / "src" / "workbook" / "M_Main.bas"
THIS_WORKBOOK = ROOT / "src" / "workbook" / "ThisWorkbook.cls"
MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
HEADERS = ["Currency Code", "Currency Description", "Units of ccy per 1 unit of reporting ccy", "Pair"]


def column_row(ref: str) -> tuple[str, int]:
    match = re.fullmatch(r"([A-Z]+)(\d+)", ref)
    assert match, ref
    return match.group(1), int(match.group(2))


class FxTableTests(unittest.TestCase):
    sheet: ElementTree.Element
    workbook: str
    locked: list[bool]
    cells: dict[str, tuple[str | None, int]]
    header: int
    fx: dict[str, float]

    @classmethod
    def setUpClass(cls) -> None:
        with zipfile.ZipFile(TEMPLATE) as package:
            workbook = package.read("xl/workbook.xml").decode("utf-8")
            strings = [re.sub("<[^>]+>", "", item) for item in
                       re.findall(r"<si>(.*?)</si>", package.read("xl/sharedStrings.xml").decode("utf-8"), re.S)]
            styles = ElementTree.fromstring(package.read("xl/styles.xml"))
            cls.sheet = ElementTree.fromstring(package.read(sheet_parts(package)["Params"]))
        cls.workbook = workbook
        cls.locked = []
        xfs = styles.find(MAIN + "cellXfs")
        assert xfs is not None
        for xf in xfs:
            protection = xf.find(MAIN + "protection")
            cls.locked.append(protection is None or protection.attrib.get("locked", "1") != "0")
        cls.cells = {}
        for cell in cls.sheet.iter(MAIN + "c"):
            value = cell.findtext(MAIN + "v")
            formula = cell.findtext(MAIN + "f")
            if cell.attrib.get("t") == "s" and value is not None:
                value = strings[int(value)]
            cls.cells[cell.attrib["r"]] = (formula and "=" + formula or value, int(cell.attrib.get("s", "0")))
        top = re.search(r"<definedName name=\"FX_Table\">'?Params'?!\$C\$(\d+)<", workbook)
        assert top is not None
        cls.header = int(top.group(1))
        cls.fx = json.loads(DEMO.read_text())["fx"]

    def test_the_headers_are_those_the_engine_reads(self) -> None:
        found = [self.cells.get(f"{column}{self.header}", (None, 0))[0] for column in "CDEF"]
        self.assertEqual(found, HEADERS)
        config = CONFIG.read_bytes().decode("cp1252")
        self.assertIn(f'FX_HEADERS         As String = "{HEADERS[0]}||{HEADERS[2]}"', config)

    def test_the_rates_are_market_quotes_of_the_demo_portfolio(self) -> None:
        for offset, (code, rate) in enumerate(self.fx.items(), 1):
            row = self.header + offset
            self.assertEqual(self.cells[f"C{row}"][0], code)
            self.assertEqual(float(self.cells[f"E{row}"][0] or "nan"), rate, code)
        self.assertEqual(self.fx["EUR"], 1)
        self.assertGreater(self.fx["USD"], 1)  # EUR/USD above 1: units of USD per 1 EUR, not the inverse

    def test_every_row_has_a_pair_label(self) -> None:
        row = self.header + 1
        self.assertEqual(self.cells[f"F{row}"][0], f'=IF($C{row}="","",ReportingCcy&"/"&$C{row})')

    def test_the_spare_rows_are_unlocked_and_validated(self) -> None:
        validations = {item.attrib.get("promptTitle"): item.attrib["sqref"]
                       for item in self.sheet.iter(MAIN + "dataValidation")}
        _, last = column_row(validations["Currency"].split(":")[1])
        self.assertEqual(validations["FX rate"], f"E{self.header + 1}:E{last}")
        spare = self.header + len(self.fx) + 1
        self.assertGreater(last, spare)
        for row in range(self.header + 1, last + 1):
            for column in "CDE":
                cell = self.cells.get(f"{column}{row}")
                self.assertIsNotNone(cell, f"{column}{row}")
                assert cell is not None
                self.assertFalse(self.locked[cell[1]], f"{column}{row} is locked")

    def named(self, name: str) -> tuple[str, int]:
        found = re.search(rf"<definedName name=\"{name}\">'?Params'?!\$([A-Z]+)\$(\d+)<", self.workbook)
        assert found is not None, name
        return found.group(1), int(found.group(2))

    def test_the_source_of_the_rates_is_chosen_beside_the_button(self) -> None:
        title = self.header - 1  # the row of the FX rates title, where the button sits
        self.assertEqual(self.named("FX_Source"), ("D", title))
        self.assertEqual(self.cells[f"D{title}"][0], "Closing price")
        self.assertFalse(self.locked[self.cells[f"D{title}"][1]])
        lists = {item.attrib["sqref"]: item.findtext(MAIN + "formula1")
                 for item in self.sheet.iter(MAIN + "dataValidation")}
        self.assertEqual(lists[f"D{title}"], '"Closing price,ECB reference rate"')

    def test_hidden_cells_keep_the_date_the_source_and_the_fingerprint_of_the_download(self) -> None:
        title = self.header - 1
        self.assertEqual(self.named("FX_PriceDate"), ("AQ", title - 2))
        self.assertEqual(self.named("FX_PriceSource"), ("AQ", title - 1))
        self.assertEqual(self.named("FX_PriceFingerprint"), ("AQ", title))
        self.assertEqual(self.cells[f"AQ{title - 2}"][0], "46295")  # 2026-09-30, the reporting date of the demo
        self.assertEqual(self.cells[f"AQ{title - 1}"][0], "ECB reference rate")  # the demo rates are ECB fixings
        self.assertIsNone(self.cells.get(f"AQ{title}", (None, 0))[0])  # no download yet: the rates are Manual
        hidden = [(int(col.attrib["min"]), int(col.attrib["max"])) for col in self.sheet.iter(MAIN + "col")
                  if col.attrib.get("hidden") == "1"]
        for column in (43, 44):  # AQ, and AR, the scratch column of the price formulas
            self.assertTrue(any(low <= column <= high for low, high in hidden), column)
        self.assertFalse([ref for ref in self.cells if ref.startswith("AR")])  # no price formula in the template

    def test_a_stamp_states_the_source_and_the_date_of_the_rates(self) -> None:
        title = self.header - 1
        formula = self.cells[f"G{title}"][0] or ""
        self.assertIn('IF(FX_PriceSource="ECB reference rate","ECB reference rates of ","Closing prices of ")',
                      formula)
        self.assertIn('TEXT(MONTH(FX_PriceDate),"00")', formula)  # no locale-bound date format
        value = self.sheet.find(f'.//{MAIN}c[@r="G{title}"]/{MAIN}v')
        assert value is not None
        self.assertEqual(value.text, "ECB reference rates of 2026-09-30")

    def test_the_names_and_the_sources_are_those_the_macros_read(self) -> None:
        config = CONFIG.read_bytes().decode("cp1252")
        for constant in ('NM_FX_SOURCE       As String = "FX_Source"', 'NM_FX_PRICE_DATE   As String = "FX_PriceDate"',
                         'NM_FX_PRICE_SRC    As String = "FX_PriceSource"',
                         'NM_FX_PRICE_FP     As String = "FX_PriceFingerprint"',
                         'FX_SOURCE_CLOSING  As String = "Closing price"',
                         'FX_SOURCE_ECB      As String = "ECB reference rate"', 'FX_SOURCE_MANUAL   As String = "Manual"',
                         "FX_COL_PRICE       As Long = 41"):  # AR is 41 columns right of the code column C
            self.assertIn(constant, config)

    def test_the_ecb_is_asked_over_https_with_currency_codes_and_dates_only(self) -> None:
        config = CONFIG.read_bytes().decode("cp1252")
        self.assertIn('ECB_EXR_URL        As String = "https://data-api.ecb.europa.eu/service/data/EXR/D."', config)
        main = MAIN_MODULE.read_bytes().decode("cp1252")
        url = main[main.index("Public Function EcbRequestUrl("):]
        url = url[: url.index("End Function")]
        self.assertIn('ECB_EXR_URL & VBA.Join(Codes, "+") & ".EUR.SP00.A?startPeriod="', url)
        self.assertIn('"&format=csvdata&detail=dataonly"', url)
        self.assertIn('Codes(PairIndex) Like "[A-Z][A-Z][A-Z]"', main)  # only codes go into the request
        self.assertIn('VBA.CreateObject("MSXML2.XMLHTTP.6.0")', main)
        self.assertIn('VBA.LCase$(VBA.Left$(Url, 8)) <> "https://"', main)
        self.assertIn('VBA.CallByName PriceCell, "Formula2", VbLet', main)  # late bound: it compiles in any Excel

    def test_a_save_or_a_close_stops_a_running_lookup(self) -> None:
        events = THIS_WORKBOOK.read_bytes().decode("cp1252")
        for event in ("Private Sub Workbook_BeforeSave(", "Private Sub Workbook_BeforeClose("):
            body = events[events.index(event):]
            self.assertIn("M_Main.CancelPriceLookup", body[: body.index("End Sub")], event)

    def test_download_prices_and_the_fingerprint_read_past_a_currency_error(self) -> None:
        # As the rebase: a row below a currency error must be priced, and an edit of it must change the fingerprint.
        main = re.sub(r" _\n\s*", " ", MAIN_MODULE.read_text(encoding="cp1252"))
        rows = main[main.index("Private Function FxTableRows("):]
        rows = rows[: rows.index("End Function")]
        self.assertIn("Do While Not CORE_Util.IsBlankCell(Header.Offset(FxTableRows + 1, 0).Value) Or "
                      "VBA.IsError(Header.Offset(FxTableRows + 1, 0).Value)", rows)
        engine = (ROOT / "src" / "core" / "CORE_Engine.bas").read_text(encoding="cp1252")
        block = engine[engine.index("Private Function FxBlockText("):]
        block = block[: block.index("End Function")]
        self.assertIn("Do While Not IsBlankCell(Header.Offset(RowIndex, 0).Value) Or "
                      "IsError(Header.Offset(RowIndex, 0).Value)", block)

    def test_a_closing_price_lookup_refuses_an_edited_table_and_waits_by_the_clock(self) -> None:
        # STOCKHISTORY does not run in LibreOffice, so the source is checked: the lookup keeps the fingerprint of the
        # FX table when it starts and refuses the prices when any cell of it changed, so a rate typed while waiting
        # is never written over; the silent wait counts by Now, since Timer starts again at midnight.
        main = re.sub(r" _\n\s*", " ", MAIN_MODULE.read_text(encoding="cp1252"))
        start = main[main.index("Private Function StartPriceLookup("):]
        self.assertIn("mPriceStartPrint = CORE_Engine.FxTableFingerprint()", start[: start.index("End Function")])
        finish = main[main.index("Private Function FinishPriceLookup("):]
        finish = finish[: finish.index("End Function")]
        check = finish.index("If CORE_Engine.FxTableFingerprint() <> mPriceStartPrint Then Changed = True")
        self.assertLess(check, finish.index("WRITE THEM ALL") if "WRITE THEM ALL" in finish
                        else finish.index("WRITE THE RATES"))
        wait = main[main.index("Private Function LookUpClosingPrices("):]
        wait = wait[: wait.index("End Function")]
        self.assertIn("Do While PricesPending() And VBA.Now < Deadline", wait)
        self.assertNotIn("VBA.Timer", wait)

    def test_a_failed_download_puts_back_each_rate_as_entered(self) -> None:
        # A rate may be a formula: every snapshot of Download prices keeps Formula and puts Formula back, as the
        # rebase does, so a failure never leaves a constant where a formula was.
        main = MAIN_MODULE.read_text(encoding="cp1252")
        for kept in ("Kept(Count) = Header.Offset(RowIndex, FX_COL_RATE).Formula",
                     "ReportKept = Header.Offset(RowIndex, FX_COL_RATE).Formula",
                     "Header.Offset(PairRows(PairIndex), FX_COL_RATE).Formula = Kept(PairIndex)",
                     "Header.Offset(ReportRow, FX_COL_RATE).Formula = ReportKept",
                     "mPriceKept(mPriceCount) = mPriceHeader.Offset(RowIndex, FX_COL_RATE).Formula",
                     "mPriceReportKept = mPriceHeader.Offset(RowIndex, FX_COL_RATE).Formula",
                     "mPriceHeader.Offset(mPriceRows(PairIndex), FX_COL_RATE).Formula = mPriceKept(PairIndex)",
                     "mPriceHeader.Offset(mPriceReportRow, FX_COL_RATE).Formula = mPriceReportKept"):
            self.assertIn(kept, main)
        self.assertNotRegex(main, r"Kept\w*(\(\w+\))? = \w*Header\.Offset\([^)]*FX_COL_RATE\)\.Value2")


if __name__ == "__main__":
    unittest.main()
