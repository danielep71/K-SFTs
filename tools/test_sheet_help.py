"""Tests of the Help button of every sheet.

Every Help button runs M_Main.ShowSheetHelp, which shows the text M_Main.SheetHelpText gives for the sheet's code
name. These tests check that every sheet of the template has a text, that no text is for a sheet that does not
exist, and that each text fits a message box (under 1,000 characters).
"""

from __future__ import annotations

import re
import unittest
import zipfile

from test_template_buttons import MAIN_MODULE, TEMPLATE, sheet_parts

LIMIT = 1000
TOKEN = re.compile(r'"((?:[^"]|"")*)"|(vbLf)|(Text)|(vbNullString)')


def help_texts() -> dict[str, str]:
    """The text of each Case of SheetHelpText, built as the VBA builds it."""
    source = MAIN_MODULE.read_bytes().decode("cp1252").replace("\r\n", "\n")
    body = re.search(r"Private Function SheetHelpText\(.*?\n    Select Case CodeName\n(.*?)\n        End Select",
                     source.replace("\n        Select Case", "\n    Select Case"), re.S)
    assert body is not None, "SheetHelpText not found"
    texts: dict[str, str] = {}
    current = ""
    for statement in re.sub(r"& _\n\s*", "& ", body.group(1)).split("\n"):
        line = statement.strip()
        case = re.fullmatch(r'Case "(\w+)"', line)
        if case:
            current = case.group(1)
            texts[current] = ""
        elif line == "Case Else":
            current = ""
        elif line.startswith("Text = ") and current:
            built = ""
            for literal, linefeed, previous, _ in TOKEN.findall(line[len("Text = "):]):
                if linefeed:
                    built += "\n"
                elif previous:
                    built += texts[current]
                elif literal:
                    built += literal.replace('""', '"')
            texts[current] = built
    return texts


class SheetHelpTests(unittest.TestCase):
    texts = help_texts()

    def test_every_sheet_of_the_template_has_a_help_text(self) -> None:
        with zipfile.ZipFile(TEMPLATE) as package:
            code_names = set()
            for part in sheet_parts(package).values():
                match = re.search(r'<sheetPr[^>]*codeName="(\w+)"', package.read(part).decode("utf-8"))
                assert match is not None, part
                code_names.add(match.group(1))
        self.assertEqual(set(self.texts), code_names)

    def test_every_text_has_content_and_fits_a_message_box(self) -> None:
        for code_name, text in self.texts.items():
            self.assertGreater(len(text), 40, code_name)
            self.assertLess(len(text), LIMIT, f"{code_name}: {len(text)} characters")

    def test_a_text_is_not_one_of_two_cases(self) -> None:
        self.assertEqual(len(set(self.texts.values())), len(self.texts))

    def test_the_macro_is_public_and_reads_the_active_sheets_code_name(self) -> None:
        source = MAIN_MODULE.read_bytes().decode("cp1252")
        self.assertRegex(source, r"\nPublic Sub ShowSheetHelp\(\)\r?\n")
        self.assertIn("SheetHelpText(Sheet.CodeName)", source)


if __name__ == "__main__":
    unittest.main()
