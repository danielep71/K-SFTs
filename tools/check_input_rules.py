#!/usr/bin/env python3
"""Check the input rules of the workbook template against tools/input_rules.py (#372).

Reads src/workbook/SFT_Template.xlsx as XML and checks the input sheets
(NettingSets, Transactions, Params):

- every shading rule of tools/input_rules.py is a conditional format of its column, by
  formula, with the shading of input_rules.SHADE, and the input sheets hold no other
  conditional format;
- the Checks message each rule cites is one that src/core/CORE_Engine.bas writes;
- every input column the engine reads has a data validation with an input message on each
  of its rows, and a column with a closed list or a domain a rule with an error message;
  every parameter of Params too, and the error message of a parameter with a regulatory
  value gives it;
- no formula of a conditional format or a data validation of the input sheets is longer
  than Excel's dialogs take (input_rules.FORMULA_LIMIT characters);
- no formula of a conditional format, on any sheet, refers to another sheet or holds an array
  constant, which keep Excel from opening the workbook, and the workbook names the rules read another
  sheet through (input_rules.range_names) refer to their tables.

Static: Excel is not run. Whether the shading matches what the engine rejects is checked by
tools/run_scenarios.py, in LibreOffice, after every workbook scenario.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from collections.abc import Sequence
from pathlib import Path
from xml.etree import ElementTree

import input_rules
from check_sheet_layout import MAIN, sheet_parts
from vba_lexer import Finding, report

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = "src/workbook/SFT_Template.xlsx"
ENGINE = "src/core/CORE_Engine.bas"
TABLES = "tests/derivations/prototype/regulatory-tables.json"
RULES = "tools/input_rules.py"
INPUT_SHEETS = ("NettingSets", "Transactions", "Params")
REFERENCE = re.compile(r"^'?([^'!]+)'?!\$([A-Z]+)\$(\d+)$")
AREA = re.compile(r"^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$")
Box = tuple[int, int, int, int]  # first column, first row, last column, last row


def column_number(letters: str) -> int:
    number = 0
    for letter in letters:
        number = number * 26 + ord(letter) - 64
    return number


def boxes(sqref: str) -> list[Box]:
    """The rectangles of a sqref such as "C7:C206 E6"."""
    found: list[Box] = []
    for part in sqref.split():
        match = AREA.match(part)
        if match:
            first, row, last, end = match.groups()
            found.append((column_number(first), int(row), column_number(last or first), int(end or row)))
    return found


def covered(column: str, rows: input_rules.Rows, areas: Sequence[Box]) -> bool:
    """Whether every cell of column on rows lies in one of areas."""
    number = column_number(column)
    spans = sorted((top, bottom) for left, top, right, bottom in areas if left <= number <= right)
    reached = rows.first - 1
    for top, bottom in spans:
        if top > reached + 1:
            break
        reached = max(reached, bottom)
    return reached >= rows.last


def defined_names(package: zipfile.ZipFile) -> dict[str, tuple[str, str, int]]:
    """Workbook name: sheet, column and row of the single cell it names."""
    workbook = ElementTree.fromstring(package.read("xl/workbook.xml"))
    found: dict[str, tuple[str, str, int]] = {}
    for item in workbook.iter(MAIN + "definedName"):
        match = REFERENCE.match(item.text or "")
        if match and "localSheetId" not in item.attrib:
            found[item.attrib["name"]] = (match.group(1), match.group(2), int(match.group(3)))
    return found


def range_names(package: zipfile.ZipFile) -> dict[str, str]:
    """Workbook name: what it refers to, without quotes, for the names of the whole workbook."""
    workbook = ElementTree.fromstring(package.read("xl/workbook.xml"))
    return {item.attrib["name"]: (item.text or "").replace("'", "")
            for item in workbook.iter(MAIN + "definedName") if "localSheetId" not in item.attrib}


def excel_problem(formula: str) -> str | None:
    """Why Excel would not open a conditional format with this formula, if it would not."""
    if "!" in formula:
        return "refers to another sheet (use a workbook name)"
    if "{" in formula:
        return "holds an array constant"
    return None


def check_openable(package: zipfile.ZipFile, parts: dict[str, str], findings: list[Finding]) -> None:
    """Report a conditional format, on any sheet, that would keep Excel from opening the workbook."""
    for name, part in parts.items():
        for item in ElementTree.fromstring(package.read(part)).iter(MAIN + "conditionalFormatting"):
            for formula in item.iter(MAIN + "formula"):
                problem = excel_problem(formula.text or "")
                if problem:
                    findings.append(Finding(TEMPLATE, None, f"{name}!{item.attrib.get('sqref', '?')}: a conditional "
                                            f"format {problem}, which keeps Excel from opening the workbook"))


def geometry(names: dict[str, tuple[str, str, int]], root: Path) -> input_rules.Geometry:
    """Where the input tables are, from the names of their headers and the sizes they are built with."""
    tables = json.loads((root / TABLES).read_text(encoding="utf-8"))

    def below(name: str, size: int) -> input_rules.Rows:
        row = names[name][2]
        return input_rules.Rows(row + 1, row + size)

    return input_rules.Geometry(
        netting_sets=below("NettingSets_Header", input_rules.NS_ROWS),
        transactions=below("Transactions_Header", input_rules.TX_ROWS),
        haircuts=below("HC_Table", len(tables["haircuts"])),
        risk_weights=below("RW_Table", len(tables["risk_weights"])),
        fx=below("FX_Table", input_rules.FX_ROWS))


def shade_formats(package: zipfile.ZipFile) -> list[tuple[str, str]]:
    """Fill and font color of each differential format (dxf), in order."""
    styles = ElementTree.fromstring(package.read("xl/styles.xml"))
    found: list[tuple[str, str]] = []
    for dxf in styles.iter(MAIN + "dxf"):
        fill = dxf.find(f"{MAIN}fill/{MAIN}patternFill/{MAIN}bgColor")
        font = dxf.find(f"{MAIN}font/{MAIN}color")
        found.append(((fill.attrib.get("rgb", "") if fill is not None else "")[-6:],
                      (font.attrib.get("rgb", "") if font is not None else "")[-6:]))
    return found


def check_shading(name: str, sheet: ElementTree.Element, expected: Sequence[input_rules.Rule],
                  formats: Sequence[tuple[str, str]], findings: list[Finding]) -> int:
    wanted = {(rule.cells, rule.at(rule.rows.first)): rule for rule in expected}
    shade = (input_rules.SHADE["bg_color"].lstrip("#").upper(), input_rules.SHADE["font_color"].lstrip("#").upper())
    seen = 0
    for block in sheet.iter(MAIN + "conditionalFormatting"):
        cells = block.attrib.get("sqref", "?")
        for item in block.iter(MAIN + "cfRule"):
            formula = item.find(MAIN + "formula")
            text = formula.text if formula is not None and formula.text else ""
            rule = wanted.pop((cells, text), None)
            if item.attrib.get("type") != "expression" or rule is None:
                findings.append(Finding(TEMPLATE, None, f"{name}!{cells}: a conditional format not listed in "
                                        f"{RULES}: {text[:80]!r}"))
                continue
            seen += 1
            dxf = int(item.attrib.get("dxfId", "-1"))
            if not 0 <= dxf < len(formats) or tuple(part.upper() for part in formats[dxf]) != shade:
                findings.append(Finding(TEMPLATE, None, f"{name}!{cells}: rule {rule.id} must shade with "
                                        f"{input_rules.SHADE}"))
            if len(text) > input_rules.FORMULA_LIMIT:
                findings.append(Finding(TEMPLATE, None, f"{name}!{cells}: the formula of rule {rule.id} is longer "
                                        f"than {input_rules.FORMULA_LIMIT} characters"))
    for rule in wanted.values():
        findings.append(Finding(TEMPLATE, None, f"{name}!{rule.cells}: rule {rule.id} of {RULES} is missing"))
    return seen


def check_validations(name: str, sheet: ElementTree.Element, columns: Sequence[input_rules.Validated],
                      parameters: Sequence[tuple[str, str, int]], findings: list[Finding]) -> int:
    prompted: list[Box] = []
    ruled: list[Box] = []
    errors: dict[tuple[str, int], str] = {}
    for item in sheet.iter(MAIN + "dataValidation"):
        areas = boxes(item.attrib.get("sqref", ""))
        formula = item.find(MAIN + "formula1")
        if formula is not None and len(formula.text or "") > input_rules.FORMULA_LIMIT:
            findings.append(Finding(TEMPLATE, None, f"{name}!{item.attrib.get('sqref')}: a validation formula is "
                                    f"longer than {input_rules.FORMULA_LIMIT} characters"))
        if item.attrib.get("promptTitle") and item.attrib.get("prompt"):
            prompted.extend(areas)
        if item.attrib.get("type", "none") != "none" and item.attrib.get("errorTitle") and item.attrib.get("error"):
            ruled.extend(areas)
            for left, top, _, _ in areas:
                errors[(chr(64 + left), top)] = item.attrib["error"]
    for column in columns:
        where = f"{name}!{column.column}{column.rows.first}:{column.column}{column.rows.last}"
        if not covered(column.column, column.rows, prompted):
            findings.append(Finding(TEMPLATE, None, f"{where}: {column.label} needs a validation with an input "
                                    "message on every row"))
        elif column.rule and not covered(column.column, column.rows, ruled):
            findings.append(Finding(TEMPLATE, None, f"{where}: {column.label} needs a validation rule with an "
                                    "error message on every row"))
    for code, letter, row in parameters:
        cell = input_rules.Rows(row, row)
        if not covered(letter, cell, ruled) or not covered(letter, cell, prompted):
            findings.append(Finding(TEMPLATE, None, f"{name}!{letter}{row}: parameter {code} needs a validation "
                                    "rule with an input and an error message"))
        elif code in input_rules.REGULATORY_PARAMETERS and "Regulatory value" not in errors.get((letter, row), ""):
            findings.append(Finding(TEMPLATE, None, f"{name}!{letter}{row}: the error message of parameter {code} "
                                    "must give its regulatory value"))
    return len(columns) + len(parameters)


def check(root: Path) -> tuple[list[Finding], int, int]:
    findings: list[Finding] = []
    # The engine's messages, with the literals continued over several lines joined
    engine = re.sub(r'"\s*&\s*_\s*\n\s*"', "", (root / ENGINE).read_text(encoding="cp1252"))
    with zipfile.ZipFile(root / TEMPLATE) as package:
        names = defined_names(package)
        missing = [name for name in ("NettingSets_Header", "Transactions_Header", "HC_Table", "RW_Table",
                                     "FX_Table", *input_rules.PARAMETERS) if name not in names]
        if missing:
            findings.append(Finding(TEMPLATE, None, f"workbook names missing: {', '.join(missing)}"))
            return findings, 0, 0
        g = geometry(names, root)
        rules = input_rules.rules(g)
        found_ranges = range_names(package)
        for range_name, refers_to in input_rules.range_names(g).items():
            if found_ranges.get(range_name) != refers_to.replace("'", ""):
                findings.append(Finding(TEMPLATE, None, f"workbook name {range_name} must refer to {refers_to}, "
                                        f"not {found_ranges.get(range_name, 'nothing')}"))
        for rule in rules:
            if rule.message not in engine:
                findings.append(Finding(RULES, None, f"rule {rule.id} cites {rule.message!r}, which {ENGINE} "
                                        "does not write"))
        formats = shade_formats(package)
        parts = sheet_parts(package)
        check_openable(package, parts, findings)
        shaded = checked = 0
        for name in INPUT_SHEETS:
            if name not in parts:
                findings.append(Finding(TEMPLATE, None, f"sheet {name} is missing"))
                continue
            sheet = ElementTree.fromstring(package.read(parts[name]))
            shaded += check_shading(name, sheet, [rule for rule in rules if rule.sheet == name], formats, findings)
            parameters = [(code, names[code][1], names[code][2]) for code in input_rules.PARAMETERS
                          if names[code][0] == name]
            checked += check_validations(name, sheet, [column for column in input_rules.validated(g)
                                                       if column.sheet == name], parameters, findings)
    return findings, shaded, checked


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=ROOT)
    args = parser.parse_args(argv)
    findings, shaded, checked = check(args.root.resolve())
    return report("input-rules", findings, f"{shaded} shading rule(s) and {checked} validated input(s) of "
                  f"{TEMPLATE} against {RULES}")


if __name__ == "__main__":
    sys.exit(main())
