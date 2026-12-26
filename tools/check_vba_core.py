#!/usr/bin/env python3
"""Check that the VBA core never touches Excel.

docs/REPOSITORY_STRUCTURE.md: ``src/core/`` never touches Excel, and the
workbook depends on the core, never the reverse. In every component under
``src/core/``, outside comments and string literals, this gate refuses:

- the Excel object model: ``Worksheet``, ``Range``, ``Workbook``,
  ``ThisWorkbook``, ``Application``, ``Cells``, ``Sheets`` and the other
  names of ``EXCEL_NAMES``;
- members only a Range has, such as ``.Value2``, ``.Offset`` or
  ``.NumberFormat``;
- Excel constants (``xlErrNum``, ``xlUp``...);
- a call into ``src/workbook/`` or ``src/modules/``: a component of theirs
  named as a qualifier, or a Public procedure of theirs that the core
  component does not define itself.

It reads the source only: it compiles nothing and runs nothing.
"""

from __future__ import annotations

import argparse
import re
import sys
from collections.abc import Sequence
from pathlib import Path

from vba_lexer import Finding, logical_units, missing, read_component, report, tracked_components

ROOT = Path(__file__).resolve().parents[1]
CORE = "src/core/"
HOSTS = ("src/workbook/", "src/modules/")
EXCEL_NAMES = frozenset(name.casefold() for name in (
    "ActiveCell", "ActiveSheet", "ActiveWorkbook", "Application", "Cells", "Chart", "Charts", "Excel",
    "ListObject", "ListObjects", "PivotTable", "Range", "Selection", "Shape", "Shapes",
    "Sheets", "ThisWorkbook", "Workbook", "Workbooks", "Worksheet", "WorksheetFunction",
    "Worksheets"))
RANGE_MEMBERS = re.compile(r"\.(Range|Cells|Evaluate|Rows|Columns|UsedRange|Worksheets|Sheets|Value2|Offset|Resize|NumberFormat|Font|Interior|ClearContents|EntireRow|"
                           r"EntireColumn|Formula|FormulaR1C1|Address|CurrentRegion|End)\b", re.IGNORECASE)
EXCEL_CONSTANT = re.compile(r"\bxl[A-Z]\w*", re.IGNORECASE)
IDENTIFIER = re.compile(r"(?<![\w.])([A-Za-z_]\w*)")
QUALIFIER = re.compile(r"(?<![\w.])([A-Za-z_]\w*)\s*\.")
DECLARED = re.compile(r"\b(?:Dim|Static|ReDim(?:\s+Preserve)?|Const)\s+([A-Za-z_]\w*)|"
                      r"\b([A-Za-z_]\w*)(?=(?:\s*\([^()]*\))?\s+As\b)", re.IGNORECASE)
SHADOWABLE = frozenset(("rows", "columns", "evaluate"))  # Excel globals a core module may declare as its own
TYPE_START = re.compile(r"^\s*(?:(?:Public|Private)\s+)?Type\s+[A-Za-z_]", re.IGNORECASE)
ENUM_START = re.compile(r"^\s*(?:(?:Public|Private)\s+)?Enum\s+[A-Za-z_]", re.IGNORECASE)
ENUM_END = re.compile(r"^\s*End\s+Enum\b", re.IGNORECASE)
ENUM_MEMBER = re.compile(r"^\s*([A-Za-z_]\w*)")
TYPE_END = re.compile(r"^\s*End\s+Type\b", re.IGNORECASE)
PROCEDURE_END = re.compile(r"^\s*End\s+(?:Sub|Function|Property)\b", re.IGNORECASE)
NAME_LINE = re.compile(r'^Attribute VB_Name = "([^"]+)"', re.MULTILINE)
PUBLIC_PROCEDURE = re.compile(r"^\s*Public\s+(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+"
                              r"([A-Za-z_]\w*)", re.IGNORECASE | re.MULTILINE)
PROCEDURE = re.compile(r"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?"
                       r"(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_]\w*)",
                       re.IGNORECASE | re.MULTILINE)


def host_names(root: Path, components: list[str]) -> tuple[dict[str, str], dict[str, str]]:
    """The component names and the Public procedures of src/workbook and src/modules, each mapped
    (case-folded) to the component that holds it."""
    modules: dict[str, str] = {}
    procedures: dict[str, str] = {}
    for path in components:
        if not path.startswith(HOSTS) or missing(root, path):
            continue
        text = read_component(root, path)
        found = NAME_LINE.search(text)
        name = found.group(1) if found else Path(path).stem
        modules[name.casefold()] = name
        for _, _, _, code in logical_units(text.split("\n"), blank_strings=True):
            for procedure in PUBLIC_PROCEDURE.findall(code):
                procedures.setdefault(procedure.casefold(), name)
    return modules, procedures


def declarations(units: list[tuple[int, int, str, str]]) -> tuple[set[str], list[set[str]]]:
    """The component's own procedures and module-level declarations, and for each procedure in
    order its parameters and locals. These are not calls into src/workbook or src/modules, even
    when they share a name with one there."""
    module_names = {name.casefold() for _, _, _, code in units for name in PROCEDURE.findall(code)}
    scopes: list[set[str]] = []
    inside = False
    in_type = False
    in_enum = False
    for _, _, _, code in units:
        # The members of an enum are module-level constants
        if ENUM_START.match(code):
            in_enum = True
            continue
        if in_enum:
            in_enum = not ENUM_END.match(code)
            member = ENUM_MEMBER.match(code)
            if in_enum and member:
                module_names.add(member.group(1).casefold())
            continue
        # The fields of a user-defined type shadow nothing
        if TYPE_START.match(code):
            in_type = True
        if in_type:
            in_type = not TYPE_END.match(code)
            continue
        declared = {name.casefold() for match in DECLARED.finditer(code) for name in match.groups() if name}
        if PROCEDURE.match(code):
            inside = True
            scopes.append(set())
        if inside:
            scopes[-1] |= declared
        else:
            module_names |= declared
        if PROCEDURE_END.match(code):
            inside = False
    return module_names, scopes


def analyze(path: str, text: str, modules: dict[str, str], procedures: dict[str, str]) -> list[Finding]:
    """Findings for one component of src/core."""
    units = [unit for unit in logical_units(text.split("\n"), blank_strings=True)
             if not unit[3].lstrip().startswith("Attribute ")]
    module_names, scopes = declarations(units)
    findings: list[Finding] = []
    procedure = -1
    inside = False
    in_type = False
    for line, _, _, code in units:
        # A field of a user-defined type is a declaration, not a call; its type is still read
        in_type = in_type or bool(TYPE_START.match(code))
        field = in_type and not TYPE_START.match(code) and not TYPE_END.match(code)
        if TYPE_END.match(code):
            in_type = False
        if PROCEDURE.match(code):
            procedure += 1
            inside = True
        own = module_names | scopes[procedure] if inside else module_names
        if PROCEDURE_END.match(code):
            inside = False
        problems: list[str] = []
        if "[" in code:
            problems.append("evaluates a [...] expression on the worksheet")
        for match in IDENTIFIER.finditer(code):
            word = match.group(1).casefold()
            if word in EXCEL_NAMES:
                problems.append(f"names the Excel object {match.group(1)!r}")
            elif word in SHADOWABLE and word not in own and not field:
                problems.append(f"names the Excel object {match.group(1)!r}")
            elif word in procedures and word not in own and not field:
                problems.append(f"calls {procedures[word]}.{match.group(1)}, outside src/core")
        problems.extend(f"names the Excel constant {match.group(0)!r}" for match in EXCEL_CONSTANT.finditer(code))
        problems.extend(f"reads the Range member {match.group(0)!r}" for match in RANGE_MEMBERS.finditer(code))
        problems.extend(f"calls into {modules[match.group(1).casefold()]}, outside src/core"
                        for match in QUALIFIER.finditer(code)
                        if match.group(1).casefold() in modules and match.group(1).casefold() not in EXCEL_NAMES)
        findings.extend(Finding(path, line, f"src/core never touches Excel: {problem}")
                        for problem in dict.fromkeys(problems))
    return findings


def check(root: Path) -> tuple[list[Finding], int]:
    components = tracked_components(root)
    modules, procedures = host_names(root, components)
    findings: list[Finding] = []
    core = [path for path in components if path.startswith(CORE)]
    for path in core:
        if absent := missing(root, path):
            findings.append(absent)
            continue
        findings.extend(analyze(path, read_component(root, path), modules, procedures))
    return findings, len(core)


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=ROOT)
    args = parser.parse_args(argv)
    findings, components = check(args.root.resolve())
    return report("vba-core", findings, f"{components} component(s) of src/core")


if __name__ == "__main__":
    sys.exit(main())
