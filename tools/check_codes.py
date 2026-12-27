#!/usr/bin/env python3
"""Check that every Checks line names a listed code (#373).

The engine writes a line on the Checks sheet through ``LogMsg`` or one of the
wrappers of ``CORE_Engine`` (``LegError``, ``LegNote``, ``NsError``,
``Deviation``), whose first three arguments are the code, the field and the
origin; the workbook modules write a few lines themselves, setting the
``CK_CODE`` column of their block. This check reads the VBA source and
docs/CHECK_CODES.md and reports:

- a call whose code is not a literal, outside the wrappers that pass on the
  code they receive, or whose origin is not ``PROC_NAME``;
- a code not listed in the catalogue, or listed twice;
- a listed code that no line raises;
- a call whose severity is not the one listed for its code;
- a Checks layout in ``CORE_Config`` other than eight columns with the code,
  the field and the origin in columns 6, 7 and 8.
"""

from __future__ import annotations

import argparse
import re
import sys
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path

from vba_lexer import (
    Finding,
    logical_units,
    missing,
    read_component,
    report,
    split_statements,
    tracked_components,
)

ROOT = Path(__file__).resolve().parents[1]
CATALOGUE = "docs/CHECK_CODES.md"
CONFIG = "src/core/CORE_Config.bas"
ENGINE = "src/core/CORE_Engine.bas"
HOMES = ("src/core/", "src/workbook/", "src/modules/", "src/classes/", "src/forms/")
# The position of the severity among the arguments of each writer; None when
# the writer fixes it
WRITERS: dict[str, tuple[int | None, str | None]] = {
    "LogMsg": (3, None),
    "LegNote": (4, None),
    "LegError": (None, "ERROR"),
    "NsError": (None, "ERROR"),
    "Deviation": (None, "INFO"),
}
# Only these procedures pass on a code, a field and an origin they receive
WRAPPERS = frozenset({"LegError", "LegNote", "NsError", "Deviation"})
SEVERITIES = {"SEV_ERROR": "ERROR", "SEV_WARN": "WARNING", "SEV_INFO": "INFO"}
LAYOUT = {"CK_NCOLS": 8, "CK_CODE": 6, "CK_FIELD": 7, "CK_ORIGIN": 8}

CODE = re.compile(r"^[A-Z][A-Z0-9]*(?:-[A-Z0-9]+)+$")
CATALOGUE_ROW = re.compile(r"^\|\s*`([^`]+)`\s*\|\s*([A-Z]+)\s*\|")
PROC_OPEN = re.compile(
    r"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?"
    r"(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_]\w*)\b", re.IGNORECASE)
PROC_CLOSE = re.compile(r"^\s*End\s+(?:Sub|Function|Property)\b", re.IGNORECASE)
CALL = re.compile(r"^(?:Call\s+)?(?:CORE_Engine\.)?(" + "|".join(WRITERS) + r")\b\s*(.*)$")
ASSIGNED = re.compile(r",\s*CK_CODE\s*\)\s*=\s*(.+)$")
CONSTANT = re.compile(r"^\s*Public\s+Const\s+(CK_\w+)\s+As\s+Long\s*=\s*(\d+)", re.IGNORECASE)


@dataclass(frozen=True)
class Use:
    """One code written on Checks, with the severity of the call when known."""

    path: str
    line: int
    code: str
    severity: str | None


def arguments(text: str) -> list[str]:
    """The arguments of a call, split at the commas outside strings and
    brackets; the brackets of ``Call Name(...)`` are removed first."""
    text = text.strip()
    if text.startswith("(") and text.endswith(")"):
        text = text[1:-1]
    parts: list[str] = []
    depth = start = 0
    in_string = False
    for index, char in enumerate(text):
        if char == '"':
            in_string = not in_string
        elif in_string:
            continue
        elif char == "(":
            depth += 1
        elif char == ")":
            depth -= 1
        elif char == "," and depth == 0:
            parts.append(text[start:index].strip())
            start = index + 1
    parts.append(text[start:].strip())
    return [part for part in parts if part] if parts != [""] else []


def literal(text: str) -> str | None:
    """The content of a string literal standing alone, or None."""
    match = re.fullmatch(r'"([^"]*)"', text.strip())
    return match.group(1) if match else None


def read_catalogue(root: Path) -> tuple[dict[str, str], list[Finding]]:
    """The listed codes and their severity, and the defects of the list."""
    path = root / CATALOGUE
    if not path.is_file():
        return {}, [Finding(CATALOGUE, None, "the catalogue of Checks codes is missing")]
    codes: dict[str, str] = {}
    findings: list[Finding] = []
    for number, line in enumerate(path.read_text(encoding="utf-8").splitlines(), start=1):
        match = CATALOGUE_ROW.match(line)
        if not match:
            continue
        code, severity = match.groups()
        if not CODE.match(code):
            findings.append(Finding(CATALOGUE, number, f"'{code}' is not a code (upper case, words joined by '-')"))
        elif severity not in SEVERITIES.values():
            findings.append(Finding(CATALOGUE, number, f"{code}: severity '{severity}' is not ERROR, WARNING or INFO"))
        elif code in codes:
            findings.append(Finding(CATALOGUE, number, f"{code} is listed twice"))
        else:
            codes[code] = severity
    if not codes and not findings:
        findings.append(Finding(CATALOGUE, None, "lists no code"))
    return codes, findings


def call_uses(path: str, number: int, procedure: str, writer: str, args: list[str]
              ) -> tuple[list[Use], list[Finding]]:
    """The code one call writes, or why it cannot be read."""
    wrapper = path == ENGINE and procedure in WRAPPERS
    if len(args) < 3:
        return [], [Finding(path, number, f"{writer} needs a code, a field and an origin first")]
    if wrapper and args[0] == "Code":
        if args[1:3] != ["Field", "Origin"]:
            return [], [Finding(path, number, f"{procedure} must pass on Code, Field and Origin")]
        return [], []
    code = literal(args[0])
    if code is None:
        return [], [Finding(path, number, f"{writer}: the code must be a literal, not {args[0]}")]
    findings: list[Finding] = []
    if args[2] != "PROC_NAME":
        findings.append(Finding(path, number, f"{code}: the origin must be PROC_NAME, not {args[2]}"))
    position, fixed = WRITERS[writer]
    severity = fixed
    if position is not None:
        given = args[position] if len(args) > position else ""
        severity = SEVERITIES.get(given)
        if severity is None:
            findings.append(Finding(path, number, f"{code}: the severity must be SEV_ERROR, SEV_WARN or SEV_INFO"))
    return [Use(path, number, code, severity)], findings


def component_uses(root: Path, path: str) -> tuple[list[Use], list[Finding]]:
    """Every code a component writes on Checks."""
    lines = read_component(root, path).split("\n")
    uses: list[Use] = []
    findings: list[Finding] = []
    procedure = ""
    for first, _last, kind, code in logical_units(lines):
        if kind != "code":
            continue
        opened = PROC_OPEN.match(code)
        if opened:
            procedure = opened.group(1)
            continue
        if PROC_CLOSE.match(code):
            procedure = ""
            continue
        for statement in split_statements(code):
            assigned = ASSIGNED.search(statement)
            if assigned:
                value = literal(assigned.group(1))
                if value is None:
                    findings.append(Finding(path, first, "a CK_CODE cell must be set to a literal code"))
                else:
                    uses.append(Use(path, first, value, None))
                continue
            called = CALL.match(statement)
            if called and procedure:
                found, problems = call_uses(path, first, procedure, called.group(1), arguments(called.group(2)))
                uses.extend(found)
                findings.extend(problems)
    return uses, findings


def layout_findings(root: Path) -> list[Finding]:
    """The Checks layout of CORE_Config: eight columns, code, field, origin."""
    if not (root / CONFIG).is_file():
        return [Finding(CONFIG, None, "missing")]
    found = {}
    for line in read_component(root, CONFIG).split("\n"):
        match = CONSTANT.match(line)
        if match:
            found[match.group(1).upper()] = int(match.group(2))
    return [Finding(CONFIG, None, f"{name} must be {value}, not {found.get(name, 'missing')}")
            for name, value in LAYOUT.items() if found.get(name) != value]


def check(root: Path) -> tuple[list[Finding], int, int]:
    """The findings, the number of codes listed and of lines written."""
    codes, findings = read_catalogue(root)
    findings.extend(layout_findings(root))
    uses: list[Use] = []
    for path in tracked_components(root):
        if not path.startswith(HOMES):
            continue
        absent = missing(root, path)
        if absent:
            findings.append(absent)
            continue
        found, problems = component_uses(root, path)
        uses.extend(found)
        findings.extend(problems)
    for use in uses:
        listed = codes.get(use.code)
        if listed is None:
            if codes:
                findings.append(Finding(use.path, use.line, f"{use.code} is not listed in {CATALOGUE}"))
        elif use.severity is not None and use.severity != listed:
            findings.append(Finding(use.path, use.line, f"{use.code} is raised as {use.severity}, "
                                                        f"listed as {listed}"))
    raised = {use.code for use in uses}
    findings.extend(Finding(CATALOGUE, None, f"{code} is listed but no line raises it")
                    for code in codes if code not in raised)
    return findings, len(codes), len(uses)


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=ROOT)
    args = parser.parse_args(argv)
    findings, listed, written = check(args.root.resolve())
    return report("check-codes", findings, f"{listed} code(s) listed, {written} line(s) of Checks written")


if __name__ == "__main__":
    sys.exit(main())
