"""Headless regression of the K-SFTs engine in LibreOffice (VBA compatibility mode).

Not a substitute for Excel: LibreOffice runs the exported VBA with
`Option VBASupport 1`, which is close to, but not, the VBE. It is the check
that can run without Excel (CI, Linux): it loads the template, inserts the
modules of src/ into the document's Basic library, runs M_Main.RunSFT_Silent
(M_Engine.Calculate) and every SFT_* unit test, and compares Results with
tests/derivations/prototype/demo-portfolio.expected.json.

Harness-only shims, applied to an in-memory copy of the source, never to the
files: `Attribute VB_*` lines are dropped, `vbObjectError + n` constants are
replaced by their value (LibreOffice does not accept that constant
expression), `Option Private Module` is removed,
`Application.CalculationState <> xlDone` becomes False, `Debug.Print` is
dropped (neither exists in LibreOffice), the `VBA.` qualifier of a library
call is removed outside string literals (LibreOffice does not define `VBA` as
a library name; the bare name calls the same function), and the `Sheet.Protect`
statement of M_Main is left out while every sheet is unprotected at load:
Excel's `UserInterfaceOnly` lets the macros change a protected sheet, which
LibreOffice does not, so without this the engine could not clear an output
sheet and a second run would show the first run's rows. `Not Text Like Pattern`
is written `Not (Text Like Pattern)`: VBA evaluates the comparison before
`Not`, LibreOffice reads `(Not Text) Like Pattern` and raises error 13 for a
text (CORE_Util.ToSerial, #351).

launch_office, open_engine_document, run_macro and close_office are the harness that
tools/run_fixtures.py reuses to run the numerical fixtures.

Usage: python tools/lo_regression.py [--keep OUT.xlsx]
Needs LibreOffice (soffice), its Python UNO bridge and openpyxl.
"""

from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from typing import Any

import openpyxl  # type: ignore[import-untyped,import-not-found,unused-ignore]
import uno  # type: ignore[import-not-found,unused-ignore]
from com.sun.star.beans import PropertyValue  # type: ignore[import-not-found,unused-ignore]

ROOT = Path(__file__).resolve().parents[1]
MODULES = ["src/core/CORE_Config.bas", "src/core/CORE_Util.bas", "src/core/CORE_Formulas.bas",
           "src/modules/SFT_Formulas.bas",
           "src/core/CORE_Engine.bas", "src/core/CORE_BankFile.bas", "src/core/CORE_Reconcile.bas",
           "src/workbook/M_Sheets.bas", "src/workbook/M_Engine.bas", "src/workbook/M_Reconcile.bas",
           "src/workbook/M_Main.bas"]
RESULT_COLUMNS = {7: "holding_bd", 10: "sum_e", 11: "sum_c", 12: "net", 13: "gross", 14: "n", 15: "systematic",
                  16: "idiosyncratic", 17: "fx_term", 18: "e_star", 20: "rw_key", 21: "rw", 22: "rwa",
                  23: "own_funds", 24: "status"}
ERROR_CODES = {"#NUM!": 2036, "#VALUE!": 2015}  # CVErr numbers of the worksheet errors a FormulaTest row expects


SHEET_PROTECT = re.compile(r"^[ \t]*Sheet\.Protect\b(?:[^\n]*_\n)*[^\n]*", re.M)
NOT_LIKE = re.compile(r'\bNot (\w+) Like ("(?:[^"\n]|"")*")')
STRING_LITERAL = re.compile(r'("(?:[^"\n]|"")*")')
VBA_QUALIFIER = re.compile(r"(?<![\w.])VBA\.(?=[A-Za-z])")


def prop(name: str, value: Any) -> Any:
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


def shim(source: str) -> str:
    lines = source.replace("\r\n", "\n").split("\n")
    source = "\n".join(line for line in lines if not line.startswith("Attribute VB_"))
    source = re.sub(r"vbObjectError \+ (\d+)", lambda m: str(-2147221504 + int(m.group(1))), source)
    source = source.replace("Option Private Module", "")
    source = NOT_LIKE.sub(r"Not (\1 Like \2)", source)
    source = SHEET_PROTECT.sub("        'Sheet.Protect left out: LibreOffice does not honour UserInterfaceOnly", source)
    source = source.replace("Application.CalculationState <> xlDone", "False")
    source = re.sub(r"^\s*Debug\.Print .*$", "", source, flags=re.M)
    source = "".join(part if part.startswith('"') else VBA_QUALIFIER.sub("", part)
                     for part in STRING_LITERAL.split(source))
    return "Option VBASupport 1\n" + source


def formula_tests(root: Path = ROOT) -> tuple[str, int]:
    """Basic module running the FormulaTest rows of tools/build_template.py."""
    text = (root / "tools/build_template.py").read_text()
    block = text[text.index("TESTS = ["):text.index("]\nr = 6\nfor k, (formula") + 1]
    tests = eval(block.split("=", 1)[1])  # the list literal written in build_template.py
    lines = ["Option Explicit", "Public Function RunFormulaTests() As String", "    Dim v As Variant",
             "    Dim passed As Long", "    Dim failed As String"]
    for k, (formula, expected, _) in enumerate(tests, 1):
        call = re.sub(r"\{([^}]*)\}", lambda m: "Array(" + m.group(1) + ")", formula)
        call = call.replace("TRUE", "True").replace("FALSE", "False")
        lines.append(f"    v = {call}")
        if expected in ERROR_CODES:
            lines.append(f'    If IsError(v) Then\n        If CLng(v) = {ERROR_CODES[expected]} Then passed = passed + 1 '
                         f'Else failed = failed & " F-{k:02d}"\n    Else\n        failed = failed & " F-{k:02d}"\n'
                         f'    End If')
        else:
            lines.append(f'    If IsError(v) Then\n        failed = failed & " F-{k:02d}"\n    ElseIf Abs(v - '
                         f'({expected!r})) <= 1E-9 Then\n        passed = passed + 1\n    Else\n        '
                         f'failed = failed & " F-{k:02d}"\n    End If')
    lines += [f'    RunFormulaTests = passed & " of {len(tests)} PASS" & failed', "End Function",
              "Public Function RunEngine() As String",
              "    RunEngine = M_Main.RunSFT_Silent()", "End Function",
              # Validate inputs without its message box: the engine's own validation, as the button calls it
              "Public Function ValidateEngine() As String",
              '    ValidateEngine = IIf(M_Engine.Calculate(False), "OK", "STOPPED") & " | validation"',
              "End Function",
              # Clear outputs without its message box, as the button calls it (#373)
              "Public Function ClearEngine() As String",
              "    M_Main.gSilent = True",
              "    M_Main.ClearOutputs",
              "    M_Main.gSilent = False",
              '    ClearEngine = "OK | cleared"',
              "End Function"]
    return "\n".join(lines) + "\n", len(tests)


def launch_office(port: int = 2002) -> tuple[subprocess.Popen[bytes], Any]:
    """Start a headless LibreOffice on its own profile and return the process and its desktop."""
    profile = Path(tempfile.mkdtemp(prefix="ksft_lo_"))
    office = subprocess.Popen(["soffice", "--headless", "--invisible", "--norestore", "--nologo",
                               f"--accept=socket,host=localhost,port={port};urp;",
                               f"-env:UserInstallation={profile.as_uri()}"],
                              stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    for _ in range(120):
        try:
            ctx = resolver.resolve(f"uno:socket,host=localhost,port={port};urp;StarOffice.ComponentContext")
            break
        except Exception:
            time.sleep(0.5)
    else:
        office.kill()
        raise RuntimeError("LibreOffice did not start")
    return office, ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)


def open_engine_document(desktop: Any, root: Path = ROOT) -> Any:
    """Load the template and insert the modules of src/ and the TEST_LO driver of the checkout `root`
    (default: this one) into its Basic library."""
    template = uno.systemPathToFileUrl(str(root / "src/workbook/SFT_Template.xlsx"))
    doc = desktop.loadComponentFromURL(template, "_blank", 0, (prop("Hidden", True), prop("MacroExecutionMode", 4)))
    library = doc.BasicLibraries.getByName("Standard") if doc.BasicLibraries.hasByName("Standard") \
        else doc.BasicLibraries.createLibrary("Standard")
    for module in MODULES:
        source = (root / module).read_text(encoding="cp1252")
        found = re.search(r'Attribute VB_Name = "([^"]+)"', source)
        if found is None:
            raise ValueError(f"{module}: no Attribute VB_Name line")
        name = found.group(1)
        library.insertByName(name, shim(source))
    test_source, _ = formula_tests(root)
    library.insertByName("TEST_LO", "Option VBASupport 1\n" + test_source)
    unprotect_sheets(doc)
    return doc


def unprotect_sheets(doc: Any) -> None:
    """Open every sheet to the macros, as Excel's UserInterfaceOnly protection does: the template is
    saved protected, and LibreOffice then refuses the engine's own ClearContents on an output sheet."""
    for index in range(doc.Sheets.Count):
        sheet = doc.Sheets.getByIndex(index)
        if sheet.isProtected():
            sheet.unprotect("")


def run_macro(doc: Any, procedure: str) -> str:
    """Run a function of the TEST_LO module and return its text result."""
    provider = doc.getScriptProvider()
    script = provider.getScript(f"vnd.sun.star.script:Standard.TEST_LO.{procedure}?language=Basic&location=document")
    return str(script.invoke((), (), ())[0])


def close_office(office: subprocess.Popen[bytes], desktop: Any) -> None:
    """Ask LibreOffice to quit, and stop it if it does not."""
    try:
        desktop.terminate()
    except Exception:
        pass
    try:
        office.wait(timeout=60)
    except subprocess.TimeoutExpired:
        office.kill()


def run(out_path: Path) -> list[str]:
    office, desktop = launch_office()
    doc = open_engine_document(desktop)
    outcomes = [run_macro(doc, proc) for proc in ("RunEngine", "RunFormulaTests")]
    doc.calculateAll()
    doc.storeToURL(uno.systemPathToFileUrl(str(out_path)), (prop("FilterName", "Calc Office Open XML"),))
    doc.close(True)
    close_office(office, desktop)
    return outcomes


def compare(out_path: Path) -> tuple[int, list[str]]:
    expected = json.loads((ROOT / "tests/derivations/prototype/demo-portfolio.expected.json").read_text())["results"]
    sheet = openpyxl.load_workbook(out_path, data_only=True)["Results"]
    checks, problems, seen = 0, [], set()
    for row in range(7, 7 + 2000):
        nsid = sheet.cell(row, 3).value
        if not nsid:
            break
        if nsid not in expected:
            continue
        if nsid in seen:
            problems.append(f"{nsid}: more than one Results row")
            continue
        seen.add(nsid)
        for column, key in RESULT_COLUMNS.items():
            if key not in expected[nsid]:
                continue
            want, got = expected[nsid][key], sheet.cell(row, 2 + column).value
            checks += 1
            same = abs((got or 0) - want) <= 1e-6 * max(1.0, abs(want)) if isinstance(want, (int, float)) \
                else got == want
            if not same:
                problems.append(f"{nsid} {key}: calculated {got!r}, expected {want!r}")
    problems += [f"{nsid}: no Results row" for nsid in sorted(set(expected) - seen)]
    if checks == 0:
        problems.append("no Results figure compared")
    return checks, problems


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--keep", type=Path, help="keep the calculated workbook at this path")
    args = parser.parse_args()
    out_path = (args.keep or Path(tempfile.mkdtemp()) / "k-sft-lo.xlsx").resolve()
    engine, formulas = run(out_path)
    checks, problems = compare(out_path)
    print("engine:  ", engine)
    print("formulas:", formulas)
    print(f"results:  {checks} figures compared, {len(problems)} differ")
    for p in problems:
        print("   ", p)
    ok = engine.startswith("OK") and " PASS" in formulas and formulas.split(" of ")[0] == \
        formulas.split(" of ")[1].split(" ")[0] and not problems
    print("REGRESSION", "PASS" if ok else "FAIL")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
