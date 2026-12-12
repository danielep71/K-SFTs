"""The Ribbon source agrees with its contract, docs/RIBBON.md (#342).

The RibbonX source src/workbook/customUI14.xml, the contract's tables and the two maps of M_Ribbon must name the same
controls with the same callbacks, macros and sheets. Every macro must be a public procedure of M_Main without
parameters, and every sheet of the navigation bar must have a Go to entry that opens it by its code name.
"""

import json
import re
import unittest
import xml.etree.ElementTree as ElementTree
from pathlib import Path

import navigation_bar as bar
import ribbon_icons

ROOT = Path(__file__).resolve().parents[1]
RIBBON = ROOT / "src" / "workbook" / "customUI14.xml"
CONTRACT = ROOT / "docs" / "RIBBON.md"
M_MAIN = ROOT / "src" / "workbook" / "M_Main.bas"
M_RIBBON = ROOT / "src" / "workbook" / "M_Ribbon.bas"
MANIFEST = ROOT / "tools" / "vba-projects.json"

NAMESPACE = "http://schemas.microsoft.com/office/2009/07/customui"
CALLBACKS = {"RibbonAction": "Public Sub RibbonAction(ByVal Control As IRibbonControl)",
             "RibbonGoTo": "Public Sub RibbonGoTo(ByVal Control As IRibbonControl)"}
LOAD_CALLBACK = ("RibbonOnLoad", "Public Sub RibbonOnLoad(ByVal Ribbon As IRibbonUI)")
CALLBACK_ATTRIBUTES = ("onLoad", "onAction", "getEnabled", "getLabel", "getPressed", "getImage", "getVisible",
                       "getScreentip", "getSupertip", "getKeytip")


def local(tag: str) -> str:
    return tag.split("}", 1)[-1]


def ribbon_root() -> ElementTree.Element:
    data = RIBBON.read_bytes()
    if b"<!DOCTYPE" in data or b"<!ENTITY" in data:
        raise AssertionError("Ribbon DTD declarations are forbidden")
    return ElementTree.fromstring(data)


def controls_with(root: ElementTree.Element, attribute: str, value: str) -> list[str]:
    return [element.get("id", "") for element in root.iter() if element.get(attribute) == value]


def contract_table(heading: str) -> list[list[str]]:
    """The body rows of the first table under a level-2 heading of the contract."""
    text = CONTRACT.read_text(encoding="utf-8")
    sections = re.split(r"^## ", text, flags=re.M)
    body = next(part for part in sections if part.split("\n", 1)[0].strip().endswith(heading))
    rows = [line for line in body.splitlines() if line.startswith("|")]
    return [[cell.strip() for cell in row.strip("|").split("|")] for row in rows[2:]]


def module_text(path: Path) -> str:
    return path.read_text(encoding="cp1252").replace("\r\n", "\n")


def vba_map(function: str) -> dict[str, str]:
    """The Select Case map of a pure M_Ribbon function: control ID to the string it returns."""
    body = re.search(rf"^Public Function {function}\(.*?^End Function", module_text(M_RIBBON), flags=re.M | re.S)
    if not body:
        raise AssertionError(f"M_Ribbon has no function {function}")
    mapping: dict[str, str] = {}
    cases: list[str] = []
    for line in body.group(0).splitlines():
        case = re.match(r'\s*Case ("[^"]+"(?:\s*,\s*"[^"]+")*)\s*$', line)
        result = re.match(rf'\s*{function} = "([^"]*)"', line)
        if case:
            cases = re.findall(r'"([^"]+)"', case.group(1))
        elif result and cases:
            mapping.update({control_id: result.group(1) for control_id in cases})
            cases = []
    return mapping


def code(cell: str) -> str:
    match = re.match(r"`([^`]+)`", cell)
    if not match:
        raise AssertionError(f"expected a code span, found {cell!r}")
    return match.group(1)


def template_code_names() -> dict[str, str]:
    """The code name of every sheet of the committed template, by sheet name."""
    package = bar.Package(ROOT / bar.TEMPLATE)
    names = {}
    for name, part in bar.sheets_of(package):
        found = re.search(r'<sheetPr\b[^>]*\bcodeName="([^"]+)"', package.text(part))
        if not found:
            raise AssertionError(f"{name} has no code name")
        names[name] = found.group(1)
    return names


class RibbonContractTests(unittest.TestCase):
    def setUp(self) -> None:
        self.root = ribbon_root()

    def test_namespace_and_root(self) -> None:
        self.assertEqual(self.root.tag, f"{{{NAMESPACE}}}customUI")
        tabs = [element for element in self.root.iter() if local(element.tag) == "tab"]
        self.assertEqual([(tab.get("id"), tab.get("label")) for tab in tabs], [("sfTab", "K-SFTs")])
        groups = [element.get("label") for element in self.root.iter() if local(element.tag) == "group"]
        self.assertEqual(groups, ["Run", "Bank figures", "Navigate", "Help"])

    def test_ids_are_unique_and_prefixed(self) -> None:
        ids = [element.get("id") for element in self.root.iter() if element.get("id")]
        self.assertEqual(len(ids), len(set(ids)), "control IDs must be unique")
        for control_id in ids:
            with self.subTest(control=control_id):
                self.assertRegex(str(control_id), r"^sf[A-Z][A-Za-z]+$")

    def test_only_the_load_and_the_two_action_callbacks_are_named(self) -> None:
        self.assertEqual(self.root.get("onLoad"), LOAD_CALLBACK[0])
        for element in self.root.iter():
            for attribute in CALLBACK_ATTRIBUTES:
                value = element.get(attribute)
                if value is not None and element is not self.root:
                    with self.subTest(control=element.get("id"), attribute=attribute):
                        self.assertEqual(attribute, "onAction")
                        self.assertIn(value, CALLBACKS)

    def test_every_command_has_a_callback(self) -> None:
        # A button or a split button's main button without onAction would do nothing when clicked.
        for element in self.root.iter():
            if local(element.tag) == "button":
                with self.subTest(control=element.get("id")):
                    self.assertIn(element.get("onAction"), CALLBACKS)

    def test_the_callbacks_exist_with_the_signature_Office_requires(self) -> None:
        text = module_text(M_RIBBON)
        for name, signature in [*CALLBACKS.items(), LOAD_CALLBACK]:
            with self.subTest(callback=name):
                found = re.search(rf"^Public Sub {name}\((?:[^)]|\n)*?\)", text, flags=re.M)
                self.assertIsNotNone(found, f"M_Ribbon has no public {name}")
                assert found is not None
                flat = re.sub(r"\s*_\n\s*", "", found.group(0))
                self.assertEqual(flat, signature)

    def test_commands_match_contract(self) -> None:
        documented = {code(row[0]): code(row[2]) for row in contract_table("Commands")}
        self.assertEqual(set(controls_with(self.root, "onAction", "RibbonAction")), set(documented))
        main = module_text(M_MAIN)
        for control_id, macro in documented.items():
            with self.subTest(control=control_id, macro=macro):
                self.assertIsNotNone(re.search(rf"^Public Sub {macro}\(\)", main, flags=re.M),
                                     f"{macro} is not a public M_Main macro without parameters")

    def test_labels_match_contract(self) -> None:
        labels = {element.get("id"): element.get("label") for element in self.root.iter()}
        for heading in ("Commands", "Navigation"):
            for row in contract_table(heading):
                with self.subTest(control=row[0]):
                    self.assertEqual(labels[code(row[0])], row[1])

    def test_vba_command_map_matches_contract(self) -> None:
        documented = {code(row[0]): code(row[2]) for row in contract_table("Commands")}
        self.assertEqual(vba_map("RibbonMacro"), documented)
        body = re.search(r"^Public Sub RibbonAction\(.*?^End Sub", module_text(M_RIBBON), flags=re.M | re.S)
        assert body is not None
        dispatched = set(re.findall(r"^\s*M_Main\.(\w+)\s*$", body.group(0), flags=re.M))
        self.assertEqual(dispatched, set(documented.values()), "RibbonAction must call every mapped macro, and only those")

    def test_navigation_matches_contract(self) -> None:
        documented = {code(row[0]): code(row[2]) for row in contract_table("Navigation")}
        self.assertEqual(set(controls_with(self.root, "onAction", "RibbonGoTo")), set(documented))
        self.assertEqual(vba_map("RibbonSheet"), documented)

    def test_every_sheet_of_the_bar_has_one_menu_entry_that_opens_it(self) -> None:
        codes = template_code_names()
        sheets = [sheet for _, items in bar.SECTIONS for sheet in items]
        self.assertEqual(list(codes), sheets)
        targets = vba_map("RibbonSheet")
        menu = next(element for element in self.root.iter() if element.get("id") == "sfGoMenu")
        entries = [item for item in menu if local(item.tag) == "button"]
        self.assertEqual([item.get("label") for item in entries], sheets, "one entry per sheet, in the order of the bar")
        for item in entries:
            with self.subTest(sheet=item.get("label")):
                self.assertEqual(targets[str(item.get("id"))], codes[str(item.get("label"))])
        separators = [item.get("title") for item in menu if local(item.tag) == "menuSeparator"]
        self.assertEqual(separators, [name for name, _ in bar.SECTIONS])

    def test_the_other_go_to_controls_open_their_own_sheets(self) -> None:
        codes = template_code_names()
        targets = vba_map("RibbonSheet")
        expected = {"sfGo": "Home", "sfDashboard": "Dashboard", "sfHelpReadme": "README", "sfHelpChecks": "Checks"}
        for control_id, sheet in expected.items():
            with self.subTest(control=control_id):
                self.assertEqual(targets[control_id], codes[sheet])

    def test_every_icon_is_drawn_and_none_is_built_in(self) -> None:
        icons = ROOT / ribbon_icons.FOLDER
        names = [element.get("image") for element in self.root.iter() if element.get("image")]
        self.assertGreaterEqual(len(names), 12)
        for name in names:
            with self.subTest(image=name):
                self.assertRegex(str(name), r"^sfi[A-Z][A-Za-z]+(Large|Small)$")
                self.assertTrue((icons / f"{name}.png").is_file())
        self.assertEqual([e.get("id") for e in self.root.iter() if e.get("imageMso")], [])
        self.assertEqual(ribbon_icons.problems(ROOT), [])

    def test_large_controls_have_large_icons_and_the_others_small_ones(self) -> None:
        for element in self.root.iter():
            image = element.get("image")
            if image:
                size = "Large" if element.get("size") == "large" or element.get("id") in {"sfRun", "sfGo"} else "Small"
                with self.subTest(control=element.get("id")):
                    self.assertTrue(image.endswith(size), f"{element.get('id')} uses {image}")

    def test_top_level_keytips_are_unique(self) -> None:
        for container in self.root.iter():
            if local(container.tag) not in {"tab", "menu"}:
                continue
            keytips: list[str] = []
            for group_or_item in container:
                items = list(group_or_item) if local(group_or_item.tag) == "group" else [group_or_item]
                keytips += [item.get("keytip", "") for item in items if item.get("keytip")]
            with self.subTest(container=container.get("id")):
                self.assertEqual(len(keytips), len(set(keytips)), f"repeated keytip in {container.get('id')}: {keytips}")

    def test_the_module_is_in_both_configurations_of_the_manifest(self) -> None:
        manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
        for name, configuration in manifest["configurations"].items():
            with self.subTest(configuration=name):
                self.assertIn("src/workbook/M_Ribbon.bas", configuration["modules"])


if __name__ == "__main__":
    unittest.main()


class OpeningTest(unittest.TestCase):
    """The tab is selected when the workbook opens, and once more a moment later (RIBBON.md, Opening)."""

    def test_the_load_selects_the_tab_and_schedules_a_second_selection(self) -> None:
        text = module_text(M_RIBBON)
        self.assertIn('RIBBON_TAB_ID         As String = "sfTab"', text)
        load = re.search(r"^Public Sub RibbonOnLoad\(.*?^End Sub", text, flags=re.M | re.S)
        assert load is not None
        self.assertIn("Ribbon.ActivateTab RIBBON_TAB_ID", load.group(0))
        self.assertIn("ScheduleTabActivation", load.group(0))
        self.assertIn("mRibbon.ActivateTab RIBBON_TAB_ID", text)

    def test_closing_the_workbook_cancels_the_second_selection(self) -> None:
        workbook = module_text(ROOT / "src" / "workbook" / "ThisWorkbook.cls")
        close = re.search(r"^Private Sub Workbook_BeforeClose\(.*?^End Sub", workbook, flags=re.M | re.S)
        assert close is not None
        self.assertIn("M_Ribbon.CancelTabActivation", close.group(0))
