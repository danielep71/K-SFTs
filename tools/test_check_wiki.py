"""Tests of check_wiki.py on a fixture repository and wiki in temporary directories."""

from __future__ import annotations

import contextlib
import io
import subprocess
import tempfile
import unittest
from pathlib import Path

import check_wiki as cw

URL = "https://github.com/danielep71/K-SFTs"
BANNER = "> 📌 **Guide, not policy.** The README governs.\n\n"


def run(root: Path, *args: str) -> None:
    subprocess.run(["git", "-C", str(root), *args], check=True, capture_output=True)


class Fixture(unittest.TestCase):
    """A repository with one commit on main, and a wiki with Home, a sidebar and a footer."""

    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        base = Path(directory.name)
        self.repo = base / "repo"
        self.wiki = base / "wiki"
        (self.repo / "docs").mkdir(parents=True)
        (self.repo / "README.md").write_text("# Title\n\n## Quick start\n", encoding="utf-8")
        (self.repo / "docs" / "GUIDE.md").write_text('<a id="here"></a>\n', encoding="utf-8")
        run(self.repo, "init", "-q", "-b", "main")
        run(self.repo, "add", ".")
        run(self.repo, "-c", "user.name=t", "-c", "user.email=t@t", "commit", "-q", "-m", "c")
        self.wiki.mkdir()
        self.page("Home", BANNER + "# Home\n\n## 🚀 Start\n\nSee [Inputs](Inputs).\n")
        self.page("Workbook/Inputs", BANNER + "# Inputs\n\n## 📥 Params\n")
        self.page("_Sidebar", "[Home](Home)\n- [Inputs](Inputs)\n")
        self.page("_Footer", "Guide, not policy.\n")

    def page(self, name: str, text: str) -> None:
        path = self.wiki / f"{name}.md"
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(text, encoding="utf-8")

    def findings(self, ref: str = "main") -> list[str]:
        return cw.check(self.wiki, self.repo, ref)

    def home(self, body: str) -> None:
        self.page("Home", BANNER + "# Home\n\n## 🚀 Start\n\nSee [Inputs](Inputs).\n" + body)


class PageLinks(Fixture):
    def test_clean_wiki_passes(self) -> None:
        self.assertEqual(self.findings(), [])

    def test_page_and_anchor(self) -> None:
        self.home("[a](Inputs#-params) [b](#-start) [c](Inputs.md) [d](Home)\n")
        self.assertEqual(self.findings(), [])

    def test_missing_page(self) -> None:
        self.home("[a](Outputs)\n")
        self.assertEqual(len(self.findings()), 1)
        self.assertIn("no wiki page `Outputs`", self.findings()[0])

    def test_missing_anchor(self) -> None:
        self.home("[a](Inputs#-nettingsets) [b](#-nowhere)\n")
        found = self.findings()
        self.assertEqual(len(found), 2)
        self.assertIn("on page Inputs", found[0])
        self.assertIn("on page Home", found[1])

    def test_wiki_url(self) -> None:
        self.home(f"[a]({URL}/wiki/Inputs#-params) [b]({URL}/wiki) [c]({URL}/wiki/Nope)\n")
        found = self.findings()
        self.assertEqual(len(found), 1)
        self.assertIn("no wiki page `Nope`", found[0])

    def test_relative_path(self) -> None:
        self.home("[a](../Inputs) [b](Workbook/Inputs)\n")
        self.assertEqual(len(self.findings()), 2)
        self.assertIn("relative path", self.findings()[0])

    def test_http(self) -> None:
        self.home("[a](http://example.com)\n")
        self.assertIn("https:", self.findings()[0])

    def test_external_and_code_ignored(self) -> None:
        self.home("[a](https://example.com/x) `[b](Nope)`\n\n```\n[c](Nope)\n```\n")
        self.assertEqual(self.findings(), [])


class FileLinks(Fixture):
    def test_file_directory_and_anchors(self) -> None:
        self.home(f"[a]({URL}/blob/main/README.md#quick-start) [b]({URL}/tree/main/docs) "
                  f"[c]({URL}/blob/main/docs/GUIDE.md#here) [d]({URL}/tree/main)\n")
        self.assertEqual(self.findings(), [])

    def test_missing_file(self) -> None:
        self.home(f"[a]({URL}/blob/main/NOPE.md)\n")
        self.assertIn("`NOPE.md` does not exist at `main`", self.findings()[0])

    def test_missing_anchor(self) -> None:
        self.home(f"[a]({URL}/blob/main/README.md#install)\n")
        self.assertIn("no heading or anchor `install` in README.md", self.findings()[0])

    def test_blob_of_a_directory(self) -> None:
        self.home(f"[a]({URL}/blob/main/docs)\n")
        self.assertIn("use /tree/", self.findings()[0])

    def test_other_ref(self) -> None:
        self.home(f"[a]({URL}/blob/release/1.0.0/README.md)\n")
        self.assertIn("another ref than `main`", self.findings()[0])

    def test_ref_option(self) -> None:
        run(self.repo, "branch", "release/1.0.0")
        self.home(f"[a]({URL}/blob/release/1.0.0/README.md)\n")
        self.assertEqual(self.findings("release/1.0.0"), [])
        self.assertEqual(len(self.findings()), 1)

    def test_unknown_ref(self) -> None:
        self.assertIn("ref `v9` (or origin/v9) not found", self.findings("v9")[0])

    def test_issue_links_not_checked(self) -> None:
        self.home(f"[a]({URL}/issues/999999) [b]({URL}/releases/tag/v0.2.0)\n")
        self.assertEqual(self.findings(), [])


class Structure(Fixture):
    def test_banner_required(self) -> None:
        self.page("Workbook/Inputs", "# Inputs\n")
        found = self.findings()
        self.assertEqual(found, ['Workbook/Inputs.md:1: no "Guide, not policy." banner'])

    def test_page_not_in_sidebar(self) -> None:
        self.page("Workbook/Outputs", BANNER + "# Outputs\n")
        self.assertEqual(self.findings(), ["Workbook/Outputs.md:1: not linked from _Sidebar.md"])

    def test_sidebar_wiki_url_counts(self) -> None:
        self.page("_Sidebar", f"[Home]({URL}/wiki)\n- [Inputs]({URL}/wiki/Inputs#-params)\n")
        self.assertEqual(self.findings(), [])

    def test_sidebar_page_with_md_and_anchor_counts(self) -> None:
        self.page("_Sidebar", "[Home](Home)\n- [Inputs](Inputs.md#-params)\n")
        self.assertEqual(self.findings(), [])

    def test_file_name_with_spaces(self) -> None:
        self.page("Workbook/Getting Started", BANNER + "# Getting started\n")
        self.page("_Sidebar", "[Home](Home)\n- [Inputs](Inputs)\n- [Start](Getting-Started)\n")
        self.home("[a](Getting-Started) [b](Getting%20Started)\n")
        self.assertEqual(self.findings(), [])

    def test_duplicate_page(self) -> None:
        self.page("Other/Inputs", BANNER + "# Inputs\n")
        self.assertIn("page `Inputs` is also", self.findings()[0])

    def test_missing_sidebar_and_footer(self) -> None:
        (self.wiki / "_Sidebar.md").unlink()
        (self.wiki / "_Footer.md").unlink()
        found = self.findings()
        self.assertIn("_Sidebar.md: missing", found)
        self.assertIn("_Footer.md: missing", found)

    def test_git_directory_ignored(self) -> None:
        (self.wiki / ".git").mkdir()
        (self.wiki / ".git" / "Stray.md").write_text("[a](Nope)\n", encoding="utf-8")
        self.assertEqual(self.findings(), [])


class Main(Fixture):
    def test_exit_codes(self) -> None:
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            self.assertEqual(cw.main([str(self.wiki), "--root", str(self.repo)]), 0)
        self.assertIn("wiki: PASS (4 pages, ref main, 0 findings)", out.getvalue())
        self.home("[a](Nope)\n")
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            self.assertEqual(cw.main([str(self.wiki), "--root", str(self.repo)]), 1)
        self.assertIn("wiki: FAIL", out.getvalue())

    def test_missing_wiki_directory(self) -> None:
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            self.assertEqual(cw.main([str(self.wiki / "none"), "--root", str(self.repo)]), 1)


if __name__ == "__main__":
    unittest.main()
