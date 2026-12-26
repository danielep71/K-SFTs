#!/usr/bin/env python3
"""Check the pages of a clone of the wiki against this repository.

The wiki is a Git repository of its own (``K-SFTs.wiki.git``), edited outside
this repository's pull requests and checks; this script is how its links are
checked before a release (docs/WIKI.md). Offline: it reads the wiki clone and
this repository's Git objects only and never opens a network connection.

Every Markdown page of the wiki (any folder; a page is named by its file
name without ``.md``) is read as check_links.py reads a Markdown file: inline
links, reference definitions, ``href``/``src`` attributes, autolinks and bare
URLs, outside code and comments. It fails when:

- a link to another page (a target with no scheme and no ``/``, or
  ``https://github.com/danielep71/K-SFTs/wiki/<Page>``) names no page of the
  wiki, or its fragment is not a heading slug or ``<a id>`` of that page;
- a link to a file of this repository
  (``https://github.com/danielep71/K-SFTs/blob/<ref>/<path>``, or ``tree``
  for a directory) uses another ref than ``--ref``, names a path that does
  not exist at that ref, or has a fragment that is not a heading slug or
  ``<a id>`` of that Markdown file at that ref;
- a relative link leaves the page name space (``../``, a path with ``/``),
  or a link uses ``http:``;
- two pages have the same name, ``_Sidebar.md`` or ``_Footer.md`` is
  missing, a page other than Home is not linked from the sidebar, or a page
  lacks the "Guide, not policy." banner that names the repository documents
  it follows.

Links to issues, releases and other sites are not opened (check them with
check_external_links.py if needed). Exit code 0 means no findings, 1
findings; each is printed as ``page:line: message``.
"""

from __future__ import annotations

import argparse
import re
import subprocess
import sys
from collections.abc import Sequence
from dataclasses import dataclass, field
from pathlib import Path
from urllib.parse import unquote

import check_links as cl

ROOT = Path(__file__).resolve().parents[1]
REPOSITORY = "https://github.com/danielep71/K-SFTs"
FILE_LINK = re.compile(re.escape(REPOSITORY) + r"/(blob|tree)/(.+)$")
WIKI_LINK = re.compile(re.escape(REPOSITORY) + r"/wiki(?:/([^/#?]*))?(?:#(.*))?$")
BANNER = "**Guide, not policy.**"
SPECIAL = ("_Sidebar", "_Footer")


@dataclass
class Wiki:
    """The pages of a wiki clone, by name."""

    root: Path
    pages: dict[str, Path] = field(default_factory=dict)
    duplicates: list[str] = field(default_factory=list)

    @classmethod
    def read(cls, root: Path) -> Wiki:
        wiki = cls(root)
        for path in sorted(root.rglob("*.md")):
            if ".git" in path.relative_to(root).parts:
                continue
            # GitHub serves `Getting Started.md` as the page `Getting-Started`
            name = path.stem.replace(" ", "-")
            if name in wiki.pages:
                wiki.duplicates.append(f"{path.relative_to(root).as_posix()}: page `{name}` "
                                       f"is also {wiki.pages[name].relative_to(root).as_posix()}")
            else:
                wiki.pages[name] = path
        return wiki

    def label(self, name: str) -> str:
        return self.pages[name].relative_to(self.root).as_posix()

    def text(self, name: str) -> str:
        return self.pages[name].read_text(encoding="utf-8")


class Source:
    """Files of this repository at one ref, read from its Git objects."""

    def __init__(self, root: Path, ref: str) -> None:
        self.root = root
        self.ref = ref
        self.commit = self.resolve(ref)
        self.cache: dict[str, set[str]] = {}

    def git(self, *args: str) -> subprocess.CompletedProcess[bytes]:
        return subprocess.run(["git", "-C", str(self.root), *args], capture_output=True)

    def resolve(self, ref: str) -> str | None:
        for candidate in (ref, f"origin/{ref}"):
            done = self.git("rev-parse", "--verify", "--quiet", f"{candidate}^{{commit}}")
            if done.returncode == 0:
                return done.stdout.decode().strip()
        return None

    def kind(self, path: str) -> str | None:
        """'blob', 'tree' or None for a path at the ref."""
        if self.commit is None:
            return None
        spec = f"{self.commit}:{path}" if path else f"{self.commit}^{{tree}}"
        done = self.git("cat-file", "-t", spec)
        return done.stdout.decode().strip() if done.returncode == 0 else None

    def anchors(self, path: str) -> set[str]:
        if path not in self.cache:
            done = self.git("show", f"{self.commit}:{path}")
            self.cache[path] = cl.anchors(done.stdout.decode("utf-8", "replace"))
        return self.cache[path]


def file_problem(source: Source, kind: str, rest: str) -> str | None:
    """Why a blob/tree link of this repository is broken, or None."""
    reference, _, fragment = rest.partition("#")
    reference = unquote(reference.split("?", 1)[0]).rstrip("/")
    prefix = source.ref + "/"
    if reference != source.ref and not reference.startswith(prefix):
        return f"links to another ref than `{source.ref}`"
    path = reference[len(prefix):] if reference.startswith(prefix) else ""
    found = source.kind(path)
    if found is None:
        return f"`{path or '/'}` does not exist at `{source.ref}`"
    if kind == "blob" and found != "blob":
        return f"`{path}` is a directory: use /tree/"
    fragment = unquote(fragment)
    if fragment and path.lower().endswith(".md") and fragment not in source.anchors(path):
        return f"no heading or anchor `{fragment}` in {path} at `{source.ref}`"
    return None


def page_problem(wiki: Wiki, anchors: dict[str, set[str]], name: str,
                 fragment: str) -> str | None:
    """Why a link to a wiki page is broken, or None."""
    name = unquote(name).replace(" ", "-")
    if name not in wiki.pages:
        return f"no wiki page `{name}`"
    if fragment and unquote(fragment) not in anchors[name]:
        return f"no heading or anchor `{unquote(fragment)}` on page {name}"
    return None


def page_name(target: str) -> str | None:
    """The wiki page a link names (a bare page name or a wiki URL), or None."""
    match = WIKI_LINK.match(target)
    if match:
        return unquote(match.group(1) or "Home").replace(" ", "-")
    if cl.is_external(target):
        return None
    reference = target.partition("#")[0].split("?", 1)[0]
    if not reference or "/" in reference or reference.startswith("."):
        return None
    return unquote(reference).removesuffix(".md").replace(" ", "-")


def link_problem(wiki: Wiki, anchors: dict[str, set[str]], source: Source, page: str,
                 target: str) -> str | None:
    """Why one link of a page is broken, or None."""
    if target.lower().startswith("http:"):
        return "use an https: link, not http:"
    match = FILE_LINK.match(target)
    if match:
        return file_problem(source, match.group(1), match.group(2))
    match = WIKI_LINK.match(target)
    if match:
        return page_problem(wiki, anchors, match.group(1) or "Home", match.group(2) or "")
    if cl.is_external(target):
        return None
    reference, _, fragment = target.partition("#")
    reference = reference.split("?", 1)[0]
    if not reference:
        return page_problem(wiki, anchors, page, fragment)
    if "/" in reference or reference.startswith("."):
        return "a relative path: link a page by its name, or a file by its full URL"
    return page_problem(wiki, anchors, reference.removesuffix(".md"), fragment)


def check(wiki_root: Path, repo_root: Path, ref: str) -> list[str]:
    """Findings, as `page:line: message`."""
    wiki = Wiki.read(wiki_root)
    source = Source(repo_root, ref)
    findings = list(wiki.duplicates)
    if source.commit is None:
        return findings + [f"ref `{ref}` (or origin/{ref}) not found in {repo_root}"]
    for name in SPECIAL:
        if name not in wiki.pages:
            findings.append(f"{name}.md: missing")
    anchors = {name: cl.anchors(wiki.text(name)) for name in wiki.pages}
    linked: set[str] = set()
    for name in sorted(wiki.pages, key=wiki.label):
        text = wiki.text(name)
        for link in cl.extract_links(text):
            problem = link_problem(wiki, anchors, source, name, link.target)
            if problem:
                findings.append(f"{wiki.label(name)}:{link.line}: `{link.target}`: {problem}")
            elif name == "_Sidebar":
                linked.add(page_name(link.target) or "")
        if name not in SPECIAL and BANNER not in text:
            findings.append(f"{wiki.label(name)}:1: no \"Guide, not policy.\" banner")
    if "_Sidebar" in wiki.pages:
        for name in sorted(set(wiki.pages) - linked - set(SPECIAL) - {"Home"}):
            findings.append(f"{wiki.label(name)}:1: not linked from _Sidebar.md")
    return findings


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("wiki", type=Path, help="a clone of K-SFTs.wiki.git")
    parser.add_argument("--ref", default="main",
                        help="the ref every link to a repository file must use (default main)")
    parser.add_argument("--root", type=Path, default=ROOT, help="this repository")
    args = parser.parse_args(argv)
    wiki_root = args.wiki.resolve()
    if not wiki_root.is_dir():
        print(f"wiki: {wiki_root} is not a directory")
        return 1
    findings = check(wiki_root, args.root.resolve(), args.ref)
    for finding in findings:
        print(finding)
    pages = len(Wiki.read(wiki_root).pages)
    print(f"wiki: {'FAIL' if findings else 'PASS'} ({pages} pages, ref {args.ref}, "
          f"{len(findings)} findings)")
    return 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())
