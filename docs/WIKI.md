# 📚 Wiki

The [Wiki](https://github.com/danielep71/K-SFTs/wiki) is the user guide of
K-SFTs: what the workbook calculates and under which rules, how to install and
run it, its inputs, outputs, statuses and reconciliation, how it is tested and
validated, and its limits. It is written for a reader who does not open the
repository, and it explains each subject in full rather than only linking on.

It is **a guide, not policy**. The versioned documents of this repository
govern: the [README](../README.md), [INSTALLATION.md](../INSTALLATION.md), the
[methodology](methodology/README.md), [CHANGELOG.md](../CHANGELOG.md) and
[RELEASING.md](../RELEASING.md). Every page opens with a banner that names the
repository documents it follows, so that a change to one of them names the
pages to review; where a page differs from them, the repository wins and the
page is corrected (#368).

## 🧭 Where it lives

A GitHub wiki is a Git repository of its own,
`https://github.com/danielep71/K-SFTs.wiki.git`. It is edited directly there,
by the owner and collaborators only, outside this repository's pull requests,
reviews and `Repository integrity` checks; no workflow writes to it. Nothing
fails when it lags behind: the [release step](../RELEASING.md#wiki) and the
check below are what keep it current.

| Folder | Pages |
| --- | --- |
| *(root)* | `Home`, `_Sidebar` (the menu of every page) and `_Footer` |
| `Regulation/` | SFT Exposure Overview, Regulatory Sources, Regulatory Basis, Haircuts and Holding Periods, Netting and Exposure Value, Basel vs CRR, Worked Examples |
| `Workbook/` | Getting Started, Workbook Guide, Inputs, Outputs and Statuses, Reconciliation and Evidence, How It Works, Worksheet Functions, Test Catalogue, Validation Approach, Troubleshooting, Open Items and Limitations |
| `Project/` | Releases and Changelog, Contributing and Governance |

Folders only order the files: GitHub names a page by its file name, so two
pages cannot share a name, and a page is linked by that name alone
(`[Inputs](Inputs)`, `[Inputs › Params](Inputs#-params)`).

## ✍️ Rules for the pages

| Rule | Standard |
| --- | --- |
| Banner | `> 📌 **Guide, not policy.**` and the repository documents the page follows, as links |
| Repository links | Full URLs, `https://github.com/danielep71/K-SFTs/blob/<ref>/<path>` (`tree` for a directory). `<ref>` is `main` once a release is published; while the v1.0.0 candidate is described before its release, `release/1.0.0` |
| Page links | The page name, with an optional heading fragment; no relative paths |
| Heading emoji | One without a variation selector (`🔧`, not `⚙️`): GitHub keeps the selector in the heading's slug, so `#-settings` would not reach `## ⚙️ Settings` |
| State of the project | No page says that a release exists before it is published, or names as current a version older than the latest release |
| Validation | No page claims a validation that [ASSURANCE.md](methodology/ASSURANCE.md) does not |
| Illustrative figures | Risk weight, RWA and own funds requirement are shown as illustrative; only E* is supported |
| Data | Synthetic examples only; no real portfolio data, no private names |

## 🔎 Checking the wiki

`tools/check_wiki.py` checks a clone of the wiki against this repository,
offline ([tools/README.md](../tools/README.md#-wiki)): every link to a page and
its heading, every repository file, directory and Markdown heading at the
expected ref, the sidebar, the footer and the banner of each page.

```sh
git clone https://github.com/danielep71/K-SFTs.wiki.git ../K-SFTs.wiki
python tools/check_wiki.py ../K-SFTs.wiki --ref main
```

Run it from a checkout that has the ref (`git fetch origin <ref>` first);
`--ref release/1.0.0` checks the pages of the v1.0.0 candidate before its
release. It prints `wiki: PASS (<n> pages, ref <ref>, 0 findings)` or each
finding as `page:line: message`, and exits 1 on any finding. Links to issues,
releases and other sites are not opened.

## 🚀 Publishing a change

1. Clone the wiki (above), edit the pages, and keep each page's banner true.
2. Run `tools/check_wiki.py` until it passes.
3. Read the changed pages against the repository documents their banners name.
4. Commit and push to the wiki repository; record the wiki commit where the
   change belongs (the issue, or the release evidence).
