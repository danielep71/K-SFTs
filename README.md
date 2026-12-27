<div align="center">

# 🔁 K-SFTs

### Counterparty credit risk for securities financing transactions in Excel VBA

**Planned scope: EU CRR · Financial Collateral Comprehensive Method · Repos, securities lending and margin lending · Auditable from transaction to exposure · No real portfolio data**

<br>

[![Excel VBA](https://img.shields.io/badge/Excel_VBA-64--bit-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](#requirements)
[![Windows](https://img.shields.io/badge/Platform-Windows-0078D6?style=for-the-badge&logo=windows&logoColor=white)](#requirements)
[![Basis](https://img.shields.io/badge/Basis-EU_CRR_%C2%B7_Basel_reference-1f3a5f?style=for-the-badge)](docs/methodology/README.md#regulatory-basis)
[![Release](https://img.shields.io/badge/Release-0.2.0-2ea44f?style=for-the-badge)](#status)
[![Harness](https://img.shields.io/badge/Excel_harness-9_cases_%C2%B7_18_assertions_PASS-2ea44f?style=for-the-badge)](#validation)
[![Regression](https://img.shields.io/badge/Regression-118_figures_%C2%B7_28_formulas_PASS-2ea44f?style=for-the-badge)](tools/README.md#-prototype-scripts)
[![License](https://img.shields.io/badge/License-MPL_2.0-2ea44f?style=for-the-badge)](LICENSE)

<br>

[![Last commit](https://img.shields.io/github/last-commit/danielep71/K-SFTs/main?style=flat-square&label=last%20commit&color=217346)](https://github.com/danielep71/K-SFTs/commits/main)
[![Clones](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FK-SFTs%2Ftraffic-history%2Fdata%2Fbadges%2Fclones.json&style=flat-square&label=clones)](docs/TRAFFIC.md#badges)
[![Visitors](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FK-SFTs%2Ftraffic-history%2Fdata%2Fbadges%2Fvisitors.json&style=flat-square&label=visitors%20(14d))](docs/TRAFFIC.md#badges)
[![Visits](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FK-SFTs%2Ftraffic-history%2Fdata%2Fbadges%2Fvisits.json&style=flat-square&label=visits)](docs/TRAFFIC.md#badges)
[![Downloads](https://img.shields.io/github/downloads/danielep71/K-SFTs/total?style=flat-square&label=downloads&color=217346)](https://github.com/danielep71/K-SFTs/releases/latest)
[![P1 issues](https://img.shields.io/github/issues/danielep71/K-SFTs/P1?style=flat-square&label=P1&color=B60205)](https://github.com/danielep71/K-SFTs/issues?q=is%3Aissue%20is%3Aopen%20label%3AP1)
[![P2 issues](https://img.shields.io/github/issues/danielep71/K-SFTs/P2?style=flat-square&label=P2&color=D93F0B)](https://github.com/danielep71/K-SFTs/issues?q=is%3Aissue%20is%3Aopen%20label%3AP2)
[![P3 issues](https://img.shields.io/github/issues/danielep71/K-SFTs/P3?style=flat-square&label=P3&color=FBCA04)](https://github.com/danielep71/K-SFTs/issues?q=is%3Aissue%20is%3Aopen%20label%3AP3)
[![Stars](https://img.shields.io/github/stars/danielep71/K-SFTs?style=flat-square&color=bf8700)](https://github.com/danielep71/K-SFTs/stargazers)

<br>

**Plain exported VBA · Macro-free workbook template · Four default VBA references · Each implemented rule cites its CRR article**

[Project website](https://danielep71.github.io/K-SFTs/)
&nbsp;·&nbsp;
[Wiki](https://github.com/danielep71/K-SFTs/wiki)
&nbsp;·&nbsp;
[Quick start](#quick-start)
&nbsp;·&nbsp;
[What exists today](#what-exists-today)
&nbsp;·&nbsp;
[How a calculation will work](#how-a-calculation-will-work)
&nbsp;·&nbsp;
[Validation](#validation)
&nbsp;·&nbsp;
[Limitations](#limitations)
&nbsp;·&nbsp;
[Roadmap](#roadmap)
&nbsp;·&nbsp;
[Methodology](docs/methodology/README.md)

---

<p align="center">
  <img width="100%"
       alt="K-SFTs, release 0.2.0: E* of the demo netting set CRR-MNA with its terms, haircut scaling, the EU CRR or Basel regime, and five demo netting sets equal to the independent reference"
       src="docs/assets/SFT_social_preview.png">
</p>

---

</div>

> [!IMPORTANT]
> **Status: working prototype, not a validated method.** The repository holds
> a prototype that calculates E\* of SFT netting sets, with an illustrative
> risk weight, RWA and own funds
> ([PROTOTYPE.md](docs/methodology/PROTOTYPE.md)). It runs in Excel and
> reproduces an independent reference, but it is not the methodology of
> record and departs from recorded decisions. Nothing here should be used to
> compute regulatory exposure. The regulatory basis is chosen: the EU CRR
> controls, with the Basel Framework as the methodological reference; the
> products, collateral and outputs were decided in #172
> ([support matrix](docs/methodology/SUPPORT_MATRIX.md)).

> [!NOTE]
> A workbook is **never stored in the repository as a macro-enabled file**.
> It is built from the macro-free template `src/workbook/SFT_Template.xlsx`
> and the exported VBA source, so every line of code is reviewable in a pull
> request.

## ✨ What this project is

**Securities financing transactions** (SFTs) are repurchase and reverse
repurchase agreements, securities lending and borrowing, and margin lending:
a cash or securities exposure on one side, collateral on the other. Their
counterparty credit risk is measured with the credit risk mitigation
framework, not with SA-CCR.

**K-SFTs** is intended to become an independent Excel/VBA implementation of
that measurement under the EU CRR: you enter transactions, collateral and
netting sets; the engine applies the supervisory volatility adjustments and
computes the exposure value, with every intermediate amount visible and
every rule traced to its CRR article and paragraph.

It is built for people who need to **check** an SFT exposure figure rather
than only produce one. Derivatives exposure, under SA-CCR, is out of scope
here.

<a id="where-k-sfts-belongs"></a>

### Where K-SFTs belongs

K-SFTs is one calculator of a counterparty credit risk framework: it
produces the exposure value E\* of securities financing transactions, the
**K-SFT** box of step 1. The derivatives exposure belongs to
[K-SACCR](https://github.com/danielep71/K-SACCR); the capital
steps, ordinary and CCP, and the CVA memo item belong to the wider framework
of [K-Risk Engines](https://github.com/danielep71/K-Risk-Engines).

[![Counterparty credit risk from exposures to capital requirements: two exposure engines, ordinary and CCP capital branches, aggregation, and CVA as a separate market-risk memo item](docs/assets/CCR_framework.svg)](docs/assets/CCR_framework.svg)

[Editable SVG](docs/assets/CCR_framework.svg) ·
[High-resolution PNG](docs/assets/CCR_framework.png)

This is an architecture diagram, not evidence of an implemented or validated
calculation. Today the [prototype](docs/methodology/PROTOTYPE.md) covers the
K-SFT box: E\* is supported, and the standardised risk weight, RWA and own
funds of each netting set are illustrative. Exposures to CCPs are refused,
and default-fund capital and CVA are not implemented here
([support matrix](docs/methodology/SUPPORT_MATRIX.md)).

---

<a id="what-exists-today"></a>

## 🎯 What exists today

The first milestone, *v0.1.0 - Repo setup*, built the foundation the
calculation stands on; *v0.2.0 - Prototype setup* adds the prototype, with the
fixes of its audit:

| Area | Delivered |
| --- | --- |
| Regulatory basis | EU CRR (Regulation (EU) No 575/2013 with Regulation (EU) 2024/1623) as the controlling text, the Basel Framework as reference, EBA Q&As for interpretation; registered copies with their hashes ([methodology](docs/methodology/README.md)) |
| First scope | Financial Collateral Comprehensive Method (CRR Article 223) with supervisory volatility adjustments; bilateral SFTs, single or under an eligible master netting agreement ([first scope](docs/methodology/README.md#scope)) |
| Test-case contract | The format, reference classes and tolerances of future numerical test cases, enforced by a gate ([TEST_CASES.md](docs/methodology/TEST_CASES.md)) |
| VBA conventions | House style, naming, error and cleanup contracts, ASCII source with CRLF checkout, public-API inventory ([VBA_HOUSE_STYLE.md](docs/VBA_HOUSE_STYLE.md)) |
| Regression harness | `TEST_Harness` with a neutral example suite: assertions, tolerances, error values, completeness and an Excel-state cleanup verdict ([running the harness](INSTALLATION.md#running-the-harness)) |
| Excel evidence | A procedure and a checker that bind an Excel run to its exact commit, record by record ([recording an Excel run](INSTALLATION.md#recording-an-excel-run)) |
| Workbook build | A macro-free template and an optional script that imports the repository's VBA into a workbook built from it ([synchronizing VBA](INSTALLATION.md#synchronizing-vba)) |
| Repository checks | `python tools/check.py` with 24 gates, run by CI on every pull request and on pushes to `main` and `release/**` ([tools/README.md](tools/README.md)) |
| Governance | Branch model, integration and sync, rulesets on `main`, `release/**` and `v*` tags, review records, issue rules and a 20-label catalogue ([GOVERNANCE.md](docs/GOVERNANCE.md)) |
| Prototype | E\* under the FCCM with supervisory haircuts (CRR Articles 220, 223, 224, 226, 227), risk weight, RWA and own funds per netting set; eight `SFT_*` worksheet functions; an 11-sheet template with a demo portfolio, a test catalogue and formula tests (19 sheets on `release/1.0.0`, with the Cover, Home, the Dashboard and the reconciliation with a bank's figures); an independent Python reference and a LibreOffice regression ([PROTOTYPE.md](docs/methodology/PROTOTYPE.md)) |
| Releases | SemVer, a changelog with its own gate, and a release procedure that separates preparation from publication ([RELEASING.md](RELEASING.md)) |

Not available yet: the methodology of record and a validated calculation,
a production workbook or a release. No figure produced from this repository
should be relied on.

---

<a id="quick-start"></a>

# ⚡ Quick start

## 1. Clone and check

```sh
git clone https://github.com/danielep71/K-SFTs.git
cd K-SFTs
git switch release/1.0.0
python tools/check.py
```

Use a clone, not **Download ZIP** or GitHub's **Raw** view: a clone checks the
VBA out with the CRLF line endings the VBE expects. The prerequisites and the
pinned tool versions are in the
[developer setup](INSTALLATION.md#developer-setup).

## 2. Build a development workbook

1. Open `src/workbook/SFT_Template.xlsx` and save it as an **Excel
   Macro-Enabled Workbook (`.xlsm`)** outside the checkout or in the ignored
   `test-results/` directory.
2. Import the test modules of `tests/modules/` by hand
   ([importing VBA into Excel](INSTALLATION.md#importing-vba-into-excel)),
   or drag the closed workbook onto `tools/Sync-KSFT-VBA.cmd` and answer
   **D** for development. The script is optional and needs *Trust access to
   the VBA project object model*.
3. Open the VBE (**Alt+F11**) and run **Debug → Compile VBAProject**.

With that setting on, double-clicking `tools/Record-KSFT-ExcelRun.cmd` does
all three: it builds `test-results/K-SFT_Development.xlsm` from the template,
imports every module and records an Excel run
([recording an Excel run](INSTALLATION.md#recording-an-excel-run)).

## 3. Run the harness

In the Immediate window (**Ctrl+G**):

```text
TEST_Examples.RunExampleTests
```

A passing run ends with:

```text
RESULT=PASS; suite=examples; operation=PASS; completeness=COMPLETE; cases=9; assertions=18; failures=0; cleanup=PASS; recovery=NONE
```

The suite exercises the harness itself and contains no SFT calculation.

---

<a id="how-a-calculation-will-work"></a>

# 🔄 How a calculation will work

This is the flow of the first scope. The
[prototype](docs/methodology/PROTOTYPE.md) implements it, outside the
methodology of record: a rule enters the methodology only once it is checked
against the CRR text ([traceability](docs/methodology/README.md#traceability)).

```mermaid
flowchart LR
    T["Transactions and collateral<br/>repo, securities lending,<br/>margin lending"] --> H["Supervisory volatility adjustments<br/>CRR Articles 224, 226, 227"]
    H --> S{"Covered by an eligible<br/>master netting agreement?"}
    S -- "No" --> A["Fully adjusted exposure E*<br/>per transaction<br/>CRR Article 223"]
    S -- "Yes" --> M["Exposure of the netting set<br/>net and gross terms,<br/>currency mismatch<br/>CRR Article 220"]
    A --> R["Results with every<br/>intermediate amount"]
    M --> R
```

| Step | Source | Status |
| --- | --- | --- |
| Transaction and collateral records | Products (D4) and collateral (D6) | Decided on 2026-10-30 (#172): the prototype's five types and six asset types are supported ([support matrix](docs/methodology/SUPPORT_MATRIX.md)) |
| Supervisory volatility adjustments | CRR Articles 224, 226, 227; Basel CRE22 | In the prototype; its haircut table matches CRE22.49 and Article 224 Tables 1, 3 and 4 (#197) |
| Single transaction: fully adjusted exposure value E* | CRR Article 223 | In the prototype; not yet checked against the text |
| Master netting agreement: exposure of the netting set | CRR Articles 206 and 220(2)–(3); Basel CRE22.64–22.65 | In the prototype; not yet checked against the text |
| Output measures | D7 | Decided on 2026-10-30 (#172): E\* and its intermediate amounts supported; the prototype's risk weight, RWA and own funds illustrative |

### Netting-set aggregation at a glance

The diagram follows positions from trade and collateral legs to the fully
adjusted exposure value under an **eligible master netting agreement**
(CRR Article 220; Basel CRE22.62–22.65). It covers the supervisory volatility
adjustments route, with security/commodity and currency netting, the net
and gross haircut terms, the diversification count and the final zero floor.

[![SFT netting-set aggregation: trade legs, net positions, security and FX adjustments, and fully adjusted exposure E*](docs/assets/SFT_aggregation.svg)](docs/assets/SFT_aggregation.svg)

[Editable SVG](docs/assets/SFT_aggregation.svg) ·
[High-resolution PNG](docs/assets/SFT_aggregation.png)

This is a simplified methodological illustration, not evidence of a
validated implementation. The securities adjustment shown assumes `N > 0`;
transactions outside an eligible agreement follow a separate route. See the
[methodology scope](docs/methodology/README.md#scope) and
[prototype limitations](docs/methodology/PROTOTYPE.md).

### Where SFT exposures are used in the EU CRR

The map distinguishes the risk-based exposure from large-exposure, CCP,
CVA, leverage-ratio and output-floor requirements. It identifies the current
prototype coverage; a regulatory use does not imply an implemented module.

[![Where SFT exposures are used in the EU CRR, with separate calculation frameworks and prototype coverage](docs/assets/SFT_CRR_uses.svg)](docs/assets/SFT_CRR_uses.svg)

[Editable SVG](docs/assets/SFT_CRR_uses.svg) ·
[High-resolution PNG](docs/assets/SFT_CRR_uses.png)

### SFT calculation reference

A compact reference for the netted and single-transaction formulas, haircut
scaling, 10-day supervisory haircut tables, risk weights and capital.
Prototype conventions and limitations are marked explicitly; the
[prototype specification](docs/methodology/PROTOTYPE.md) remains the detailed
implementation reference.

[![SFT exposure calculation reference: formulas, supervisory haircuts, capital and prototype limitations](docs/assets/SFT_calculation_reference.svg)](docs/assets/SFT_calculation_reference.svg)

[Editable SVG](docs/assets/SFT_calculation_reference.svg) ·
[High-resolution PNG](docs/assets/SFT_calculation_reference.png)

---

<a id="validation"></a>

# ✅ Validation

| Evidence | Result | Record |
| --- | --- | --- |
| Static gates | 24 gates, required to PASS on every pull request and run on pushes to `main` and `release/**`: tooling tests, labels, issue forms, test cases, expected files against the Python reference, changelog, documentation links, VBA source rules, sheet layout and input rules, the codes of Checks, workflows and their security invariants, Ruff and strict mypy | [tools/README.md](tools/README.md) |
| Excel host run | Harness and example suite at `1a6f0f7` imported, compiled and run in Excel 16.0 (build 20430, 64-bit, VBA7) on Windows 11 Enterprise 25H2: the normal run passed, both failure paths ended as documented, `check_excel_run.py` PASS | [tested environments](INSTALLATION.md#tested-environments), #9 |
| Workbook synchronization | The sync script imported the test modules into a workbook built from the template, and the suite passed in it | #102 |
| Prototype in Excel | At `134656f`, on the same host: built and recorded with `tools/Record-KSFT-ExcelRun.cmd` (`check_excel_run.py` PASS); TestCatalogue 107 of 107 against the independent reference, FormulaTest 28 of 28, and all 11 sheets checked after a run and a rerun. The template of `release/1.0.0` has 18 sheets and 87 TestCatalogue tests, whose result in Excel is not recorded since | [tested environments](INSTALLATION.md#tested-environments), #138 |
| Prototype in LibreOffice | `tools/lo_regression.py`: the engine and the `SFT_*` tests headless, 118 figures equal to the reference (146 before #248 refused two demo netting sets) | [tools/README.md](tools/README.md#-prototype-scripts) |
| Numerical fixtures in LibreOffice | `tools/run_fixtures.py`: 38 `illustrative-*` cases, 462 outputs, each compared with its tolerance, a step of the required `Repository integrity` check; not Excel evidence | [tests/README.md](tests/README.md#numerical-fixtures) |
| Function cases and workbook scenarios in LibreOffice | `tools/run_scenarios.py`: 94 calls of the eight `SFT_*` functions on the edges of their domains, 151 workbook scenarios (bad inputs, damaged layout, the #141 regressions, the reconciliation with a bank's figures, the shading of wrong inputs), 7 lifecycles (reruns and recovery leave no residue), a reconciliation of the outputs of each of the 38 fixtures and the template's demo portfolio, each with its input shading compared with Checks, a step of the required `Repository integrity` check; not Excel evidence | [tools/README.md](tools/README.md#scenarios) |
| Everything automated, from one command | `python tools/run_tests.py`: the gates, the fixtures and the scenarios, exit 0 only if all three pass and 2 if one could not run; it states that the Excel suites were not run | [tools/README.md](tools/README.md#run-tests) |
| v0.3.0 assurance index | Issue by issue: what each assures, the commits and runs behind it, what is not validated and the open findings | [ASSURANCE.md](docs/methodology/ASSURANCE.md) |
| SFT calculation | Not validated: the expected values are illustrative, from an independent implementation of the specification, not from published worked examples | [PROTOTYPE.md](docs/methodology/PROTOTYPE.md) |

Static checks never stand in for Excel evidence: since the first host run,
changed VBA merges only after an Excel run
([VBA_HOUSE_STYLE.md](docs/VBA_HOUSE_STYLE.md)).

---

## 📦 Repository structure

```text
src/     production VBA source and the macro-free workbook template
tests/   VBA test modules, fixtures and expected results
docs/    methodology and regulatory sources, governance, house style, artwork
tools/   repository checks, Excel-run checker, VBA synchronizer, traffic history
```

The full layout, the dependency direction and the public API boundary are in
[`docs/REPOSITORY_STRUCTURE.md`](docs/REPOSITORY_STRUCTURE.md).

---

<a id="requirements"></a>

# 💻 Requirements

| For | Needs |
| --- | --- |
| The VBA | Desktop Excel for Windows, 64-bit: Microsoft 365 or Excel 2016 and later; 32-bit is best effort ([supported hosts](INSTALLATION.md#supported-hosts)) |
| The checks | Git and Python 3.12 or later; Node.js, Ruff, mypy and actionlint for the full set ([developer setup](INSTALLATION.md#developer-setup)) |

---

<a id="limitations"></a>

## ⚠️ Known limitations

- **Prototype only.** The calculation is a prototype, not the methodology of
  record: it follows the [support matrix](docs/methodology/SUPPORT_MATRIX.md)
  (#248) and its rules are traced to the CRR (#173), but every expected
  value of the numerical test cases in the format of
  [TEST_CASES.md](docs/methodology/TEST_CASES.md) (#174, #175) is
  illustrative, from my own Python reference, with no `published` or
  `independent` case, and there is no production workbook
  ([departures](docs/methodology/PROTOTYPE.md),
  [assurance index](docs/methodology/ASSURANCE.md)).
- **Excel evidence on one host.** Recorded manually on one 64-bit host;
  32-bit Office and other builds are untested.
- **Regulatory texts registered, not yet checked against the prototype.**
  The prototype's formulas and tables are not yet checked against the
  registered copies, page by page.
- **No code scanning of the VBA.** Secret scanning, push protection,
  Dependabot security updates and CodeQL are enabled. CodeQL analyses the
  Python tools, the JavaScript scripts and the workflows with the
  `security-extended` queries, as `.github/workflows/codeql.yml` sets, on
  pull requests and pushes to `main` and `release/**` and weekly, not the
  VBA, which the static gates and Excel runs check, and it is not a required
  check
  ([repository settings evidence](docs/REPOSITORY_SETTINGS_EVIDENCE.md#security-settings)).
  Vulnerabilities are reported privately on GitHub or by email
  ([SECURITY.md](SECURITY.md)).
- **CI artifacts expire after 30 days.**
- **Windows desktop Excel only.**

---

<a id="roadmap"></a>

## 🗺️ Roadmap

| Step | Scope |
| --- | --- |
| v0.1.0 - Repo setup | Tooling, governance, conventions, the harness and its Excel evidence; closed by a certification from a fresh checkout, without a release (#13) |
| v0.2.0 - Prototype setup | The prototype, working in Excel and integrated into `main`, with the robustness fixes of its audit (#141), the workbook checks (#138, #197) and a closeout from a fresh checkout (#134); no change to E\* for valid inputs. Released as `v0.2.0` on 2026-10-30 (#224) |
| v0.3.0 - Methodology and numerical assurance (closed 2026-12-06, not released) | The supported scope and [support matrix](docs/methodology/SUPPORT_MATRIX.md) (#172), the workbook aligned with it (#248), regulatory traceability and parameters, numerical fixtures, regression suites and workbook integrity (#173–#176, #220) |
| v1.0.0 - First supported release | The core separated from the worksheet code (#249), the frozen contract, the production workbook, the user manual, certification in Excel and the packaged release (#177–#181) |

Separate scope decisions, each needing its own issue: the internal models
approach, CCP-cleared SFTs, the CRE56 haircut floors, the Financial
Collateral Simple Method, and other prudential measures
([first scope](docs/methodology/README.md#scope)).

---

## 📚 Documentation

| Document | Covers |
| --- | --- |
| [`docs/methodology/`](docs/methodology/README.md) | Regulatory basis, first scope, version applicability, source register, traceability |
| [`docs/methodology/sources/`](docs/methodology/sources/README.md) | Copies of the regulatory texts relied on, with hashes and terms of use |
| [`docs/methodology/TEST_CASES.md`](docs/methodology/TEST_CASES.md) | Test-case files, tolerances, reference classes, completeness |
| [`docs/REPOSITORY_STRUCTURE.md`](docs/REPOSITORY_STRUCTURE.md) | Scope, profile, layout, dependency direction, public API boundary, open decisions |
| [`docs/CHECK_CODES.md`](docs/CHECK_CODES.md) | The codes of the lines of Checks: severity, meaning and what to do for each, and the gate that checks them |
| [`docs/LAYOUT.md`](docs/LAYOUT.md) | The layout standard of the sheets of the template, the inventory of the 19 sheets against it and the gate that checks it |
| [`docs/RIBBON.md`](docs/RIBBON.md) | The K-SFTs Ribbon tab: groups, commands, navigation, packaging and the checks that keep the source and the callbacks in step |
| [`docs/VBA_HOUSE_STYLE.md`](docs/VBA_HOUSE_STYLE.md) | VBA naming, contracts, errors, cleanup, encoding |
| [`INSTALLATION.md`](INSTALLATION.md) | Supported hosts, developer setup, building a workbook, the harness, recording an Excel run |
| [`tests/README.md`](tests/README.md) | The harness and its log format |
| [`tools/README.md`](tools/README.md) | Repository checks, the Excel-run checker and VBA synchronization |
| [`CONTRIBUTING.md`](CONTRIBUTING.md) | Reporting a problem with synthetic data; the development workflow; validation rules |
| [`docs/GOVERNANCE.md`](docs/GOVERNANCE.md) | Branches, integration, review, protection, issues, releases |
| [`docs/TRAFFIC.md`](docs/TRAFFIC.md) | Repository traffic history |
| [`CHANGELOG.md`](CHANGELOG.md), [`RELEASING.md`](RELEASING.md) | Changes by version; preparing and publishing a release |
| [`SECURITY.md`](SECURITY.md) | Reporting vulnerabilities; synthetic data only |
| [`CODE_OF_CONDUCT.md`](CODE_OF_CONDUCT.md) | Expected behaviour and how to report a problem |
| [`NOTICE.md`](NOTICE.md), [`LICENSE`](LICENSE) | Copyright, provenance and the MPL-2.0 licence |

---

<a id="status"></a>

## 📌 Status

**0.2.0**, the first release (2026-10-30): the SFT prototype as it is, not
the methodology of record ([CHANGELOG.md](CHANGELOG.md#020)). Later changes
are recorded under `[Unreleased]` in [CHANGELOG.md](CHANGELOG.md).
Development happens on the
[active release branch](docs/GOVERNANCE.md#-branches) through task branches
and pull requests; `main` receives it through an approved integration, and
only a release is versioned and tagged.

---

## 🔐 Data and security

No real portfolio data: never commit or attach real transactions,
counterparty, collateral or netting-set data, or any client material. VBA
runs with the user's Office permissions: review the source and follow your
organisation's macro policy. Report suspected vulnerabilities privately as
described in [`SECURITY.md`](SECURITY.md).

---

## 👤 Author

**Daniele Penza** — [@danielep71](https://github.com/danielep71). This is an
independent personal project.

## 📄 License

[Mozilla Public License 2.0](LICENSE)
