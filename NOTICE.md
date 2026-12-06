# ⚖️ Licensing and provenance

Copyright 2026 Daniele Penza and contributors.

This is an independent personal project.

## 📝 Licence

The repository's code, documentation, workflows and configuration are covered
by the Mozilla Public License 2.0 in [LICENSE](LICENSE), unless a file carries
a separate notice.

This Source Code Form is subject to the terms of the Mozilla Public
License, v. 2.0. If a copy of the MPL was not distributed with this
file, You can obtain one at https://mozilla.org/MPL/2.0/.

The repository is public since 2026-10-25, by my decision
([#123](https://github.com/danielep71/K-SFTs/issues/123)). Its visibility,
and any other distribution of its content, is decided by me.

## 🔗 Provenance register

Files adapted from another repository keep a record of where they came from,
so that their notices and later changes can be traced. Each entry names the
source repository, an immutable revision and the local adaptations. The
source repositories are owned by me. They are published under the same
licence, MPL-2.0, except where a row says otherwise; as the copyright
holder, I publish every adapted file here under MPL-2.0.

| Files | Source | Revision | Local adaptations |
| --- | --- | --- | --- |
| `.github/workflows/traffic-history.yml`, `tools/traffic_history.py`, `docs/TRAFFIC.md` | [K-Risk-Engines](https://github.com/danielep71/K-Risk-Engines) `docs/TRAFFIC.md` (design) | `8942d070c80097762534ad6fb09e9c38b101da83` | Rewritten for this repository ([#36](https://github.com/danielep71/K-SFTs/issues/36)): merge logic moved into a tested script with validation and all-or-nothing writes; data branch created with a fixed layout; zero and unavailable days distinguished; token limited to the fetch step. |
| `.github/PULL_REQUEST_TEMPLATE.md`; parts of `docs/GOVERNANCE.md` (Branches, Integration, Review) | K-Risk-Engines (structure) | `8942d070c80097762534ad6fb09e9c38b101da83` | Rewritten for this repository's branches, sync procedure and checks ([#1](https://github.com/danielep71/K-SFTs/issues/1), [#11](https://github.com/danielep71/K-SFTs/issues/11)). |
| `.github/workflows/pr-milestones.yml` | [K-FRTB-SA](https://github.com/danielep71/K-FRTB-SA) `.github/workflows/pr-milestones.yml`, published there under the MIT License; relicensed here under MPL-2.0 by me, its copyright holder | `faa5799af271b32aff8f2034125e2f3915180f5d` | A header comment, and a condition on the `reconcile` job so that a push or a manual run executes only the default branch's copy ([#261](https://github.com/danielep71/K-SFTs/issues/261)); a concurrency group per pull request, separate from the scans ([#279](https://github.com/danielep71/K-SFTs/issues/279)); the inline script, the permissions and the triggers are unchanged. |
| App credential steps in `.github/workflows/traffic-history.yml`, setup and rotation guidance in `docs/TRAFFIC.md`, credential-isolation test in `tools/test_check_workflows.py` | [MyTemplate](https://github.com/danielep71/MyTemplate): `.github/workflows/traffic-history.yml`, `docs/repo_governance/TRAFFIC.md`, `tests/test_workflow_controls.py` (MPL-2.0) | `5de949bd58b4b8b2a31d3486d7bd25c1edd697e9` | Adapted for this repository's documentation path, existing analytics schedule and test suite; extended isolation and configuration-failure checks (#272). |

The other files were written for, or adapted by me into, this
repository. Revisions are full commit SHAs on the source repository's `main`
branch. A file adapted later from
another source is added here in the change that adapts it.

## 🧩 Third-party tools

The workflows and local checks use these tools at run time. None of them is
copied into the repository; each keeps its own licence.

| Tool | Version | Licence | Use |
| --- | --- | --- | --- |
| `actions/checkout`, `actions/setup-python`, `actions/setup-node`, `actions/upload-artifact`, `actions/create-github-app-token` | Pinned by full SHA in the workflows | MIT | GitHub Actions steps |
| Ruff | 0.17.6 | MIT | Python lint (`tools/requirements-quality-ci.txt`) |
| mypy | 2.4.1 | MIT | Python type check (`tools/requirements-quality-ci.txt`) |
| actionlint | 1.7.12 | MIT | Workflow check, downloaded and verified by SHA-256 |
| PyYAML | 6.0.4 | MIT | Workflow invariant check (`tools/requirements-quality-ci.txt`) |
| Playwright | Not pinned; optional | Apache-2.0 | Renders the hero image (`tools/render_social_preview.mjs`); not a gate |

The licences were checked on 2026-10-24 against the upstream licence files and
package metadata, again for Ruff 0.17.1 and mypy 2.4.0 on 2026-10-29
against their package metadata, and for PyYAML 6.0.3 on 2026-10-31 against
its package metadata. The `actions/create-github-app-token` licence was
checked at the pinned revision on 2026-10-31, Ruff 0.17.2's on 2026-11-09,
Ruff 0.17.5's, mypy 2.4.1's and mypy-extensions 1.2.0's on 2026-12-01, and
Ruff 0.17.6's, PyYAML 6.0.4's and librt 0.17.0's on 2026-12-06, each against its
package metadata.

## 🚫 Data

No third-party data, client data or real portfolio data is part of this
repository. Fixtures and examples are synthetic; see [SECURITY.md](SECURITY.md).

The copies of regulatory texts in `docs/methodology/sources/` (EU legislation,
Basel Framework chapters, EBA Q&As) are third-party documents. They are not
covered by MPL-2.0 and stay under their publishers' terms, which
[docs/methodology/sources/README.md](docs/methodology/sources/README.md)
records.

## Artwork

`docs/assets/SFT_social_preview.png` is rendered from
`docs/assets/SFT_social_preview.html`, authored for K-SFTs on 2026-10-30 at my
request (#239) after the hero of my other engine: the same layout, colours and
fonts, with K-SFTs' own text and figures. Its figures come from the demo
portfolio and its independent reference (`tests/derivations/`); they are
prototype outputs, not evidence of validated calculations. The page loads
Barlow, Barlow Condensed and JetBrains Mono (SIL Open Font License) from
Google Fonts when it is rendered; no font file is stored here.

It replaces an image generated with OpenAI image generation
on 2026-10-24 at my request. My own
social-preview images supplied the visual references (navy background,
mint accents and dashboard composition). The title and footer were corrected to `K-SFTs`
on the same date to match the repository name (#117). The panels are conceptual illustrations,
not screenshots of an implemented application or evidence of validated calculations.
The generated image was exported as a 1280 x 640 JPEG for README and
social-preview use (#113). On 2026-10-30, after the v0.2.0 release, I had
its pill changed from *Research & Development* to *Release 0.2.0*: only the
pill and the `K-SFTs` label beside it were repainted, the text set in Barlow
Condensed Bold (SIL Open Font License), which is not stored here, and the
image was saved losslessly as a PNG under its present name (#235). The
generated image stays in the repository history.

`docs/assets/SFT_aggregation.svg` and `docs/assets/SFT_aggregation.png` were
authored for K-SFTs on 2026-10-26 at my request (#142). The SVG
contains editable text and vector shapes; the PNG is its rendered export,
re-rendered on 2026-10-30 with Arial's metrics so that no title overruns its
box (#208). The diagram is a simplified methodological illustration, not a
screenshot or evidence of validated calculations.

The companion pairs `docs/assets/SFT_CRR_uses.svg` / `.png` and
`docs/assets/SFT_calculation_reference.svg` / `.png` were authored on
2026-10-26 for the same request (#142). Both are editable vector diagrams
with PNG exports. Regulatory-use labels distinguish separate frameworks;
calculation details identify prototype conventions and limitations.
`docs/assets/SFT_calculation_reference_workbook.png` is a half-size,
256-colour copy of the calculation reference PNG, made for the workbook's
README sheet (#167).

`docs/assets/CCR_framework.svg` and `docs/assets/CCR_framework.png` were
authored on 2026-10-26 at my request (#151), and the same
pair is used in K-SACCR and K-Risk Engines. The SVG holds editable text and
vector shapes; the PNG is its rendered export, at twice the SVG's size and
reduced to 256 colours. The diagram names the sister calculators K-SACCR
and K-CVA, and this project as K-SFTs, by my decision of 2026-10-26, revised
on 2026-11-04 to match the K-Risk Engines copy (#289): an explicit exception,
for this diagram, to the rule of #137 that no file names K-SACCR. Its CCP
capital box names no project. It is an architecture illustration, not
evidence of an implemented or validated calculation.
