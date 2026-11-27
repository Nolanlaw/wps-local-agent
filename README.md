<div align="center">

# WPS Local Agent

**Zero-AGPL clean-room Windows MCP server for WPS Office (`Writer` · `ET` · `WPP` · `OFD`)** — GB/T 9704 Chinese official formatting, OMath equations, spreadsheet formula DRC & dual-plane routing, canonical saved-OOXML presentation animations, native OFD engine, and 30-task `WpsProBench`.

[![Platform](https://img.shields.io/badge/Platform-Windows%20x64-0078D6?logo=windows&logoColor=white)](#quickstart)
[![Python](https://img.shields.io/badge/Python-3.12%2B-3776AB?logo=python&logoColor=white)](#quickstart)
[![MCP](https://img.shields.io/badge/MCP-2026--07--28%20%7C%202025--11--25-111111)](docs/MCP_CLIENTS.md)
[![License](https://img.shields.io/badge/License-Apache--2.0-2EA44F)](LICENSE)
[![Core Zero AGPL](https://img.shields.io/badge/wps--core-Zero%20AGPL%20(SPDX%202.3)-0E8A16)](SBOM-core.json)
[![WpsProBench](https://img.shields.io/badge/WpsProBench-30%2F30%20Pass-blue)](#benchmark--live-evidence)

[**简体中文**](README.zh-CN.md) · [**Quickstart**](#quickstart) · [**Architecture**](docs/ARCHITECTURE.md) · [**MCP Clients**](docs/MCP_CLIENTS.md) · [**WpsOpPlan Examples**](ir/WpsOpPlan.md) · [**SPDX SBOM**](SBOM-core.json)

</div>

---

## Why WPS Local Agent?

Existing WPS MCP servers couple tightly to AGPL-3.0-only COM wrappers, silently drop PowerPoint animations on save, and corrupt unknown OOXML parts in complex enterprise templates. **WPS Local Agent** introduces a clean-room **Apache-2.0 / Zero-AGPL `wps-core`** architecture alongside an isolated, zero-diff legacy compatibility profile:

| Dimension | Typical Live-COM WPS Wrappers | WPS Local Agent (`v2.0.0`) |
| --- | --- | --- |
| **License & Clean-Room Core** | Hard-depends on `wps-mcp` (`AGPL-3.0-only`) | Standalone **`wps-core` (`wps_core_mcp.py`)** has **0 AGPL declarations** across all 37 runtime distributions ([SPDX-2.3 `SBOM-core.json`](SBOM-core.json)) and enforces an import-guard test aborting on any `wps_mcp` import |
| **WPP Animations & Charts** | WPS `12.1.0.29690` COM `AddTriggerEffect` **drops `p:timing` on save** | Locks **`saved_ooxml`** as canonical animation authority: **16+ animations**, event triggers, Morph transitions, combo/dual-axis charts, SmartArt, notes, cross-deck copy, and contact-sheet layout DRC |
| **Chinese Official Docs & OFD** | Generic DOCX writes with no national standard or OFD support | Built-in **GB/T 9704** Chinese official document engine, **OMath** equations, compare/revisions/comments, batch mail-merge, and a native **OFD** create/paginate/verify engine |
| **Large Spreadsheets (ET)** | Blind full-sheet dumps & silent formula drift | **Chunked I/O**, **formula-diff DRC**, data validation, conditional formatting, subtotals, sheet protection, pivot audit, and **dynamic dual-plane routing** |
| **Safety & OPC Integrity** | Mutates live documents in place; strips unknown OPC parts | Scoped workspace `--root`, **SQLite WAL**, optimistic disk/host version checks, **top-level `additionalProperties: false`** across all 8 tools, **0/6 unknown OPC parts damaged** |
| **Legacy Compatibility** | Breaking rewrites | Optional archived `legacy-compat` profile preserves all 4 original files (`0 diff` vs `v0.1.0`) in a separate venv for existing 260-op live COM workflows |

---

## Architecture

```mermaid
flowchart LR
    Client["MCP Client<br/>Claude Code · Cursor · Antigravity · Codex"] -->|"Stdio (MCP 2026-07-28 / 2025-11-25)"| Core["wps_core_mcp.py (Apache-2.0 · 0 AGPL)<br/>8 Strict-Schema Tools"]
    Core --> Guard["Scoped Root Guard · WAL Ledger<br/>Optimistic Revision Lock · Bilingual Op Catalog"]
    Guard --> Engines["4-Component Engines<br/>Writer (GB/T 9704 · OMath · Revisions · Mail-Merge)<br/>ET (Chunked · Formula DRC · Dual-Plane Router)<br/>WPP (OOXML Anim/Morph · Combo Charts · SmartArt)<br/>OFD (Native Create · Paginate · Inspector)"]
    Engines --> OPC["OPC-Safe Package Editor<br/>(Preserves Unknown Parts)"]
    Engines -->|"Build-Gated (WPS 12.1.0.29690)"| COM["wpsapiex.dll / Desktop COM<br/>Field Refresh · Writer PDF (17) / OFD (25)"]
    OPC --> DRC["Office DRC & Contact-Sheet Verifier"]
    COM --> DRC
    Legacy["Optional Isolated legacy-compat Venv<br/>wps_compact_mcp.py (4 Entry Tools · 260 COM Ops)"] -.->|"Strictly Separate Venv (AGPL-3.0-only)"| COM
```

---

## Four-Component Capabilities (8 `wps-core` Tools · 35+ Write Ops)

| Component | What You Can Do |
| --- | --- |
| **Writer (`.docx`)** | GB/T 9704 official document layout, OMath equations, structured heading/table edits, document comparison, tracked revisions & comments inspection, and CSV/JSON batch mail-merge. |
| **ET Spreadsheets (`.xlsx`)** | Chunked bounded reads/writes for large sheets, formula-diff DRC, data validation, conditional formatting, subtotals, sheet protection, pivot audits, and dynamic dual-plane routing. |
| **WPP Presentations (`.pptx`)** | Canonical `saved_ooxml` animation timelines (16+ effects, shape-click triggers, Morph), combo/dual-axis embedded-workbook charts, masters, SmartArt, speaker notes, cross-deck slide copying, and layout DRC contact sheets. |
| **OFD (`.ofd`)** | Native OFD creation, bounded page windowing, structural verification, and build-gated WPS Writer `wdFormatOFD (25)` export. |

<details>
<summary><strong>View all 8 registered <code>wps-core</code> MCP tools</strong></summary>

1. `wps_status` — report scoped `--root`, operation counts, animation authority, and installed WPS build capability evidence.
2. `wps_discover_ops` — bilingual (Chinese/English) search over all read/write operation contracts and parameter schemas.
3. `wps_inspect` — bounded inspection with SHA-256 revision hash (`default`, `revisions`, `comments`, `features`, `pivots`, `animations`, `masters`, `combo_chart`, `smartart`, `notes`).
4. `wps_execute_op` — run a single read or WAL-keyed write operation.
5. `wps_apply_plan` — stage ordered multi-step `WpsOpPlan` pipelines with checkpoint resume and verified atomic publication.
6. `wps_verify_and_preview` — run Writer/ET/WPP/OFD DRC and optionally build a WPP PNG contact sheet (up to 30 pages).
7. `wps_job_status` — inspect persistent WAL job state and paginate journal/published artifacts.
8. `wps_job_cancel` — cancel or request safe stage-boundary cancellation of an active job.

</details>

---

## Quickstart

### 1. Install the Zero-AGPL standalone core (`wps-core`)

```powershell
git clone https://github.com/Nolanlaw/wps-local-agent.git
cd wps-local-agent
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements-core.txt
mkdir C:\WPSWork
```

### 2. Add to your MCP client

Drop this into Claude Code (`.mcp.json`), Cursor (`~/.cursor/mcp.json`), or Antigravity (`~/.gemini/config/mcp_config.json`) — replace the paths with your absolute checkout and work directory (see [docs/MCP_CLIENTS.md](docs/MCP_CLIENTS.md) for Codex TOML and verification checklists):

```json
{
  "mcpServers": {
    "wps-core": {
      "command": "C:/path/to/wps-local-agent/.venv/Scripts/python.exe",
      "args": [
        "-X", "utf8", "-B",
        "C:/path/to/wps-local-agent/wps_core_mcp.py",
        "--root", "C:/WPSWork"
      ],
      "env": {
        "PYTHONIOENCODING": "utf-8"
      }
    }
  }
}
```

> **Release Profiles:**
> - **Core (`wps_core_mcp.py` + `requirements-core.txt`)** — Recommended standalone install: **Apache-2.0 / Zero AGPL** ([SBOM-core.json](SBOM-core.json)).
> - **Archived `legacy-compat` (`wps_compact_mcp.py` + `requirements.txt`)** — Optional separate venv for existing 260-op live COM integrations pulling upstream `wps-mcp==2026.10.30` (`AGPL-3.0-only`). See [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).

---

## Try Asking Your Agent

- *"Use `wps_apply_plan` to generate a GB/T 9704 formatted official notice in `notice.docx` with an OMath equation and also create an archival `notice.ofd`, then verify both with `wps_verify_and_preview`."*
- *"Audit `q4_budget.xlsx` using ET formula-diff DRC, add conditional formatting and data validation rules into `q4_budget_checked.xlsx`, and verify no unknown workbook parts were lost."*
- *"Add shape-click fade trigger groups and a dual-axis combo chart to `pitch_deck.pptx` via canonical saved-OOXML, reopen with `wps_inspect(view='animations')`, and verify layout DRC."*

---

## Benchmark & Live Evidence

`WpsProBench` runs **30 bilingual professional office tasks** (5 groups × 6: Writer, ET, WPP, OFD, Reliability) plus **4 metamorphic properties** and **24 chaos/control trials**:

| Verification Surface | Observed Result | Scope & Notes |
| --- | --- | --- |
| **WpsProBench (30 tasks / 5 groups)** | **`30/30`** (`100%`) | Writer `6/6`, ET `6/6`, WPP `6/6`, OFD `6/6`, Reliability `6/6`; P50 `234.96 ms` / P95 `4,671.76 ms` |
| **OPC Unknown-Part Integrity** | **`6/6`** checked · **`0`** damaged | Custom opaque XML parts, relationships, and non-target metadata survive edits byte-intact |
| **Metamorphic & Chaos Suite** | **`18/18`** defects caught · **`0/6`** false positives | Malformed top-level args rejected (`additionalProperties: false`), path escape blocked, WAL conflict/recovery verified |
| **Automated Test Suites** | **`77/77`** clean-room `pytest` (`65` subtests) · **`50/50`** legacy `unittest` | Real MCP stdio verified on both `2026-07-28` & `2025-11-25` with child-process `wps_mcp` import abort guard |
| **Live Host Probes (`WPS 12.1.0.29690`)** | **`wpsapiex.dll` 6/6 IIDs verified** | Verified `_DocumentEx.IsTypographyFinished`, `_WorkbookEx.ConvertToMarkdown`, Writer PDF (`17`) & OFD (`25`), disabled failing `_WorkbookEx.ExportOfd`/`_PresentationEx.Locked` (`0x80004005`), and confirmed `AddTriggerEffect` drops `p:timing` on save |

<details>
<summary><strong>Reproduce WpsProBench, Tests & SPDX-2.3 SBOM Audit</strong></summary>

```powershell
$py = '.\.venv\Scripts\python.exe'
& $py -B benchmarks/wps_pro_bench.py --list
& $py -B benchmarks/wps_pro_bench.py --output "$env:TEMP/wps_pro_bench_smoke.json"
& $py -B scripts/generate_sbom.py --check
& $py -m pip install pytest
& $py -B -m pytest -q -p no:cacheprovider
```

</details>

<details>
<summary><strong>Optional Experimental Track: <code>experimental/wps_jsapi_addin/</code></strong></summary>

Includes an optional `publish.xml` WPS JSAPI add-in scaffold under `experimental/wps_jsapi_addin/` for operators exploring in-host ribbon/JSAPI extensions separately from the zero-AGPL Python core.

</details>

---

## License & Compliance

- **Repository License**: Licensed under the **[Apache License, Version 2.0](LICENSE)** (see [NOTICE](NOTICE) and [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)).
- **Zero-AGPL Core SBOM**: Verified via SPDX-2.3 [SBOM-core.json](SBOM-core.json) (`37` runtime distributions, `67` relationships, `0` AGPL declarations). The optional archived `legacy-compat` profile is strictly isolated in its own environment.
- **Disclaimer**: Independent project — not affiliated with, endorsed by, or sponsored by Kingsoft Office Software Corporation Limited (WPS Office).

---

> **Related Independent Projects** *(100% separate repositories with zero shared runtime or cross-repo imports)*:
> [`illustrator-local-agent`](https://github.com/Nolanlaw/illustrator-local-agent) (Adobe Illustrator prepress & vector MCP) · [`acrobat-local-agent`](https://github.com/Nolanlaw/acrobat-local-agent) (Adobe Acrobat & forensic PDF MCP)
