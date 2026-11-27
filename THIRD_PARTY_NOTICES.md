# Third-Party Notices & Compliance Boundaries

`wps-local-agent` (including the standalone `wps-core` MCP server, engines, IR, verifiers, and `WpsProBench`) is licensed under the **Apache License, Version 2.0** (see [LICENSE](LICENSE)).

## 1. Trademark & Non-Affiliation Notice

This repository is an independent local integration project. It is **not** affiliated with, endorsed by, or sponsored by **Kingsoft Office Software Corporation Limited**. WPS, WPS Office, WPS Writer, WPS Spreadsheets (ET), and WPS Presentation (WPP) are trademarks of Kingsoft Office Software Corporation Limited.

## 2. Two Strictly Isolated Profiles (Zero-AGPL Core vs. Archived Legacy Compat)

| Profile | Entry Point & Requirements | License Posture |
| --- | --- | --- |
| **Standalone Core (`wps-core`, Recommended)** | `wps_core_mcp.py` + `requirements-core.txt` | **Apache-2.0** repository code + **0 AGPL** runtime dependency closure (verified by `SPDX-2.3` [SBOM-core.json](SBOM-core.json) and automated import-guard tests that abort on any `wps_mcp` import). |
| **Archived `legacy-compat` (Optional, Isolated Venv Only)** | `wps_compact_mcp.py`, `wps_server.py`, `wps_saved_presentation.py` + `requirements.txt` | Preserved untouched (`0 diff` vs `v0.1.0`) for legacy live-COM compatibility. Installing `requirements.txt` pulls upstream [`wps-mcp==2026.10.30`](https://github.com/ELDment/wps-mcp), which is licensed under **AGPL-3.0-only**. Keep it in a separate virtual environment and comply with AGPL-3.0-only if you distribute or expose it over a network. |

## 3. Core Dependency Inventory

The complete SPDX-2.3 runtime closure for `wps-core` (37 runtime distributions, 0 AGPL declarations) is recorded in [SBOM-core.json](SBOM-core.json) and verified via `python -B scripts/generate_sbom.py --check`.
