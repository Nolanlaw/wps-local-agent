# WPS Local Agent

[简体中文](README.zh-CN.md) · [MCP client setup](docs/MCP_CLIENTS.md) · [Architecture and verification](docs/ARCHITECTURE.md)

WPS Local Agent exposes editable Writer, ET, WPP and OFD workflows through local MCP stdio. The core works with saved files, and uses Windows WPS automation for operations such as field refresh and host export when the installed build has the required capability evidence.

## Install the core on Windows

Use 64-bit Python 3.12. Install desktop WPS when you need native refresh, recalculation or export.

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements-core.txt
```

Create a work directory for your inputs and outputs. Set the MCP client's command to the absolute path of `.venv/Scripts/python.exe` and use these arguments with your own absolute paths.

```json
["-X", "utf8", "-B", "C:/WPSCore/wps_core_mcp.py", "--root", "C:/WPSWork"]
```

1. Call `wps_status` to confirm the root and installed Writer and ET builds.
2. Search in English or Chinese with `wps_discover_ops`. Request the exact operation name to retrieve its parameter schema.
3. Run a single operation with `wps_execute_op` or pass an ordered `WpsOpPlan` to `wps_apply_plan`. Give each write a stable operation key. Use separate output paths and reference local CSV or JSON for large tables.
4. Reopen the output through `wps_inspect` and use `wps_verify_and_preview` for format-specific checks. Use `wps_job_status` to read the saved job receipt.

[Four client templates and protocol checks](docs/MCP_CLIENTS.md) · [WpsOpPlan examples](ir/WpsOpPlan.md)

## Release profiles

| Profile | Dependencies and entry point | Use |
| --- | --- | --- |
| Core | `requirements-core.txt` and `wps_core_mcp.py` | Standalone new installations. The observed runtime closure contains zero AGPL declarations. [SPDX inventory](SBOM-core.json) |
| Archived `legacy-compat` | `requirements.txt` and the preserved `wps_compact_mcp.py`, `wps_server.py` and `wps_saved_presentation.py` modules | Existing integrations use a separate environment with `wps-mcp==2026.10.30` under AGPL-3.0-only. [Upstream package](https://github.com/ELDment/wps-mcp) |

## Run WpsProBench

WpsProBench contains 30 bilingual professional office tasks with generated inputs and saved-artifact grading. The benchmark exercises document structure, revisions, spreadsheet types and formulas, editable presentation assets, OFD declarations and recovery after an interrupted publication. The report includes per-task outcomes, P50/P95 latency, audited opaque OPC part counts and the core dependency license result.

```powershell
$python = '.\.venv\Scripts\python.exe'
& $python -B benchmarks/wps_pro_bench.py --list
& $python -B benchmarks/wps_pro_bench.py --output "$env:TEMP/wps_pro_bench_smoke.json"
& $python -B scripts/generate_sbom.py --check
& $python -m pip install pytest
& $python -B -m pytest -q -p no:cacheprovider
```

Use `--case WP03` to rerun the embedded-workbook chart scenario by itself. The CLI writes a JSON report even when a case fails and returns a nonzero exit code. The archived profile can be checked independently with `python -B -m unittest discover -s tests -p "test_*.py" -v`. [Benchmark method and native test results](docs/ARCHITECTURE.md)
