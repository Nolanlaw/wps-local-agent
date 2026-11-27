# WPS Core architecture and verification / 架构与实测

## Distribution boundaries / 发行配置

| | Standalone core / 核心版 | Archived legacy-compat / 冻结归档 |
| --- | --- | --- |
| Install | `requirements-core.txt` in a dedicated Python environment | `requirements.txt` in a separate compatibility environment |
| Entrypoints | `wps_core_mcp.py` over local stdio | `wps_compact_mcp.py` and `wps_server.py`, with saved-presentation support in `wps_saved_presentation.py` |
| License evidence | Project core MIT, 37 Python runtime distributions and 0 AGPL declarations in the observed Windows AMD64 / CPython 3.12.3 closure | Installed `wps-mcp==2026.10.30` declares `AGPL-3.0-only` |
| Recheck | `python -B scripts/generate_sbom.py --check` | `python -B -m unittest discover -s tests -p "test_*.py" -v` |

[SBOM-core.json](../SBOM-core.json) records installed versions, PyPI package identifiers, dependency relationships, SPDX declarations and wheel notice RECORD digests where available. The generator follows the pinned requirements, active platform markers and transitive requirements with their extras. It rejects a discoverable or installed legacy package and accepts only the explicit set of SPDX permissive license identifiers, including all branches of compound declarations. Verification regenerates the SPDX JSON byte for byte from the same runtime snapshot. The inventory covers the Python runtime closure. Desktop WPS, the operating system and test-only distributions are distinct dependencies.

复现清单时，先以核心解释器执行 `python -B scripts/generate_sbom.py --check`。可用 `--output` 把再生清单写到另一份文件。冻结的 `requirements.txt` 保留旧版安装入口，现有使用者可在归档环境运行原生兼容工具。

## Dual-plane execution / 双平面执行

| Stage | Behavior |
| --- | --- |
| Discovery | The eight MCP tools expose 48 operation contracts with Chinese and English discovery. Tool arguments, WpsOpPlan and operation-specific models reject undeclared fields at their own validation boundaries. See [the wire and client checks](MCP_CLIENTS.md). |
| Plane A | Build-gated WPS COM for approved native operations. ET routing can select this path for a small, feature-compatible workbook with a passing profile for the exact installed build. Writer native refresh operates on a disposable document copy. |
| Plane B | Saved OOXML edits, streaming XLSX creation and OFD generation. Scale, macros, external links, unknown OPC parts or unavailable native evidence favor the saved-file path. A request that requires unavailable native semantics returns an unsupported-route result. |
| Verification | The checks reopen saved files to inspect native fields and formulas, timing and relationships, text geometry or OFD page resources and signature declarations. A local OPC patch checks permissible changed, added and removed ZIP members and preserves hashes, extension payloads and protected relationships outside those edits. |
| Publication | A stable operation key binds the plan digest to a SQLite WAL record. The job stages outputs and hashes before durable publish intent. Each output is committed individually. Replaying an interrupted job compares on-disk hashes before publishing any remaining verified staged files. |
| Handoff | The optional `handoff.manifest.v1.json` records scoped inputs, outputs, SHA-256 and operation receipts. The benchmark's consumer check resolves the paths under the configured root, rejects traversal or duplicate entries, and compares actual file digests. |

磁盘令牌记录文件身份和摘要，宿主令牌记录文档标识、代次与未保存状态。发布前重新校验两者。同一个守护器中的提交串行执行。多文件中途掉电或退出后的部分发布由 WAL 对账恢复。客户端发起修改前可先检查 `wps_inspect` 返回的文件摘要。见 [WpsOpPlan 合约](../ir/WpsOpPlan.md)。

## Native evidence on WPS 12.1.0.29690 / 本机构建实测

The P0 probe ran with the core interpreter on November 26, 2026 local time. Registration, executable and application identity agreed on build `12.1.0.29690`. All six `wpsapiex.dll` interfaces passed native QueryInterface and both the `comtypes` and pywin32 wrapper checks. Application-level reads passed for the three components. The document-level checks produced the following results.

| Interface | Observed member behavior |
| --- | --- |
| `_DocumentEx` | Both wrappers observed typography readiness change after an edit, field update returned text and readiness recovered. |
| `_WorkbookEx` | `ConvertToMarkdown` produced a readable file with the test cell marker. `ExportOfd` returned `0x80004005` and no OFD was created. The combined semantic gate failed. |
| `_PresentationEx` | `SecurityDocSaveAsEnable` read back. `Locked` returned `0x80004005`. The semantic gate failed. |

`Sequence.AddTriggerEffect` had DISPID `2012` and six arguments in the installed `wppapi.dll` type library and on both live calls. The arguments were `pShape, effectId, trigger, pTriggerShape, bookmark, Level`, with `bookmark=""` and `Level=0` explicitly supplied. The two requests targeted shapes 4 and 5 with effect 10. Both calls returned effect 0 and shape 1. The COM-generated file failed the two-button timing match on first save and reopen, so the build's COM trigger gate stayed disabled.

保存态 OOXML 对照稿的双按钮计时通过首次另存和重开后的读回。此轮原生放映在 `SlideShowSettings.Run` 处失败，画面点击结果无实证。核心演示动画继续走保存态 OOXML。原有兼容版脚本保留按钮触发、触发组复制、页内跳转与嵌入工作簿等入口。WPP 结构级基准验证了事件时间树、重复、22 种预设及 Morph 的持久化表示。

```powershell
.\.venv\Scripts\python.exe -B tests/p0_probes/probe_wps_p0.py --only all --output "$env:TEMP/wps-p0.json"
```

The probe records interface bindings, member checks and playback as separate observations. Its exit code 0 means the chosen probes obtained results. [Native probe procedure and report fields](../tests/p0_probes/README.md)

## Optional publish.xml experiment / 可选加载项实验

The `publish.xml` probe found no such file in the checked installation and user add-in paths. The JSAPI template is a manual opt-in experiment for Writer, ET and WPP. The read-only template check was exercised. Host loading and click-time JSAPI execution remain untested. The stdio core launches independently. [Experiment and official setup notes](../experimental/wps_jsapi_addin/README.md)

## WpsProBench reproducibility / 基准复测

WpsProBench uses 30 original bilingual prompts, six each for Writer, ET, WPP, OFD and engineering reliability. The input data is synthetic and recreated in a temporary directory for every case. Each task is graded against concrete properties of the reopened artifact, and the reliability group tests real SQLite state, a terminated subprocess and concurrent publication. Plane A selection is tested with a controlled capability record. Host COM and slideshow probes use the separate procedure above.

| Benchmark reference | Method adopted |
| --- | --- |
| [SheetCopilot](https://proceedings.neurips.cc/paper_files/paper/2023/hash/0ff30c4bf31db0119a6219e0d250e037-Abstract-Conference.html) | Compare persisted spreadsheet values, formulas and controls with task-specific expectations. |
| [PPT-Eval](https://microsoft.github.io/ppteval/) | Define scenario-specific slide criteria. The included DRC checks stored geometry and estimated glyph extents. |
| [WordEval](https://microsoft.github.io/WordEval/) | Inspect editable Word objects and check preservation of properties across edits. |
| [OfficeBench](https://arxiv.org/abs/2407.19056) | Grade effects spanning multiple applications by comparing the file artifacts and their handoff. |

The standards-based cases cover selected document and package invariants. The OFD checker reports resource resolution and declared signature coverage, with `cryptographic_verification: not_performed`. [GB/T 9704-2012](https://openstd.samr.gov.cn/bzgk/std/newGbInfo?hcno=F3CC9BEF482524C895FDA7A08BB4A70E) · [GB/T 33190-2016](https://openstd.samr.gov.cn/bzgk/std/newGbInfo?hcno=3AF6682D939116B6F5EED53D01A9DB5D)

```powershell
$python = '.\.venv\Scripts\python.exe'
& $python -B benchmarks/wps_pro_bench.py --list
& $python -B benchmarks/wps_pro_bench.py --output "$env:TEMP/wps_pro_bench_smoke.json"
& $python -B -m unittest tests.test_phase4_metamorphic_chaos -v
```

The JSON lists each attempted case and its read-back evidence. P50 is the median and P95 uses nearest rank across case runtimes, including fixture setup, execution and verification. The reported OPC count covers the injected opaque ZIP members audited in the relevant cases. The validated full run passed 30 of 30 with six opaque-member comparisons and zero damaged members.

另有四条蜕变关系覆盖公文复检幂等、拆簿再合并保留重复行、同一 PPTX 连续编辑后的部件摘要，以及 OFD 抽取再生成后文本严格相等。抗作弊测试用同一组检查器验收六个合法对照，再检测十八个单项缺陷，覆盖脱靶签章引用、不透明部件篡改及交接清单路径穿越等。实测 18/18 检出，合法对照 0/6 误报。
