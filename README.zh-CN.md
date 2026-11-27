# WPS Local Agent

[English](README.md) · [MCP 客户端接入](docs/MCP_CLIENTS.md) · [架构与实测](docs/ARCHITECTURE.md)

通过本机 MCP stdio 生成、编辑和检查 WPS 文字、表格、演示与 OFD。核心服务可以直接处理保存态文件。需要刷新字段、重算或打印导出时，服务按当前 WPS 构建的实证能力选择原生自动化路径。

## 在 Windows 安装核心版

使用 64 位 Python 3.12。需要原生刷新、重算或导出时，另行安装桌面 WPS。

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements-core.txt
```

建立用于存放输入和产物的工作目录。MCP 客户端的 `command` 指向 `.venv/Scripts/python.exe` 的绝对路径，把以下参数中的目录替换为本机路径。

```json
["-X", "utf8", "-B", "C:/WPSCore/wps_core_mcp.py", "--root", "C:/WPSWork"]
```

1. 调用 `wps_status` 核对工作根目录，以及本机 Writer 与 ET 构建。
2. 用 `wps_discover_ops` 按中文或英文搜索。以准确的操作名再次查询可取得该操作的参数 Schema。
3. 单次操作走 `wps_execute_op`，多步任务走 `wps_apply_plan`。每项写入使用稳定的操作键和新的输出路径。大表格通过本机 CSV 或 JSON 文件引用传入计划。
4. 用 `wps_inspect` 重读产物，再用 `wps_verify_and_preview` 跑对应格式的检查。发布回执与作业历史可用 `wps_job_status` 查询。

[四端配置与协议实测](docs/MCP_CLIENTS.md) · [WpsOpPlan 示例](ir/WpsOpPlan.md)

## 双发行配置

| 配置 | 依赖与入口 | 用途 |
| --- | --- | --- |
| 核心版 | `requirements-core.txt`、`wps_core_mcp.py` | 新安装默认使用。已核对的 Python 运行依赖闭包有 0 项 AGPL 声明。[SPDX 清单](SBOM-core.json) |
| 冻结归档 `legacy-compat` | `requirements.txt`，保留 `wps_compact_mcp.py`、`wps_server.py`、`wps_saved_presentation.py` | 供已有集成使用独立环境，其中 `wps-mcp==2026.10.30` 采用 AGPL-3.0-only。[上游软件包](https://github.com/ELDment/wps-mcp) |

## 复测 WpsProBench

WpsProBench 包含 30 题中英文办公场景，运行时生成输入并重读实际产物评分。题目覆盖原生公文样式和修订、表格类型和公式、可编辑演示部件、OFD 结构与签章覆盖声明，以及发布中断后的恢复。JSON 报告记录每题结果、P50/P95 耗时、不透明 OPC 部件校验数和核心依赖许可核对结果。

```powershell
$python = '.\.venv\Scripts\python.exe'
& $python -B benchmarks/wps_pro_bench.py --list
& $python -B benchmarks/wps_pro_bench.py --output "$env:TEMP/wps_pro_bench_smoke.json"
& $python -B scripts/generate_sbom.py --check
& $python -m pip install pytest
& $python -B -m pytest -q -p no:cacheprovider
```

可用 `--case WP03` 单独复测可编辑双轴图表。某题失败时仍可读取 JSON 报告，CLI 返回非零退出码。归档环境可独立执行 `python -B -m unittest discover -s tests -p "test_*.py" -v` 复核。[基准方法与原生实测](docs/ARCHITECTURE.md)
