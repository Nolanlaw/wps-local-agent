<div align="center">

# WPS Local Agent

**零 AGPL 净室架构的 Windows WPS Office 本地 MCP 服务器（`Writer` · `ET` · `WPP` · `OFD`）** —— GB/T 9704 国标公文排版、OMath 公式、大表格分块与公式差异 DRC、权威 OOXML 演示动画、原生 OFD 引擎与 30 题 `WpsProBench` 基准。

[![Platform](https://img.shields.io/badge/Platform-Windows%20x64-0078D6?logo=windows&logoColor=white)](#快速开始)
[![Python](https://img.shields.io/badge/Python-3.12%2B-3776AB?logo=python&logoColor=white)](#快速开始)
[![MCP](https://img.shields.io/badge/MCP-2026--07--28%20%7C%202025--11--25-111111)](docs/MCP_CLIENTS.md)
[![License](https://img.shields.io/badge/License-Apache--2.0-2EA44F)](LICENSE)
[![Core Zero AGPL](https://img.shields.io/badge/wps--core-Zero%20AGPL%20(SPDX%202.3)-0E8A16)](SBOM-core.json)
[![WpsProBench](https://img.shields.io/badge/WpsProBench-30%2F30%20全通-blue)](#公开基准与真机实测)

[**English**](README.md) · [**快速开始**](#快速开始) · [**架构与验证口径**](docs/ARCHITECTURE.md) · [**四端接入指南**](docs/MCP_CLIENTS.md) · [**WpsOpPlan 示例**](ir/WpsOpPlan.md) · [**SPDX 账单**](SBOM-core.json)

</div>

---

## 为什么选择 WPS Local Agent？

现有的 WPS MCP 项目大多强绑定 AGPL-3.0 实时 COM 包装器，在 WPS 实机中存盘会悄悄丢掉 PPT 动画，还会破坏企业复杂模板中的未知 OPC 部件。**WPS Local Agent** 打造了完全独立的 **Apache-2.0 / 零 AGPL 净室核心 `wps-core`**，同时零改动保留了独立隔离的旧兼容入口：

| 维度 | 普通实时 COM WPS 包装器 | WPS Local Agent (`v2.0.0`) |
| --- | --- | --- |
| **协议与净室核心** | 强依赖 `wps-mcp`（`AGPL-3.0-only`） | 独立 **`wps-core`（`wps_core_mcp.py`）** 全部 37 个运行时依赖 **0 条 AGPL 声明**（[SPDX-2.3 `SBOM-core.json`](SBOM-core.json)），并内置子进程导入守卫（试图导入 `wps_mcp` 立即中止） |
| **WPP 动画与图表** | 实测 WPS `12.1.0.29690` COM `AddTriggerEffect` **存盘会丢失 `p:timing`** | 锁定 **`saved_ooxml`** 为权威动画引擎：支持 **16+ 动画**、事件触发器、平滑切换（Morph）、双轴组合图、SmartArt、备注、跨稿复制与排版 DRC 联系表 |
| **中文公文与 OFD** | 仅支持普通 DOCX 写入，缺少国标与版式文档支持 | 内置 **GB/T 9704 党政机关公文格式引擎**、**OMath 数学公式**、修订/批注/比较、批量邮件合并与原生 **OFD** 创建/分页/验真引擎 |
| **大表格（ET）工程** | 整表盲读易撑爆上下文；改数容易破坏公式链 | **分块有界读写**、**公式差异 DRC**、数据验证、条件格式、分类汇总、工作表保护、透视表审计与**动态双平面路由** |
| **事务安全与 OPC 保护** | 原位直改；容易洗掉模板里的自定义部件 | 受控工作根目录 `--root`、**SQLite WAL 日志**、乐观版本校验、全 8 工具顶层 **`additionalProperties: false`**、**6/6 未知 OPC 部件 0 损坏** |
| **旧流程兼容** | 破坏性重写 | 可选归档 `legacy-compat` 配置文件对旧 4 文件保持 **`0 diff`**，在独立虚拟环境中无缝保留原 260 项实时 COM 操作 |

---

## 分层架构

```mermaid
flowchart LR
    Client["MCP 客户端<br/>Claude Code · Cursor · Antigravity · Codex"] -->|"Stdio (MCP 2026-07-28 / 2025-11-25)"| Core["wps_core_mcp.py（Apache-2.0 · 0 AGPL）<br/>8 个顶层严格 Schema 工具"]
    Core --> Guard["工作根目录护栏 · WAL 作业日志<br/>乐观锁校验 · 中英双语操作目录"]
    Guard --> Engines["四大组件深度引擎<br/>Writer（GB/T 9704 · OMath · 修订 · 邮件合并）<br/>ET（分块 · 公式 DRC · 动态双平面路由）<br/>WPP（OOXML 动画/Morph · 组合图 · SmartArt）<br/>OFD（原生生成 · 分页 · 结构验真）"]
    Engines --> OPC["OPC 安全包编辑器<br/>（完整保留未知部件）"]
    Engines -->|"版本号门控（WPS 12.1.0.29690）"| COM["wpsapiex.dll / 桌面 COM<br/>域刷新 · Writer PDF (17) / OFD (25)"]
    OPC --> DRC["Office DRC 与联系表校验器"]
    COM --> DRC
    Legacy["可选独立 legacy-compat 虚拟环境<br/>wps_compact_mcp.py（4 入口 · 260 实时 COM）"] -.->|"严格隔离环境（AGPL-3.0-only）"| COM
```

---

## 四大组件能力矩阵（8 个 `wps-core` 工具 · 35+ 写操作）

| 组件 | 核心能力 |
| --- | --- |
| **Writer 文字（`.docx`）** | GB/T 9704 国标公文排版、OMath 数学公式、结构化标题/表格编辑、文档比较、修订与批注审阅、CSV/JSON 批量邮件合并。 |
| **ET 表格（`.xlsx`）** | 大表格分块有界读写、公式差异 DRC、数据验证、条件格式、分类汇总、工作表保护、数据透视表审计与动态双平面路由。 |
| **WPP 演示（`.pptx`）** | 权威 `saved_ooxml` 动画时间线（16+ 动效、形状点击触发组、Morph）、内嵌工作簿双轴组合图、母版、SmartArt、演讲者备注、跨稿复制与排版 DRC 联系表。 |
| **OFD 版式（`.ofd`）** | 原生 OFD 文档创建、分页窗口读取、结构合规检查，以及经版本号门控的 WPS Writer `wdFormatOFD (25)` 导出。 |

<details>
<summary><strong>展开查看全部 8 个 <code>wps-core</code> 已注册 MCP 工具</strong></summary>

1. `wps_status` —— 汇报工作根目录 `--root`、操作计数、动画权威路径及本机 WPS 安装版本实证状态。
2. `wps_discover_ops` —— 支持中英文关键词检索所有读写操作契约与参数 Schema。
3. `wps_inspect` —— 带 SHA-256 版本哈希的有界回读（支持 `default` / `revisions` / `comments` / `features` / `pivots` / `animations` / `masters` / `combo_chart` / `smartart` / `notes` 视图）。
4. `wps_execute_op` —— 执行单步读操作或带幂等 `operation_key` 的写操作。
5. `wps_apply_plan` —— 按序暂存多步 `WpsOpPlan` 流水线，支持断点续跑、关档验真与 WAL 回执发布。
6. `wps_verify_and_preview` —— 执行 Writer/ET/WPP/OFD 专项 DRC，并可拼接最多 30 页 WPP 排版审查联系表 PNG。
7. `wps_job_status` —— 查询持久化 WAL 作业状态并分页浏览日志与已发布产物。
8. `wps_job_cancel` —— 取消已受理作业或在安全阶段边界请求停止。

</details>

---

## 快速开始

### 1. 安装零 AGPL 独立核心（`wps-core`）

```powershell
git clone https://github.com/Nolanlaw/wps-local-agent.git
cd wps-local-agent
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements-core.txt
mkdir C:\WPSWork
```

### 2. 接入你的 MCP 客户端

将以下配置粘贴到 Claude Code（`.mcp.json`）、Cursor（`~/.cursor/mcp.json`）或 Antigravity（`~/.gemini/config/mcp_config.json`），将路径替换为你的绝对路径（Codex TOML 与联调清单见 [docs/MCP_CLIENTS.md](docs/MCP_CLIENTS.md)）：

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

> **两套发布档位说明**：
> - **核心版（`wps_core_mcp.py` + `requirements-core.txt`）**：推荐默认安装，**Apache-2.0 / 零 AGPL**（见 [SBOM-core.json](SBOM-core.json)）。
> - **归档 `legacy-compat`（`wps_compact_mcp.py` + `requirements.txt`）**：面向旧有 260 项实时 COM 集成的可选独立虚拟环境，依赖上游 `wps-mcp==2026.10.30`（`AGPL-3.0-only`），详见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。

---

## 试试这样对你的 Agent 说

- *“用 `wps_apply_plan` 按 GB/T 9704 公文规范生成带 OMath 数学公式的 `notice.docx`，同时产出可归档的 `notice.ofd`，并用 `wps_verify_and_preview` 验真。”*
- *“对 `q4_budget.xlsx` 执行 ET 公式差异 DRC 检查，补上条件格式和数据验证输出 `q4_budget_checked.xlsx`，并确认原有自定义工作簿部件零丢失。”*
- *“用权威 `saved_ooxml` 给 `pitch_deck.pptx` 加上形状点击淡入触发组与双轴组合图，再用 `wps_inspect(view='animations')` 回读核验并跑排版 DRC。”*

---

## 公开基准与真机实测

`WpsProBench` 包含 **30 道中英双语办公专业题**（Writer / ET / WPP / OFD / Reliability 5 组 × 6 题），以及 **4 项蜕变性质**与 **24 项混沌缺陷/对照压测**：

| 验证接触面 | 实测结果 | 口径与说明 |
| --- | --- | --- |
| **WpsProBench（30 题 / 5 分组）** | **`30/30`**（`100%`） | Writer `6/6`、ET `6/6`、WPP `6/6`、OFD `6/6`、Reliability `6/6`；P50 `234.96 ms` / P95 `4,671.76 ms` |
| **未知 OPC 部件完整性** | **`6/6`** 核查 · **`0`** 损坏 | 复杂模板中的自定义 XML 部件与关系在改写后字节完好保留 |
| **蜕变与混沌压测** | **`18/18`** 缺陷检出 · **`0/6`** 误报 | 非法顶层参数零副作用拒收（`additionalProperties: false`）、路径越界拦截、WAL 崩溃恢复全通过 |
| **全量自动化回归** | **`77/77`** 净室 `pytest`（`65` 子测）· **`50/50`** 兼容 `unittest` | 真实 MCP stdio 双协议（`2026-07-28` & `2025-11-25`）验真，含子进程 `wps_mcp` 导入中止守卫 |
| **真机宿主探针（`WPS 12.1.0.29690`）** | **`wpsapiex.dll` 6/6 IID 实测通过** | 实证 `_DocumentEx.IsTypographyFinished`、`_WorkbookEx.ConvertToMarkdown`、Writer PDF(`17`)/OFD(`25`)，显式禁用报错的 `_WorkbookEx.ExportOfd`/`_PresentationEx.Locked`（`0x80004005`），实证 `AddTriggerEffect` 存盘丢 `p:timing` |

<details>
<summary><strong>复现 WpsProBench、全量测试与 SPDX-2.3 SBOM 核验</strong></summary>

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
<summary><strong>可选实验轨道：<code>experimental/wps_jsapi_addin/</code></strong></summary>

仓库内附带独立的 `publish.xml` WPS JSAPI 加载项骨架（位于 `experimental/wps_jsapi_addin/`），便于在零 AGPL Python 核心之外按需探索宿主内功能区扩展。

</details>

---

## 开源协议与合规声明

- **仓库协议**：采用 **[Apache License 2.0](LICENSE)**（详见 [NOTICE](NOTICE) 与 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)）。
- **零 AGPL 核心 SBOM**：由 SPDX-2.3 [SBOM-core.json](SBOM-core.json) 记录并支持 `--check` 复验（37 个运行时发行包、67 条依赖关系、0 条 AGPL 声明）；可选归档 `legacy-compat` 严格隔离于独立虚拟环境。
- **商标免责**：本项目为独立第三方本地工具，与金山办公（Kingsoft Office / WPS Office）无隶属、赞助或官方背书关系。

---

> **同系列独立仓库** *(三个仓库 100% 物理与依赖隔离，无共享运行时、无跨仓导入)*：
> [`illustrator-local-agent`](https://github.com/Nolanlaw/illustrator-local-agent)（Adobe Illustrator 印前与矢量 MCP）· [`acrobat-local-agent`](https://github.com/Nolanlaw/acrobat-local-agent)（Adobe Acrobat 与取证级 PDF MCP）
