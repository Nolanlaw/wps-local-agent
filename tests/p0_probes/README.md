# WPS P0 验收

从仓库目录执行。新模块的依赖清单是 `requirements-core.txt`。`requirements.txt` 是现有四入口使用的 legacy-compat 配置，包含 AGPL-3.0-only 的 `wps-mcp`。核心和 OFD 检查器可以单独导入。保存态 PPTX 和原 MCP 入口使用 MCP 2.3 的异常及服务接口。

## 离线测试

```powershell
py -3.12 -m unittest discover -s tests -p "test_*.py" -v
& 'E:/AI/agent-capabilities/runtimes/desktop-office-agent/.venv/Scripts/python.exe' -m unittest discover -s tests -p "test_*.py" -v
```

系统 Python 缺少 MCP 2.3 接口时，依赖该接口的用例会显示跳过。旧兼容环境缺少 `comtypes` 时，已安装类型库绑定用例会显示跳过。两套环境都会运行 WAL、双令牌、OPC、OFD 和清洁室隔离用例。

## Windows 宿主探针

用独立 64 位 Python 3.12 环境运行三项实验。报告和能力画像写入指定目录。探针创建并关闭临时测试文档。放映核查可能短暂打开测试窗口，自动点击只发送到已核对所有权的放映窗口。

```powershell
$probeRoot = Join-Path $env:TEMP 'wps-p0'
$probeVenv = Join-Path $probeRoot 'venv'
py -3.12 -m venv $probeVenv
$probePython = Join-Path $probeVenv 'Scripts/python.exe'
& $probePython -m pip install -r requirements-core.txt
& $probePython -B tests/p0_probes/probe_wps_p0.py --only all --output (Join-Path $probeRoot 'report.json') --profile-dir (Join-Path $probeRoot 'profiles')
```

`--only` 还接受 `wpsapiex`、`wpp_trigger` 和 `publish_xml`。退出码 `0` 表示选中的实验已取得结果，具体结论见各项状态。退出码 `2` 表示有实验受运行环境或前置检查阻挡，退出码 `1` 表示探针执行报错。报告会保留已完成的实验。

- `wpsapiex` 分别记录六个 IID 的原生 QI、`comtypes` 强绑定和 pywin32 包装，以及每种包装下的成员读回。实例只打开探针文档时才测试 `SilentOpenMode` 与 `DisplayAlerts` 的设置和恢复。这些读回无法推断任意文件的弹窗行为。
- `wpp_trigger` 使用独立样本对照保存态 OOXML 与 COM。`AddTriggerEffect` 的 DISPID 是 2012，探针核对本机和活动对象的六参签名，显式传入 `bookmark=""` 和 `Level=0`。门禁要求触发效果保存重开后仍指向对应 shape，复制页保留效果，关最后一份文档后能重连，并在两次放映中分别按 A→B 和 B→A 核对目标显示。任何一项缺少正证据时，画像选用保存态 OOXML。
- `publish_xml` 仅检查安装目录、用户加载项目录和指定注册表策略键。报告中的文件存在性和运行加载测试是独立字段。

## 核心接口

- `Ledger.accept` 将操作键绑定到排序后的 UTF-8 JSON 摘要。`advance` 按版本推进状态，`publish` 在调用短时文件提交前写入持久意图。中断或部分完成时先读取目标文件，再用 `reconcile` 记录实际结果。取消返回 `cancelled`、`requested`、`reconcile_required` 或 `too_late`。
- `SessionGuard.capture` 捕获磁盘身份与宿主文档版本。`publish` 比对暂存文件摘要、目标磁盘版本和宿主版本，验证同卷后原子发布。调用方为同一文档共享守护器，并在宿主更新时维护代次。外部编辑器独立写入同一路径时存在操作系统级竞争。
- `assert_local_edit` 接收修改、新增和删除的部件白名单，校验其他 ZIP 项的 SHA-256，以及 OPC 内容类型、关系、VBA 和扩展标记。
- `inspect_ofd` 返回文档、页面资源、文本和签名覆盖声明。签名输出的 `cryptographic_verification` 为 `not_performed`。
