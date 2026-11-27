# WPS Core MCP clients / 客户端接入

Install the [core profile](../README.md) and create a local work directory for saved files. Each template assumes the checkout is at `C:/WPSCore` and the work directory is `C:/WPSWork`. Replace those absolute paths and keep the argument boundaries shown. The executable comes from the standalone core environment.

先安装[核心版](../README.zh-CN.md)，再建立本机文档工作目录。将模板中的仓库路径、虚拟环境解释器和工作根目录改为本机绝对路径。客户端启动 Python 后，通过 stdio 发送工具请求。

## Claude Code

Add this entry in the project's `.mcp.json`, approve the project server when prompted, and open `/mcp` to check its connection. [Claude Code MCP documentation](https://code.claude.com/docs/en/mcp)

```json
{
  "mcpServers": {
    "wps-core": {
      "type": "stdio",
      "command": "C:/WPSCore/.venv/Scripts/python.exe",
      "args": ["-X", "utf8", "-B", "C:/WPSCore/wps_core_mcp.py", "--root", "C:/WPSWork"]
    }
  }
}
```

## Codex

Add the table to `~/.codex/config.toml` or a trusted project's `.codex/config.toml`. In a new session, use `codex mcp list` to confirm the configured server and call `wps_status` to confirm the connection. [Codex MCP documentation](https://developers.openai.com/codex/mcp)

```toml
[mcp_servers.wps-core]
command = "C:/WPSCore/.venv/Scripts/python.exe"
args = ["-X", "utf8", "-B", "C:/WPSCore/wps_core_mcp.py", "--root", "C:/WPSWork"]
```

## Antigravity

In Antigravity IDE, use **MCP Servers → Manage MCP Servers → View raw config**. Put the entry under `mcpServers` in the workspace's `.agents/mcp_config.json` or the global `~/.gemini/config/mcp_config.json`. [Antigravity MCP documentation](https://antigravity.google/docs/mcp)

```json
{
  "mcpServers": {
    "wps-core": {
      "command": "C:/WPSCore/.venv/Scripts/python.exe",
      "args": ["-X", "utf8", "-B", "C:/WPSCore/wps_core_mcp.py", "--root", "C:/WPSWork"]
    }
  }
}
```

## Cursor

Add the entry to the project's `.cursor/mcp.json` or the global `~/.cursor/mcp.json`. Enable the server for the local project under **Customize → MCP**. [Cursor MCP documentation](https://cursor.com/docs/mcp)

```json
{
  "mcpServers": {
    "wps-core": {
      "command": "C:/WPSCore/.venv/Scripts/python.exe",
      "args": ["-X", "utf8", "-B", "C:/WPSCore/wps_core_mcp.py", "--root", "C:/WPSWork"]
    }
  }
}
```

## Connection checklist / 实测核对表

The test parses each example, replaces the three example paths with the running clean interpreter, repository script and an isolated work root, and launches the exact command and arguments. It then performs `tools/list` and `wps_status` over real stdio. The four desktop clients' own configuration UI and session startup are separate manual checks.

| Client | Template parsed | Command started core | Eight tools and status over stdio | Host app smoke |
| --- | --- | --- | --- | --- |
| Claude Code | Pass | Pass | Pass | Pending |
| Codex | Pass | Pass | Pass | Pending |
| Antigravity | Pass | Pass | Pass | Pending |
| Cursor | Pass | Pass | Pass | Pending |

```powershell
.\.venv\Scripts\python.exe -B -m unittest tests.test_phase4_protocol_and_sbom.ProtocolTests -v
```

After connecting in the host, call `wps_status` and confirm its `root` and `registered_tools: 8`. Call `wps_discover_ops` with `{"query":"official","language":"en"}` to find an operation and retrieve its schema. Save a disposable OFD or XLSX with `wps_execute_op`, then reopen it with `wps_inspect`. These checks exercise the selected client's actual connection, tool exposure and disk access.

## Wire contract / 线协议

On MCP `2026-07-28`, the stateless request envelope carries `io.modelcontextprotocol/protocolVersion` and `io.modelcontextprotocol/clientCapabilities` in `params._meta`. `server/discover` is optional for clients. Each stdio message is a single UTF-8 JSON line. The core also accepts the `2025-11-25` `initialize` and `notifications/initialized` handshake. Job state persists on disk across either protocol. [MCP versioning](https://modelcontextprotocol.io/specification/2026-07-28/basic/versioning) · [stdio binding](https://modelcontextprotocol.io/specification/2026-07-28/basic/transports/stdio)

```json
{"jsonrpc":"2.0","id":1,"method":"server/discover","params":{"_meta":{"io.modelcontextprotocol/protocolVersion":"2026-07-28","io.modelcontextprotocol/clientCapabilities":{}}}}
```

All eight tools advertise `additionalProperties: false` at the argument root and reject unknown keys during validation. A malformed write yields a tool error before publication or journal creation. Query `wps_discover_ops` for the additional schema governing each operation's `params`. The wire tests exercise all eight tools, both protocol paths, and a child process with a guard that aborts on any `wps_mcp` import attempt.

核心服务采用普通的 `tools/call` 返回，当前未声明 `io.modelcontextprotocol/tasks`。客户端可用 `wps_job_status` 查持久作业状态，并用 `wps_job_cancel` 取消或请求在安全边界停止。两者是业务工具。未来可选适配器可把作业映射为服务器生成且绑定调用方的 task ID，用 `tasks/get` 轮询、用 `tasks/cancel` 请求取消。协议的 `tasks/update` 用于响应 task 的输入请求，WAL 不需要该映射。只有双方声明扩展能力后，适配器才可返回 `resultType: "task"`。[MCP Tasks 扩展](https://tasks.extensions.modelcontextprotocol.io/specification/2026-07-28/tasks)
