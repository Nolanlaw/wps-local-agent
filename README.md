# WPS Local Agent

在 Windows 上通过 MCP 调用 WPS Writer、表格和演示。Agent 可先搜索工具，再读取某个操作的参数，最后执行。

## 安装

需要可正常使用的桌面 WPS、对应的 Windows COM 组件与 64 位 Python 3.12。在仓库目录执行：

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

在 MCP 客户端加入 stdio 服务器，`command` 指向这个虚拟环境的 Python 绝对路径，`args` 填 `["-X", "utf8", "-B", "C:/path/wps_compact_mcp.py"]`。用 `wps_get_capabilities` 查看本机组件，再经 `wps_search_tools`、`wps_describe_tool` 和 `wps_execute_tool` 调用。执行参数填在 `params` 字段。

## 演示和办公工作流

- `wps_ppt_saved_animation/add_triggered_sequence` 为一个按钮创建一组淡入，用 `id` 和 `after` 表达前置关系。保存后的动画是可编辑的 WPS PPTX 原生效果及计时。依赖被换算为延迟，后续修改前置效果时重新调用可生成对应的延迟。
- `wps_ppt_saved_animation/copy_trigger_group` 将一个已保存的按钮触发组复制给另一组命名对象，并为组内时间节点、引用和对象生成新的映射。依赖外部节点的组、段落或 SmartArt 专有计时需要专门处理。
- `wps_ppt_saved_navigation/set_link` 给按钮写入指向同文件任意幻灯片的原生链接。用 WPS 放映实测了从第一页跳到第三页。
- `wps_ppt_saved_chart/add_editable` 创建带内嵌工作簿的可编辑原生图表。Writer 有修订、批注和邮件合并，ET 有数据、公式、图表和透视表操作。

在 WPS 12.1.0.29690 做了真实放映，两个按钮各播放四个效果，两条并行分支之后才出现最后的效果。另存后保留 8 个效果的对象、延迟和触发归属。

- [WPS 社区原生动画案例](https://bbs.wps.cn/topic/27942)
- [WPS 多触发器说明](https://plus.wps.cn/blog/p121781.html)
- [上游 wps-mcp](https://github.com/ELDment/wps-mcp)

依赖 `wps-mcp` 按其 AGPL-3.0-only 许可安装。WPS 应用由用户安装。
