# WPS JSAPI 可选实验

这是独立的 Writer、ET 和 WPP 加载项模板。功能区的“检查 JSAPI”按钮在用户点击后显示宿主名称、版本和 JSAPI 入口状态。实验清单是 manifest.json。WPS 加载时使用 ribbon.xml 和宿主生成的入口页。

运行只读诊断可以验证模板结构，并检查 Windows 的用户加载项目录和 publish.xml 是否存在。脚本只查询已有配置的文件状态。命令如下。

    python -B experimental/wps_jsapi_addin/probe_publish_addin.py

如需安装，在 WPS 支持的测试环境中用官方 wpsjs 工具创建对应组件的项目，放入这里的功能区和脚本，使用官方发布流程生成在线包。模板中的域名是占位符，条目默认为禁用。部署到自己控制的 HTTPS 地址后，在生成的 publish.html 中选择启用或卸载。实际调用能力可在测试宿主中点击按钮确认。[WPS 加载项开发和发布说明](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/wps-integration-mode/wps-addin-development/wps-addin-development-instructions)

WPS Core 的 stdio 服务可独立运行。实验目录没有自动安装入口。
