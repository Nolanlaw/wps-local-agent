# WpsOpPlan 保存文件契约

在清洁室环境中用项目根目录启动服务。把 root 指向本次任务专用目录。相对路径以 root 为基准，输出使用新的文件名。

    python -B wps_core_mcp.py --root C:/work/office-job

通过 wps_discover_ops 获取中英文目录与单项 JSON Schema。查询时传 operation 获取精确参数，或传 compatibility=true 查阅旧目录里的迁移关系。迁移目标使用保存文件参数。以旧 Writer revisions.accept 为例，必需参数是 source 和 output，action 已绑定。读取类操作可以直接执行。写入类操作需要稳定的 operation_key。

## CSV 数据引用

以下 JSON 是 wps_apply_plan 的参数。et.create 将 CSV 按原文字面值逐行写入。JSON 输入使用扩展名 .json 和行数组，单元格可使用 schema 中的公式、日期或错误类型。后续操作可以读取同一计划中已经完成的阶段产物。

    {
      "plan": {
        "version": 1,
        "operation_key": "reports-2026-11",
        "checkpoints": true,
        "handoff_manifest": "handoff.manifest.v1.json",
        "operations": [
          {
            "op": "et.create",
            "params": {
              "output": "sales.xlsx",
              "sheets": [{"name": "Sales", "data": {"path": "sales.csv"}}]
            }
          }
        ]
      }
    }

mail_merge_batch 通过 data 引用表头固定的 CSV 或对象数组 JSON。output_dir 是已存在的目录。文件名由 prefix 和从 1 开始的行号生成。批量回填自动记录逐件检查点。在发布前中断时，用同一 operation_key 和同一请求重试，服务会核对已暂存产物及输入摘要。若只需观察作业，使用 wps_job_status 的历史与产物分页。

## ET 原生能力

OPC 写入以保存文件为依据。et.route 会报告规模、宏、外部关系、未知 OPC 部件及已验证的构建能力对选路的影响。准备本机 Plane A 时，可以用独立测试工作簿验证当前 WPS 的版式、重算和 PDF 导出，并把结果保存在指定任务根目录下。

    python -B -m spreadsheet.probe_native_et --root C:/work/office-job

Plane A 的能力标记按确切版本和操作读取。et.configure 支持保存文件版式及工作表设置，et.write_routed 适用于可在本地精编与 COM 重算之间选择的写入。et.export_routed 使用通过探针的 ET 导出打印 PDF。
