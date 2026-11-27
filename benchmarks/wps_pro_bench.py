# SPDX-License-Identifier: Apache-2.0
"""Run 30 public, bilingual saved-office and reliability scenarios."""

import argparse
from collections import Counter
from dataclasses import dataclass
import json
from math import ceil
from pathlib import Path
import platform
from statistics import median
import sys
from tempfile import TemporaryDirectory
from time import perf_counter
from typing import Callable

ROOT = Path(__file__).resolve().parents[1]
if __package__ in (None, ""):
    sys.path.insert(0, str(ROOT))

from benchmarks import presentation_ofd_cases as pw, reliability_cases as sys_cases, writer_et_cases as we
from benchmarks.checks import OpaquePartAudit
from scripts.generate_sbom import core_sbom


@dataclass(frozen=True)
class Case:
    id: str
    group: str
    zh: str
    en: str
    run: Callable


CASES = (
    Case("WR01", "Writer", "按 GB/T 9704-2012 制作红头移交通知，保留书签引用、分页表头和单双页页码。",
         "Draft a GB/T 9704-2012 official transfer notice with a bookmark reference, repeating headers and facing page numbers.", we.official),
    Case("WR02", "Writer", "为边坡位移学位论文插入可编辑分式、根式、目录、题注及交叉引用。",
         "Add editable fractions, radicals, a table of contents, captions and cross-references to a slope displacement thesis.", we.thesis),
    Case("WR03", "Writer", "比较合同的两个交付期限版本，以原生修订保留旧值和新值。",
         "Compare two contract deadline drafts and retain the old and new values as attributed native revisions.", we.comparison),
    Case("WR04", "Writer", "把同一合同修订分别接受和拒绝，保存供会签的两个版本。",
         "Save separate copies for approval by accepting and rejecting the same contract revisions.", we.review_disposition),
    Case("WR05", "Writer", "对原始坐标条款添加锚定批注和回复，完成复核后标记解决。",
         "Anchor a comment to the coordinate clause, record a reply and resolve the review thread.", we.comments),
    Case("WR06", "Writer", "用 CSV 回填 12 份移交通知，保留跨文字块占位符的样式和档案号的前导零。",
         "Merge 12 CSV records into transfer notices while retaining split-run title styling and zero-padded archive IDs.", we.mail_merge),
    Case("ET01", "ET", "向已保存的巡检台账批写 126,000 个单元格，保留原始说明页。",
         "Batch-write 126,000 cells into an existing inspection ledger while keeping its legend sheet.", we.bulk_write),
    Case("ET02", "ET", "保存前导零记录号、本地采样时刻和以等号开头的纯文本。",
         "Persist a zero-padded record ID, a native local sampling timestamp and a literal string beginning with '='.", we.types_and_dates),
    Case("ET03", "ET", "比较台账公式变更，兼容既有 #N/A 并检出新增 #REF!。",
         "Check ledger formula edits against the baseline, retaining the known #N/A and catching a new #REF!.", we.formula_diff),
    Case("ET04", "ET", "按成本阈值筛选汇总两站台账，按列名对齐不同的列顺序。",
         "Consolidate two station ledgers above a cost threshold and align differing column orders by their headers.", we.conditional_consolidation),
    Case("ET05", "ET", "按站点拆簿再合并，保留重复行、表头和前导零。",
         "Split a workbook by station and merge it again while preserving duplicate rows, headers and zero padding.", we.split_by_station),
    Case("ET06", "ET", "为分区账目设置列表验证、数据条、折叠小计和单元格锁定。",
         "Set a list validation rule, data bars, a collapsed subtotal outline and cell protection on a regional ledger.", we.controls),
    Case("WP01", "WPP", "为水位汇报创建按钮触发、并行和依次动画，设置重复次数及按字符平滑切换。",
         "Build a button-triggered briefing timeline with parallel and dependent effects, repetition and by-character Morph.", pw.event_tree),
    Case("WP02", "WPP", "写入至少 16 种可编辑预设，保留两个独立触发组、运动路径和旋转。",
         "Compile at least 16 editable presets, two trigger groups, motion paths and rotation.", pw.animation_presets),
    Case("WP03", "WPP", "制作季度成本与完成率双轴柱线图，核对可编辑内嵌工作簿。",
         "Create a dual-axis cost/completion chart and check its editable embedded workbook.", pw.combo_chart),
    Case("WP04", "WPP", "仅修改 SmartArt 的复核节点，并保留版式、颜色和快速样式。",
         "Edit a SmartArt review node without changing its layout, colors or quick style.", pw.smartart),
    Case("WP05", "WPP", "跨稿复制带演讲者备注的汇报页，保存其母版和内部跳转关系。",
         "Copy a briefing slide across decks while retaining its notes, master and internal navigation.", pw.cross_deck),
    Case("WP06", "WPP", "检出指定文本框的严重溢出和相邻形状的遮挡，接受正常版式。",
         "Flag a severely overflowing caption and overlapping foreground shapes, and accept the clean layout.", pw.layout),
    Case("OF01", "OFD", "按 GB/T 33190-2016 的结构生成一份纵向封面和横向附录。",
         "Create a portrait cover and a landscape appendix using the GB/T 33190-2016 package structure.", pw.ofd_structure),
    Case("OF02", "OFD", "保存中英混排巡查记录，并严格核对文本、空格和先后顺序。",
         "Save a bilingual inspection record and verify its text, spaces and logical order exactly.", pw.ofd_text),
    Case("OF03", "OFD", "检查页面到资源清单、清单到内嵌 PNG 及 PNG 像素的可读性。",
         "Resolve the page resource list and embedded PNG, then confirm the image bytes decode to the expected pixels.", pw.ofd_resources),
    Case("OF04", "OFD", "读取一份声明覆盖正文和页面的签章索引，核对 FileRef、CheckValue 和签章载荷。",
         "Inspect the signature index claiming document and page coverage and check its FileRef, CheckValue and payload.", pw.ofd_signature),
    Case("OF05", "OFD", "区分未签章文件和仅声明覆盖正文、遗漏页面的文件。",
         "Distinguish an unsigned file from one whose signature declaration omits a document page.", pw.ofd_coverage_gap),
    Case("OF06", "OFD", "一次提交 ET、Writer 和 OFD 归档件，以交接清单读回全部输入和产物 SHA-256。",
         "Publish ET, Writer and OFD archival copies together and verify source and output hashes from their handoff manifest.", pw.ofd_handoff),
    Case("RE01", "Reliability", "按工作簿大小、部件和构建实证分流，核对小表和未知部件各自的路径。",
         "Route a small workbook and an opaque vendor workbook using their package facts and a controlled build attestation.", sys_cases.dual_plane),
    Case("RE02", "Reliability", "用 WpsOpPlan 外部 CSV 引用处理 40,000 行，验证大任务落到保存态路径。",
         "Process 40,000 file-backed CSV rows with a WpsOpPlan and verify the saved-file route for large input.", sys_cases.large_external_csv),
    Case("RE03", "Reliability", "首个归档件发布后中止子进程，重启并对账，保留已成功发布的文件。",
         "Terminate a subprocess after its first published artifact, then reconcile without rewriting that artifact.", sys_cases.wal_crash),
    Case("RE04", "Reliability", "拒绝过期宿主和磁盘令牌，验证两个并发提交者只有一个可以写入。",
         "Reject stale host and disk tokens and verify that exactly one of two concurrent publishers can commit.", sys_cases.dual_tokens),
    Case("RE05", "Reliability", "构建不匹配、保存重开失败或画像损坏时，降级到保存态路径。",
         "Fall back to saved files on a build mismatch, failed save/reopen evidence or a corrupt capability profile.", sys_cases.capability_downgrade),
    Case("RE06", "Reliability", "阻断旧依赖载入，在核心环境独立写出并检查 OFD，同时审计依赖闭包许可。",
         "Block legacy imports, publish and reopen OFD in the isolated core, and audit the dependency closure's license declarations.", sys_cases.clean_room),
)


def description(case):
    return {"id": case.id, "group": case.group, "prompt_zh": case.zh, "prompt_en": case.en}


def run(cases):
    results = []
    with TemporaryDirectory(prefix="wps-pro-bench-") as directory:
        for case in cases:
            working = Path(directory) / case.id
            working.mkdir()
            audit = OpaquePartAudit()
            start = perf_counter()
            row = description(case)
            try:
                row.update(passed=True, checks=case.run(working, audit))
            except Exception as error:
                row.update(passed=False, error={"type": type(error).__name__, "message": str(error)})
            row.update(latency_ms=round((perf_counter() - start) * 1000, 3),
                       opaque_opc_parts_checked=audit.checked, opaque_opc_parts_damaged=audit.damaged)
            results.append(row)

    counts = Counter(row["group"] for row in results)
    successes = Counter(row["group"] for row in results if row["passed"])
    times = sorted(row["latency_ms"] for row in results)
    checked = sum(row["opaque_opc_parts_checked"] for row in results)
    damaged = sum(row["opaque_opc_parts_damaged"] for row in results)
    full_suite = len(results) == len(CASES)
    try:
        sbom = core_sbom()
        license_result = {"verified": True, "runtime_distributions": len(sbom["packages"]) - 1,
                          "agpl_declared_packages": 0}
    except (OSError, ValueError) as error:
        license_result = {"verified": False, "agpl_declared_packages": None, "error": str(error)}
    passed = sum(successes.values())
    return {
        "schema": "wps.pro.bench.v1", "benchmark": "WpsProBench", "full_suite": full_suite,
        "python": platform.python_version(), "platform": platform.system(), "machine": platform.machine(),
        "ok": passed == len(results) and license_result["verified"] and damaged == 0 and (not full_suite or checked >= 6),
        "cases": len(results), "passed": passed, "failed": len(results) - passed, "pass_rate": passed / len(results),
        "latency_ms": {"p50": round(median(times), 3), "p95": times[ceil(.95 * len(times)) - 1],
                       "scope": "fixture generation, execution and saved-artifact verification",
                       "percentiles": "median and nearest-rank P95 over attempted cases"},
        "groups": {name: {"cases": total, "passed": successes[name]} for name, total in counts.items()},
        "unknown_opc_parts_checked": checked, "unknown_opc_parts_damaged": damaged,
        "agpl_declared_packages": license_result["agpl_declared_packages"], "core_license": license_result,
        "results": results,
    }


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, help="write a UTF-8 JSON report to this path")
    parser.add_argument("--list", action="store_true", help="print the bilingual task catalog as JSON")
    parser.add_argument("--case", action="append", choices=[case.id for case in CASES], help="run a selected case ID")
    args = parser.parse_args(argv)
    selected = [case for case in CASES if not args.case or case.id in args.case]
    if args.list:
        print(json.dumps([description(case) for case in selected], ensure_ascii=True, indent=2))
        return 0

    report = run(selected)
    if args.output:
        args.output.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        summary = {key: report[key] for key in ("cases", "passed", "failed", "pass_rate", "latency_ms",
                                                "unknown_opc_parts_checked", "unknown_opc_parts_damaged",
                                                "agpl_declared_packages")}
        summary["failed_ids"] = [row["id"] for row in report["results"] if not row["passed"]]
        print(json.dumps(summary, ensure_ascii=True))
    else:
        print(json.dumps(report, ensure_ascii=True, indent=2))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
