#!/usr/bin/env python3
"""一键自测：不需要 Hermes、不需要联网、不需要安装任何第三方库。

用法：
    python3 quick_test.py

它会依次：
  1. 运行三个技能各自的内置自检（--selftest）
  2. 用示例 Excel 走一遍 转换 -> 统计
  3. 用示例 CSV + 固定检索结果走一遍 型号核对
生成的文件保留在 quick_test_output/，可以直接打开查看。
全部通过后打印 ALL TESTS PASS。
"""

import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
PY = sys.executable
OUT = ROOT / "quick_test_output"


def run(label, *args):
    print(f"\n=== {label} ===")
    proc = subprocess.run(
        [PY, *[str(a) for a in args]],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    if proc.stdout.strip():
        print(proc.stdout.strip())
    if proc.stderr.strip():
        print(proc.stderr.strip(), file=sys.stderr)
    if proc.returncode != 0:
        print(f"FAIL: 退出码 {proc.returncode}")
        sys.exit(1)
    return proc.stdout


def main():
    converter = ROOT / "skills/equipment-excel-to-csv/scripts/xlsx_to_csv.py"
    stats = ROOT / "skills/equipment-csv-stats/scripts/csv_stats.py"
    checker = ROOT / "skills/equipment-type-check/scripts/type_check.py"

    run("Excel 转 CSV 自检", converter, "--selftest")
    run("CSV 统计自检", stats, "--selftest")
    run("型号核对自检", checker, "--selftest")

    shutil.rmtree(OUT, ignore_errors=True)
    OUT.mkdir(parents=True)

    run(
        "示例：Excel -> CSV",
        converter,
        "--input", ROOT / "skills/equipment-excel-to-csv/examples/sample.xlsx",
        "--output-dir", OUT / "csv",
    )
    csvs = sorted((OUT / "csv").glob("*.csv"))
    if len(csvs) != 2:
        print(f"FAIL: 应生成 2 个 CSV，实际 {len(csvs)}")
        return 1

    stats_path = OUT / "统计表.md"
    run("示例：CSV -> 统计表", stats, "--input", *csvs, "--output", stats_path)
    stats_text = stats_path.read_text(encoding="utf-8")
    if "合计：5 台" not in stats_text or "设备数量" not in stats_text:
        print("FAIL: 统计表内容不符合预期")
        return 1

    counts_path = OUT / "最终统计表.md"
    run("示例：CSV -> 最终统计表（仅 7 类）", stats, "--input", *csvs,
        "--counts-only", "--output", counts_path)
    counts_text = counts_path.read_text(encoding="utf-8")
    expected_header = "| 服务器 | 交换机 | 堡垒机 | 防火墙 | 网关 | 数据库 | 其他 | 合计(台) |"
    if expected_header not in counts_text or "设备详情" in counts_text:
        print("FAIL: 最终统计表不是 7 类数量表")
        return 1

    report_path = OUT / "核对报告.md"
    run(
        "示例：CSV -> 类型核对报告",
        checker,
        "--input", ROOT / "skills/equipment-type-check/examples/sample.csv",
        "--engine", "fixture",
        "--fixture", ROOT / "skills/equipment-type-check/examples/sample_fixture.json",
        "--no-verify",
        "--cache", "",
        "--output", report_path,
    )
    report_text = report_path.read_text(encoding="utf-8")
    for marker in ("疑似不一致", "表内矛盾", "无法核对", "一致"):
        if marker not in report_text:
            print(f"FAIL: 报告缺少「{marker}」")
            return 1

    run(
        "示例：完整流程（转换 -> 核对 -> 人工确认 -> 统计，离线）",
        ROOT / "run_workflow.py",
        "--input", ROOT / "skills/equipment-excel-to-csv/examples/sample.xlsx",
        "--output-dir", OUT / "workflow",
        "--offline",
        "--yes",
    )
    if not list((OUT / "workflow").glob("workflow_*/统计表.md")):
        print("FAIL: 完整流程没有生成统计表")
        return 1

    print("\n生成的文件（可以打开查看）：")
    for path in sorted(p for p in OUT.rglob("*") if p.is_file()):
        print(f"  {path}")

    print("\nALL TESTS PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
