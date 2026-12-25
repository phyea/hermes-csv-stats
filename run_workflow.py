#!/usr/bin/env python3
"""按你的真实流程串联三个技能：

    Excel -> CSV -> 型号核对（人工确认/修正）-> 统计表

用法：
    python3 run_workflow.py --input 设备表.xlsx
    python3 run_workflow.py --input 设备表.xlsx --offline --yes   # 不联网快速演练
    python3 run_workflow.py --input 已转换的.csv                  # 跳过转换

核对完成后会停下来，等你查看报告、修改 CSV 里的「设备类型」列，再按 y 继续统计。
每次运行会新建 workflow_output/workflow_YYYYMMDD_HHMMSS/，不会覆盖上一次的结果。
"""

import argparse
import shlex
import subprocess
import sys
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent
PY = sys.executable
CONVERTER = ROOT / "skills/equipment-excel-to-csv/scripts/xlsx_to_csv.py"
STATS = ROOT / "skills/equipment-csv-stats/scripts/csv_stats.py"
CHECKER = ROOT / "skills/equipment-type-check/scripts/type_check.py"


def run(label, *args):
    print(f"\n=== {label} ===", flush=True)
    proc = subprocess.run([PY, *[str(a) for a in args]])
    if proc.returncode != 0:
        print(f"FAIL: {label} 退出码 {proc.returncode}")
        raise SystemExit(proc.returncode)
    return proc


def stats_command(csvs, output, counts_only=False):
    return (
        f"python3 {shlex.quote(str(STATS))} "
        + " ".join(f"--input {shlex.quote(str(p))}" for p in csvs)
        + f" --output {shlex.quote(str(output))}"
        + (" --counts-only" if counts_only else "")
    )


def main(argv=None):
    parser = argparse.ArgumentParser(description="Excel -> CSV -> 型号核对 -> 人工确认 -> 统计表")
    parser.add_argument("--input", required=True, help=".xlsx 或 .csv；xlsx 会先转成 CSV")
    parser.add_argument("--output-dir", default="./workflow_output", help="输出根目录，默认 ./workflow_output")
    parser.add_argument("--engine", default="so,som,bing", help="型号核对使用的搜索引擎链")
    parser.add_argument("--limit", type=int, default=0, help="型号核对最多查多少个型号，0=全部")
    parser.add_argument("--offline", action="store_true", help="型号核对不联网，只查表内矛盾")
    parser.add_argument("--skip-check", action="store_true", help="跳过型号核对，直接统计")
    parser.add_argument("--yes", action="store_true", help="无人值守：核对完直接统计，不等人工确认")
    parser.add_argument("--counts-only", action="store_true", help="最终统计只输出 7 类数量表（服务器/交换机/.../合计）")
    args = parser.parse_args(argv)

    source = Path(args.input).expanduser().resolve()
    if not source.exists():
        print(f"[错误] 文件不存在：{source}", file=sys.stderr)
        return 3
    if source.suffix.lower() not in (".xlsx", ".csv"):
        print("[错误] 只支持 .xlsx 或 .csv", file=sys.stderr)
        return 3

    run_dir = Path(args.output_dir).expanduser().resolve() / f"workflow_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
    run_dir.mkdir(parents=True, exist_ok=True)

    if source.suffix.lower() == ".xlsx":
        csv_dir = run_dir / "csv"
        run("1/3 Excel -> CSV", CONVERTER, "--input", source, "--output-dir", csv_dir)
        csvs = sorted(csv_dir.glob("*.csv"))
    else:
        csvs = [source]
    if not csvs:
        print("[错误] 没有生成任何 CSV", file=sys.stderr)
        return 3

    report_path = run_dir / "型号核对报告.md"
    if args.skip_check:
        print("\n=== 2/3 型号核对（已跳过）===")
    else:
        check_args = [
            CHECKER,
            "--input", *csvs,
            "--output", report_path,
            "--cache", run_dir / "type_check_cache.json",
            "--engine", args.engine,
        ]
        if args.limit:
            check_args += ["--limit", str(args.limit)]
        if args.offline:
            check_args += ["--offline"]
        run("2/3 型号核对", *check_args)
        print(f"\n核对报告：{report_path}")
        print(f"CSV 目录：{csv_dir if source.suffix.lower() == '.xlsx' else source.parent}")
        print("请人工核对报告；如需修正类型，直接编辑上面对应 CSV 的「设备类型」列并保存。")
        if not args.yes:
            try:
                answer = input("人工核对完成后，是否继续统计？[y/N]: ").strip().lower()
            except EOFError:
                answer = ""
            if answer not in ("y", "yes"):
                print("\n已停止在核对阶段，尚未统计。CSV 和报告都保留在上面。")
                print("稍后修改完 CSV，可直接运行：")
                print(stats_command(csvs, run_dir / ("最终统计表.md" if args.counts_only else "统计表.md"), args.counts_only))
                return 0

    stats_path = run_dir / ("最终统计表.md" if args.counts_only else "统计表.md")
    stats_args = [STATS, "--input", *csvs, "--output", stats_path]
    if args.counts_only:
        stats_args.append("--counts-only")
    run("3/3 CSV -> 统计表", *stats_args)

    print("\n完成。产物：")
    if not args.skip_check:
        print(f"  核对报告：{report_path}")
    print(f"  CSV 目录：{csv_dir if source.suffix.lower() == '.xlsx' else source.parent}")
    print(f"  统计表：{stats_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
