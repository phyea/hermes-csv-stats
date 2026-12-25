#!/usr/bin/env python3
"""CSV 设备表 -> Markdown 统计文件。

只依赖 Python 标准库：
  - 读取 CSV（自动识别 UTF-8 / GB18030、逗号 / 分号 / Tab）
  - 把设备类型归并到 7 个标准类别
  - 按「数量区 + 设备详情」生成 Markdown
  - 不联网、不生成 Excel、不修改原始 CSV

用法：
  python3 csv_stats.py --input devices.csv
  python3 csv_stats.py --input devices.csv --output 统计表_20261217.md
  python3 csv_stats.py --input a.csv b.csv --no-detail
  python3 csv_stats.py --input a.csv --counts-only
"""

import argparse
import csv
import io
import re
import sys
import unicodedata
from collections import Counter, OrderedDict
from datetime import datetime
from pathlib import Path

# 7 个标准类别：与统计模板一致；aliases 用于类型归并（精确别名优先，其次关键词）
CATEGORIES = [
    ("server", "服务器", ["服务器", "应用服务器", "计算服务器", "存储服务器", "网数服务器",
                          "机架服务器", "刀片服务器", "x86服务器", "server"]),
    ("switch", "交换机", ["交换机", "接入交换机", "核心交换机", "汇聚交换机", "光纤交换机",
                          "数据中心交换机", "switch"]),
    ("bastion", "堡垒机", ["堡垒机", "运维审计", "运维审计系统", "bastion"]),
    ("firewall", "防火墙", ["防火墙", "下一代防火墙", "安全网关", "waf", "ips", "utm", "firewall"]),
    ("gateway", "网关", ["网关", "无线网关", "vpn网关", "负载均衡", "路由器", "gateway", "router"]),
    ("database", "数据库", ["数据库", "数据库服务器", "db", "database"]),
    ("other", "其他", []),
]
LABEL_BY_ID = {cid: label for cid, label, _ in CATEGORIES}
# 关键词命中多个类别时，按这个顺序给建议
KEYWORD_ORDER = ["bastion", "firewall", "database", "gateway", "switch", "server"]

# CSV 表头 -> 逻辑字段（按顺序尝试别名，找不到就留空）
SOURCE_ALIASES = OrderedDict([
    ("tag_id", ["标签ID", "标签id", "标签 ID", "标签编号", "tagid"]),
    ("cabinet_id", ["机柜编号", "机柜号", "机柜"]),
    ("run_center_id", ["运行中心编号", "运行中心", "中心编号"]),
    ("model", ["设备型号", "型号"]),
    ("type", ["设备类型", "类型", "设备类别"]),
    ("org", ["设备所属单位", "所属单位", "使用单位", "所属部门"]),
    ("ip", ["设备IP", "设备ip", "IP地址", "IP"]),
    ("admin", ["管理员", "负责人"]),
])

# 模板的详情区列顺序：模板表头 -> 逻辑字段
DETAIL_HEADERS = [
    ("标签ID", "tag_id"),
    ("机柜编号", "cabinet_id"),
    ("运行中心编号", "run_center_id"),
    ("设备型号", "model"),
    ("设备类型", "__category__"),
    ("所属单位", "org"),
    ("设备IP", "ip"),
    ("管理员", "admin"),
]


class InputError(Exception):
    pass


def norm_text(value):
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    text = text.replace("\u200b", "").replace("\ufeff", "")
    return re.sub(r"\s+", " ", text).strip()


def strip_parens(text):
    for pattern in (r"（[^（）]*）", r"\([^()]*\)", r"【[^【】]*】", r"\[[^\[\]]*\]"):
        text = re.sub(pattern, "", text)
    return re.sub(r"\s+", " ", text).strip()


def type_key(value):
    return strip_parens(norm_text(value)).upper()


def alias_key(value):
    return type_key(value)


def match_type(raw):
    """返回 (类别id, 依据, 是否需复核, 候选类别)。"""
    key = type_key(raw)
    if not key:
        return "other", "空类型", True, []
    for cid, _label, aliases in CATEGORIES:
        if key in {alias_key(item) for item in [cid, _label] + aliases}:
            return cid, "精确匹配", False, [cid]
    hits = []
    for cid, _label, aliases in CATEGORIES:
        if cid == "other":
            continue
        for alias in [cid, _label] + aliases:
            token = alias_key(alias)
            if len(token) >= 2 and token in key:
                hits.append(cid)
                break
    ordered = [cid for cid in KEYWORD_ORDER if cid in hits]
    ordered += [cid for cid in hits if cid not in ordered]
    if not ordered:
        return "other", "未识别", True, []
    return ordered[0], "关键词" + ("（多义）" if len(ordered) > 1 else ""), len(ordered) > 1, ordered


def decode_bytes(data, encoding=None):
    candidates = [encoding] if encoding else ["utf-8-sig", "utf-8", "gb18030", "big5"]
    for item in candidates:
        try:
            return data.decode(item)
        except (UnicodeDecodeError, LookupError):
            continue
    raise InputError("无法识别文件编码，请用 --encoding 指定（如 utf-8 / gb18030）")


def detect_delimiter(text):
    sample = "\n".join(text.splitlines()[:20])
    try:
        return csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        return ","


def read_raw_rows(path, encoding=None, delimiter=None):
    if path == "-":
        text = sys.stdin.read()
        name = "标准输入"
    else:
        file_path = Path(path)
        if not file_path.exists():
            raise InputError(f"文件不存在：{path}")
        data = file_path.read_bytes()
        if not data.strip():
            raise InputError(f"文件为空：{path}")
        text = decode_bytes(data, encoding)
        name = file_path.name
    sep = delimiter or detect_delimiter(text)
    rows = list(csv.reader(io.StringIO(text), delimiter=sep))
    rows = [[cell.strip() for cell in row] for row in rows]
    return name, rows


def find_header(rows):
    """在前 15 行里找包含「设备类型 / 设备型号 / 标签ID」的表头行。"""
    wanted = {alias_key(item) for key in ("type", "model", "tag_id") for item in SOURCE_ALIASES[key]}
    for index, row in enumerate(rows[:15]):
        keys = {alias_key(cell) for cell in row if cell}
        if keys & wanted:
            return index
    raise InputError(
        "找不到表头：前 15 行里没有「设备类型」「设备型号」或「标签ID」。"
        "请检查分隔符（--delimiter）或提供样例行。"
    )


def resolve_columns(header):
    lookup = {alias_key(cell): index for index, cell in enumerate(header) if cell}
    mapping = {}
    for field, aliases in SOURCE_ALIASES.items():
        for alias in [field] + aliases:
            key = alias_key(alias)
            if key in lookup:
                mapping[field] = lookup[key]
                break
    return mapping


def clean_cell(value):
    """保留原值；把 Excel 导出的 4096.0 这类数字还原成 4096。"""
    text = (value or "").strip()
    if re.fullmatch(r"\d+\.0+", text):
        return text.split(".")[0]
    return text


def md_cell(value):
    text = clean_cell(value).replace("|", "\\|")
    return re.sub(r"\r?\n", " ", text)


def load_tables(paths, encoding=None, delimiter=None):
    """读取并合并多个 CSV，返回 (来源名, 表头, 逻辑字段行列表)。"""
    sources, tables = [], []
    for path in paths:
        name, rows = read_raw_rows(path, encoding, delimiter)
        if not rows:
            continue
        header_index = find_header(rows)
        header = rows[header_index]
        columns = resolve_columns(header)
        if "type" not in columns:
            raise InputError(f"{name} 缺少「设备类型」列；识别到的表头：{header}")
        data_rows = []
        for row in rows[header_index + 1:]:
            if not any(cell.strip() for cell in row):
                continue
            record = {}
            for field, index in columns.items():
                record[field] = row[index] if index < len(row) else ""
            if any(record.values()):
                data_rows.append(record)
        sources.append(name)
        tables.append({"header": header, "columns": columns, "rows": data_rows})
    if not tables:
        raise InputError("没有可处理的数据")
    return sources, tables


def build_markdown(sources, tables, title, generated_at, date_tag, detail=True, appendices=True):
    rows = []
    raw_types = OrderedDict()
    counts = Counter()
    tag_non_empty = 0
    invalid_tag = 0
    has_tag = any("tag_id" in table["columns"] for table in tables)

    for table in tables:
        for record in table["rows"]:
            rows.append(record)
            raw = clean_cell(record.get("type", ""))
            cid, basis, review, candidates = match_type(raw)
            entry = raw_types.setdefault(
                raw if raw else "（空）", {"cid": cid, "basis": basis, "review": review, "count": 0}
            )
            entry["count"] += 1
            tag = clean_cell(record.get("tag_id", ""))
            if has_tag:
                if tag:
                    counts[cid] += 1
                    tag_non_empty += 1
                else:
                    invalid_tag += 1
            else:
                counts[cid] += 1

    total = sum(counts.values())
    if not rows:
        raise InputError("没有数据行（表头下方为空）")

    lines = [f"# {title}", ""]
    lines.append(f"- 数据来源：{'、'.join(f'`{name}`' for name in sources)}")
    lines.append(f"- 生成时间：{generated_at}")
    lines.append(f"- 数据行：{len(rows)} 行；标签ID非空：{tag_non_empty} 行" if has_tag
                 else f"- 数据行：{len(rows)} 行（未找到标签ID列，按全部行计数）")
    if has_tag and invalid_tag:
        lines.append(f"- 标签ID为空：{invalid_tag} 行（保留在详情区，不计入数量）")
    lines.append(f"- 合计：{total} 台")
    lines.append("")

    lines.append("## 设备数量")
    lines.append("")
    lines.append("| " + " | ".join(LABEL_BY_ID[cid] for cid, _, _ in CATEGORIES) + " | 合计(台) |")
    lines.append("| " + " | ".join(["---:"] * (len(CATEGORIES) + 1)) + " |")
    lines.append("| " + " | ".join([str(counts[cid]) for cid, _, _ in CATEGORIES] + [str(total)]) + " |")
    lines.append("")

    if detail:
        lines.append("## 设备详情")
        lines.append("")
        lines.append("| " + " | ".join(header for header, _ in DETAIL_HEADERS) + " |")
        lines.append("| " + " | ".join(["---"] * len(DETAIL_HEADERS)) + " |")
        for record in rows:
            cid, _basis, _review, _candidates = match_type(clean_cell(record.get("type", "")))
            cells = []
            for header, field in DETAIL_HEADERS:
                if field == "__category__":
                    cells.append(LABEL_BY_ID[cid])
                else:
                    cells.append(md_cell(record.get(field, "")))
            lines.append("| " + " | ".join(cells) + " |")
        lines.append("")

    review_items = [(raw, entry) for raw, entry in raw_types.items() if entry["review"]]
    if appendices:
        lines.append("## 类型归并说明")
        lines.append("")
        lines.append("| 原始类型 | 归入类别 | 行数 | 依据 |")
        lines.append("| --- | --- | ---: | --- |")
        for raw, entry in sorted(raw_types.items(), key=lambda item: (-item[1]["count"], item[0])):
            lines.append(f"| {md_cell(raw)} | {LABEL_BY_ID[entry['cid']]} | {entry['count']} | {entry['basis']} |")
        lines.append("")

        if review_items:
            lines.append("## 待复核类型")
            lines.append("")
            lines.append("以下类型来自未识别名称或多个类别同时命中，已按规则归并，建议人工确认：")
            lines.append("")
            lines.append("| 原始类型 | 当前归入 | 行数 | 说明 |")
            lines.append("| --- | --- | ---: | --- |")
            for raw, entry in sorted(review_items, key=lambda item: -item[1]["count"]):
                lines.append(f"| {md_cell(raw)} | {LABEL_BY_ID[entry['cid']]} | {entry['count']} | {entry['basis']} |")
            lines.append("")

    return "\n".join(lines) + "\n", {"total": total, "counts": dict(counts), "rows": len(rows),
                                       "tag_non_empty": tag_non_empty, "invalid_tag": invalid_tag,
                                       "review": len(review_items)}


def unique_path(path):
    path = Path(path)
    if not path.exists():
        return path
    for index in range(2, 1000):
        candidate = path.with_name(f"{path.stem}_r{index}{path.suffix}")
        if not candidate.exists():
            return candidate
    return path


def selftest():
    example = Path(__file__).resolve().parent.parent / "examples" / "sample.csv"
    if not example.exists():
        print(f"SELFTEST FAIL: 缺少示例文件 {example}")
        return 1
    try:
        sources, tables = load_tables([str(example)])
        text, summary = build_markdown(sources, tables, "核心机房设备统计", "selftest", "20260101", detail=True)
        expected = {"server": 1, "switch": 1, "firewall": 1, "gateway": 1}
        nonzero = {key: value for key, value in summary["counts"].items() if value}
        if summary["total"] != 4 or nonzero != expected or summary["review"] != 1:
            raise AssertionError(f"统计结果不符合预期：{summary}")
        counts_text, _ = build_markdown(sources, tables, "核心机房设备统计", "selftest", "20260101",
                                        detail=False, appendices=False)
        if "| 服务器 | 交换机 | 堡垒机 | 防火墙 | 网关 | 数据库 | 其他 | 合计(台) |" not in counts_text:
            raise AssertionError("最终统计表缺少 7 类表头")
        if "设备详情" in counts_text or "类型归并说明" in counts_text:
            raise AssertionError("--counts-only 不应包含明细或归并说明")
        print("SELFTEST PASS")
        return 0
    except Exception as exc:  # noqa: BLE001
        print(f"SELFTEST FAIL: {exc}")
        return 1


def main(argv=None):
    parser = argparse.ArgumentParser(description="CSV 设备表 -> Markdown 统计文件（7 类数量 + 设备详情）")
    parser.add_argument("--input", nargs="+", help="CSV 文件路径；可多个；用 - 表示从标准输入读取")
    parser.add_argument("--selftest", action="store_true", help="用内置样例自检")
    parser.add_argument("--output", help="输出的 Markdown 路径；默认 ./统计表_YYYYMMDD.md")
    parser.add_argument("--title", default="核心机房设备统计")
    parser.add_argument("--date", help="文件名日期 YYYYMMDD，默认取今天")
    parser.add_argument("--no-detail", action="store_true", help="只输出数量区，不输出设备详情")
    parser.add_argument("--counts-only", action="store_true", help="只输出 7 类数量表（最终统计），不要详情与归并说明")
    parser.add_argument("--encoding", help="强制指定编码：utf-8 / gb18030 ...")
    parser.add_argument("--delimiter", help="强制指定分隔符：',' ';' '\\t'")
    args = parser.parse_args(argv)
    if args.selftest:
        return selftest()
    if not args.input:
        parser.error("需要 --input，或使用 --selftest")

    try:
        sources, tables = load_tables(args.input, args.encoding, args.delimiter)
        now = datetime.now()
        date_tag = args.date or now.strftime("%Y%m%d")
        markdown, summary = build_markdown(
            sources, tables, args.title, now.strftime("%Y-%m-%d %H:%M:%S"), date_tag,
            detail=not args.no_detail and not args.counts_only, appendices=not args.counts_only,
        )
        default_name = f"最终统计表_{date_tag}.md" if args.counts_only else f"统计表_{date_tag}.md"
        output = Path(args.output) if args.output else Path(default_name)
        output = unique_path(output)
        output.parent.mkdir(parents=True, exist_ok=True)
        output.write_text(markdown, encoding="utf-8")
        parts = "、".join(f"{LABEL_BY_ID[cid]} {summary['counts'].get(cid, 0)}" for cid, _, _ in CATEGORIES)
        print(f"已生成：{output.resolve()}")
        print(f"数据行 {summary['rows']}，标签ID非空 {summary['tag_non_empty']}，合计 {summary['total']}（{parts}）")
        if summary["review"]:
            if args.counts_only:
                print(f"提示：有 {summary['review']} 种类型需要复核；最终统计表已按规则归并。")
            else:
                print(f"提示：有 {summary['review']} 种类型需要复核，详见文末「待复核类型」。")
        return 0
    except InputError as exc:
        print(f"[错误] {exc}", file=sys.stderr)
        return 3


if __name__ == "__main__":
    sys.exit(main())
