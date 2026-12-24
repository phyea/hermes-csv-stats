#!/usr/bin/env python3
"""Excel (.xlsx) -> CSV，只用 Python 标准库。

特性：
  - 默认转换工作簿里的全部 Sheet；每个 Sheet 一个 CSV
  - 合并单元格默认用左上角的值填充（可用 --no-merge-fill 关闭）
  - 日期单元格输出 YYYY-MM-DD / YYYY-MM-DD HH:MM:SS
  - 公式单元格使用文件里的缓存值（不重新计算）
  - 不依赖 openpyxl / pandas，不修改原始 xlsx

用法：
  python3 xlsx_to_csv.py --input 设备表.xlsx
  python3 xlsx_to_csv.py --input 设备表.xlsx --output-dir ./csv
  python3 xlsx_to_csv.py --input 设备表.xlsx --sheet 东校区 --sheet 西校区
  python3 xlsx_to_csv.py --selftest
"""

import argparse
import csv
import re
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from pathlib import Path

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PKG_REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"

CELL_RE = re.compile(r"([A-Z]+)(\d+)")

# Excel 内置日期/时间格式编号
DATE_FORMAT_IDS = set(range(14, 23)) | set(range(27, 37)) | {45, 46, 47} | set(range(50, 59))


class ConvertError(Exception):
    pass


def _normalize_target(target):
    target = (target or "").replace("\\", "/").lstrip("/")
    if not target.startswith("xl/"):
        target = "xl/" + target
    parts = []
    for piece in target.split("/"):
        if piece == "..":
            if parts:
                parts.pop()
        elif piece and piece != ".":
            parts.append(piece)
    return "/".join(parts)


def _col_row(ref):
    match = CELL_RE.fullmatch((ref or "").upper())
    if not match:
        return None
    letters, row = match.groups()
    col = 0
    for char in letters:
        col = col * 26 + (ord(char) - 64)
    return col, int(row)


def _si_text(node):
    if node is None:
        return ""
    parts = []
    for child in node:
        if child.tag == f"{NS}t":
            parts.append(child.text or "")
        elif child.tag == f"{NS}r":
            text = child.find(f"{NS}t")
            if text is not None:
                parts.append(text.text or "")
    return "".join(parts)


def _is_date_format(code):
    if not code:
        return False
    text = re.sub(r'"[^"]*"', "", code)
    text = re.sub(r"\\.", "", text)
    text = re.sub(r"\[[^\]]*\]", "", text)
    text = text.split(";")[0]
    return bool(re.search(r"[ymdhs]", text, re.I))


class WorkbookReader:
    def __init__(self, zf):
        self.zf = zf
        self.names = set(zf.namelist())
        self.shared, self.date_flags, self.sheets, self.date1904 = self._load_meta()

    def _parse(self, name):
        try:
            return ET.fromstring(self.zf.read(name))
        except KeyError as exc:
            raise ConvertError(f"xlsx 缺少必要文件：{name}") from exc
        except ET.ParseError as exc:
            raise ConvertError(f"xlsx 内部 XML 解析失败：{name}（{exc}）") from exc

    def _load_meta(self):
        if "xl/workbook.xml" not in self.names:
            raise ConvertError("不是有效的 .xlsx（缺少 xl/workbook.xml）")
        workbook = self._parse("xl/workbook.xml")
        date1904 = False
        props = workbook.find(f"{NS}workbookPr")
        if props is not None and str(props.get("date1904", "")).lower() in ("1", "true"):
            date1904 = True

        rels = {}
        if "xl/_rels/workbook.xml.rels" in self.names:
            for rel in self._parse("xl/_rels/workbook.xml.rels"):
                if rel.get("Id"):
                    rels[rel.get("Id")] = rel.get("Target")
        sheets = []
        container = workbook.find(f"{NS}sheets")
        if container is not None:
            for sheet in container:
                rid = sheet.get(f"{REL_NS}id")
                target = rels.get(rid)
                if not target:
                    continue
                sheets.append(
                    {"name": sheet.get("name") or "Sheet", "state": sheet.get("state") or "visible",
                     "target": _normalize_target(target)}
                )

        shared = []
        if "xl/sharedStrings.xml" in self.names:
            root = self._parse("xl/sharedStrings.xml")
            for si in root.findall(f"{NS}si"):
                shared.append(_si_text(si))

        date_flags = []
        if "xl/styles.xml" in self.names:
            root = self._parse("xl/styles.xml")
            custom = {}
            num_fmts = root.find(f"{NS}numFmts")
            if num_fmts is not None:
                for fmt in num_fmts.findall(f"{NS}numFmt"):
                    try:
                        custom[int(fmt.get("numFmtId"))] = fmt.get("formatCode") or ""
                    except (TypeError, ValueError):
                        continue
            cell_xfs = root.find(f"{NS}cellXfs")
            if cell_xfs is not None:
                for xf in cell_xfs.findall(f"{NS}xf"):
                    try:
                        fmt_id = int(xf.get("numFmtId") or 0)
                    except ValueError:
                        fmt_id = 0
                    is_date = fmt_id in DATE_FORMAT_IDS or (
                        fmt_id in custom and _is_date_format(custom[fmt_id])
                    )
                    date_flags.append(is_date)
        return shared, date_flags, sheets, date1904

    @staticmethod
    def _date_text(raw, date1904):
        try:
            serial = float(raw)
        except (TypeError, ValueError):
            return raw
        if date1904:
            base = datetime(1904, 1, 1)
        else:
            base = datetime(1899, 12, 30)
            if serial < 60:
                base = datetime(1899, 12, 31)
        try:
            value = base + timedelta(days=serial)
        except (OverflowError, ValueError):
            return raw
        if serial < 1:
            return value.strftime("%H:%M:%S")
        if abs(serial - int(serial)) < 1e-9:
            return value.strftime("%Y-%m-%d")
        return value.strftime("%Y-%m-%d %H:%M:%S")

    def _cell_value(self, cell):
        cell_type = cell.get("t")
        if cell_type == "inlineStr":
            return _si_text(cell.find(f"{NS}is"))
        value_node = cell.find(f"{NS}v")
        if value_node is None or value_node.text is None:
            return ""
        raw = value_node.text
        if cell_type == "s":
            try:
                return self.shared[int(raw)]
            except (ValueError, IndexError):
                return ""
        if cell_type == "b":
            return "TRUE" if raw in ("1", "true", "TRUE") else "FALSE"
        if cell_type in ("str", "e"):
            return raw
        style_index = cell.get("s")
        try:
            style_index = int(style_index) if style_index else 0
        except ValueError:
            style_index = 0
        if 0 <= style_index < len(self.date_flags) and self.date_flags[style_index]:
            return self._date_text(raw, self.date1904)
        return raw

    def read_sheet(self, sheet, merge_fill=True):
        root = self._parse(sheet["target"])
        cells = {}
        max_row = max_col = 0

        def remember(row, col):
            nonlocal max_row, max_col
            if row > max_row:
                max_row = row
            if col > max_col:
                max_col = col

        for cell in root.iter(f"{NS}c"):
            coord = _col_row(cell.get("r"))
            if not coord:
                continue
            col, row = coord
            remember(row, col)
            value = self._cell_value(cell)
            if value != "":
                cells[(row, col)] = value

        merged = []
        merge_cells = root.find(f"{NS}mergeCells")
        if merge_cells is not None:
            for merge in merge_cells.findall(f"{NS}mergeCell"):
                ref = merge.get("ref") or ""
                if ":" not in ref:
                    continue
                start, end = ref.split(":", 1)
                first = _col_row(start)
                last = _col_row(end)
                if not first or not last:
                    continue
                (c1, r1), (c2, r2) = first, last
                merged.append((c1, r1, c2, r2))
                remember(r2, c2)
                if merge_fill:
                    top_left = cells.get((r1, c1), "")
                    for row in range(r1, r2 + 1):
                        for col in range(c1, c2 + 1):
                            if (row, col) not in cells and top_left != "":
                                cells[(row, col)] = top_left
        if max_row == 0 or max_col == 0:
            return []
        rows = [[cells.get((row, col), "") for col in range(1, max_col + 1)]
                for row in range(1, max_row + 1)]
        while rows and not any(cell.strip() for cell in rows[-1]):
            rows.pop()
        while rows and all(not row or not row[-1].strip() for row in rows):
            for row in rows:
                if row:
                    row.pop()
        while rows and not any(cell.strip() for cell in rows[0]):
            rows.pop(0)
        while rows and all(not row or not row[0].strip() for row in rows):
            for row in rows:
                if row:
                    row.pop(0)
        return rows


def safe_sheet_name(name):
    cleaned = re.sub(r'[\\/:*?"<>|]', "_", str(name)).strip()
    cleaned = re.sub(r"\s+", "_", cleaned)
    return (cleaned or "sheet")[:80]


def unique_path(path):
    path = Path(path)
    if not path.exists():
        return path
    for index in range(2, 1000):
        candidate = path.with_name(f"{path.stem}_r{index}{path.suffix}")
        if not candidate.exists():
            return candidate
    return path


def convert(input_path, output_dir=None, sheets=None, encoding="utf-8-sig", delimiter=",",
            merge_fill=True, overwrite=True):
    path = Path(input_path)
    if not path.exists():
        raise ConvertError(f"文件不存在：{path}")
    if path.suffix.lower() != ".xlsx":
        raise ConvertError("只支持 .xlsx 文件；.xls 请先在 Excel 里另存为 .xlsx")
    try:
        zf = zipfile.ZipFile(path)
    except zipfile.BadZipFile as exc:
        raise ConvertError(f"不是有效的 .xlsx 文件：{path}") from exc

    with zf:
        reader = WorkbookReader(zf)
        all_sheets = reader.sheets
        if not all_sheets:
            raise ConvertError("工作簿里没有任何 Sheet")
        if sheets:
            wanted = list(sheets)
            unknown = [name for name in wanted if name not in {item["name"] for item in all_sheets}]
            if unknown:
                raise ConvertError(
                    f"找不到 Sheet：{'、'.join(unknown)}；可用：{'、'.join(item['name'] for item in all_sheets)}"
                )
            selected = [item for item in all_sheets if item["name"] in wanted]
        else:
            selected = all_sheets

        out_dir = Path(output_dir) if output_dir else path.parent
        out_dir.mkdir(parents=True, exist_ok=True)
        multi = len(all_sheets) > 1
        used_names = set()
        results = []
        for sheet in selected:
            rows = reader.read_sheet(sheet, merge_fill=merge_fill)
            if not rows:
                results.append({"sheet": sheet["name"], "file": None, "rows": 0, "skipped": "空表"})
                continue
            filename = f"{path.stem}_{safe_sheet_name(sheet['name'])}.csv" if multi else f"{path.stem}.csv"
            target = out_dir / filename
            if target.name in used_names:
                target = target.with_name(f"{target.stem}_{len(used_names)}.csv")
            used_names.add(target.name)
            if not overwrite:
                target = unique_path(target)
            with target.open("w", encoding=encoding, newline="") as handle:
                writer = csv.writer(handle, delimiter=delimiter)
                writer.writerows(rows)
            results.append({"sheet": sheet["name"], "file": str(target.resolve()),
                            "rows": len(rows), "hidden": sheet["state"] == "hidden"})
    return results


def selftest():
    example = Path(__file__).resolve().parent.parent / "examples" / "sample.xlsx"
    if not example.exists():
        print(f"SELFTEST FAIL: 缺少示例文件 {example}")
        return 1
    try:
        with tempfile.TemporaryDirectory() as tmp:
            results = convert(example, tmp, merge_fill=True)
            files = {Path(item["file"]).name: item for item in results}
            if len(files) != 2 or "sample_东校区.csv" not in files or "sample_西校区.csv" not in files:
                raise AssertionError(f"应生成 2 个 CSV，实际：{list(files)}")
            with open(files["sample_东校区.csv"]["file"], encoding="utf-8-sig", newline="") as handle:
                rows = list(csv.reader(handle))
            if rows[0][0] != "东校区设备表" or rows[0][1] != "东校区设备表":
                raise AssertionError("合并单元格标题未按预期填充")
            if rows[2][1] != "教学楼A" or rows[3][1] != "教学楼A":
                raise AssertionError("纵向合并单元格未填充")
            if rows[2][5] != "2024-01-15":
                raise AssertionError(f"日期转换不正确：{rows[2][5]}")
            if rows[2][0] != "1":
                raise AssertionError(f"数字转换不正确：{rows[2][0]}")
            with open(files["sample_西校区.csv"]["file"], encoding="utf-8-sig", newline="") as handle:
                west = list(csv.reader(handle))
            if len(west) != 3:
                raise AssertionError(f"西校区应有 3 行，实际 {len(west)}")
        print("SELFTEST PASS")
        return 0
    except Exception as exc:  # noqa: BLE001
        print(f"SELFTEST FAIL: {exc}")
        return 1


def main(argv=None):
    parser = argparse.ArgumentParser(description="把 Excel (.xlsx) 转成 CSV（支持多 Sheet、合并单元格）")
    parser.add_argument("--input", help="输入的 .xlsx 文件")
    parser.add_argument("--output-dir", help="CSV 输出目录，默认与输入文件同目录")
    parser.add_argument("--sheet", action="append", help="只转换指定 Sheet，可重复指定")
    parser.add_argument("--encoding", default="utf-8-sig", help="CSV 编码，默认 utf-8-sig")
    parser.add_argument("--delimiter", default=",", help="CSV 分隔符，默认逗号")
    parser.add_argument("--no-merge-fill", action="store_true", help="合并单元格只保留左上角值，不填充其余格子")
    parser.add_argument("--no-overwrite", action="store_true", help="目标文件存在时追加 _r2，不覆盖")
    parser.add_argument("--selftest", action="store_true", help="用内置样例自检")
    args = parser.parse_args(argv)

    if args.selftest:
        return selftest()
    if not args.input:
        parser.error("需要 --input，或使用 --selftest")
    try:
        results = convert(
            args.input, args.output_dir, args.sheet, args.encoding, args.delimiter,
            merge_fill=not args.no_merge_fill, overwrite=not args.no_overwrite,
        )
        converted = [item for item in results if item["file"]]
        print(f"共处理 {len(results)} 个 Sheet，生成 {len(converted)} 个 CSV：")
        for item in results:
            if item["file"]:
                print(f"  [{item['sheet']}] {item['file']}（{item['rows']} 行）")
            else:
                print(f"  [{item['sheet']}] 跳过（{item.get('skipped', '空表')}）")
        return 0
    except ConvertError as exc:
        print(f"[错误] {exc}", file=sys.stderr)
        return 3


if __name__ == "__main__":
    sys.exit(main())
