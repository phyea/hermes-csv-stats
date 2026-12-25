---
name: equipment-excel-to-csv
description: 把 Excel (.xlsx) 转成 CSV：多 Sheet、合并单元格、日期，纯标准库
version: 1.0.0
license: MIT
metadata:
  hermes:
    tags: [Excel, CSV, 转换, 机房设备]
---

# Excel 转 CSV

把 `.xlsx` 里的每个 Sheet 转成一个 CSV。支持多 Sheet、合并单元格、日期；不需要 openpyxl / pandas；不改原文件。

## When to Use

- 用户上传了 `.xlsx`，要转成 CSV；
- 一个工作簿里有多个 Sheet（多个校区 / 教学楼）；
- 表格里有合并单元格（例如「楼栋」纵向合并）；
- 推荐顺序：先转换，再用 `equipment-type-check` 核对型号，人工确认后再用 `equipment-csv-stats` 统计。

## Procedure

1. **确认输入**：拿到 `.xlsx` 的路径（用户上传附件后 Hermes 会给出路径）。
2. **运行**：

```bash
python3 "${HERMES_SKILL_DIR}/scripts/xlsx_to_csv.py" \
  --input "/path/to/设备表.xlsx" \
  --output-dir "./csv"
```

   - 多个 Sheet：每个 Sheet 一个文件，命名为 `原文件名_Sheet名.csv`；
   - 单个 Sheet：命名为 `原文件名.csv`；
   - 只想转某几个 Sheet：加 `--sheet "东校区" --sheet "西校区"`；
   - 默认合并单元格用左上角的值填充；不想填充加 `--no-merge-fill`；
   - 默认覆盖同名 CSV；不想覆盖加 `--no-overwrite`。
3. **汇报**：列出生成的 CSV 路径和行数；如果用户接下来要统计，提示用 `equipment-csv-stats`。
4. **自检**：

```bash
python3 "${HERMES_SKILL_DIR}/scripts/xlsx_to_csv.py" --selftest
```

   预期输出 `SELFTEST PASS`。样例在 `examples/sample.xlsx`（两个 Sheet、含合并单元格和日期）。

## 转换规则

- 只支持 `.xlsx`；`.xls` 需要用户先在 Excel 里另存为 `.xlsx`；
- 公式单元格使用文件里保存的缓存值，不重新计算；
- 日期输出为 `YYYY-MM-DD`，带时间的输出 `YYYY-MM-DD HH:MM:SS`；
- 合并单元格默认填充左上角的值（统计和核对都需要「每一行自带校区/楼栋」）；
- 前 15 行以内有表头即可；标题行（例如合并的「东校区设备表」）会留在 CSV 里，统计技能会自动跳过；
- 隐藏的 Sheet 也会转换；空 Sheet 跳过；
- 输出编码默认 `utf-8-sig`（Excel 直接打开不乱码）。

## Pitfalls

- 多行表头 / 复杂合并表头会原样变成多行，统计前可能需要人工整理；
- 工作表很大时转换会慢一些，等命令跑完；
- 默认会覆盖同名 CSV，原始 Excel 不会被修改；
- 不要把 `.xls` 直接改名成 `.xlsx`，要先另存。

## Verification

- `--selftest` 输出 `SELFTEST PASS`；
- 打开生成的 CSV，确认中文、行数、日期正确，合并单元格对应的列已填满。
