---
name: equipment-csv-stats
description: 把机房设备 CSV 统计成 Markdown：7 类数量 + 明细 + 类型归并
version: 1.0.0
license: MIT
metadata:
  hermes:
    tags: [CSV, Markdown, 统计, 机房设备]
---

# 机房设备 CSV 统计（Markdown）

把 CSV 设备表按统计模板生成 Markdown 文件：设备数量（7 类 + 合计）、设备详情（8 列明细）、类型归并说明、待复核清单。

只用 Python 标准库：不上网、不需要 openpyxl、不生成 Excel、不修改原始 CSV。

## When to Use

- 用户给了机房设备 CSV（或粘贴了一段表格文本），要「统计一下」「出统计表」；
- 如果输入是 Excel（.xlsx）：先用 `equipment-excel-to-csv` 转成 CSV，再用本技能；
- 如果还没核对过设备类型：建议先用 `equipment-type-check` 核对并人工确认，再统计；
- 需要把杂乱的设备类型（如「无线网关服务器」「数据中心接入交换机（到宝山大数据）」）归到 7 个类别；
- 想要 Markdown 结果，而不是 Excel。

## Procedure

1. **确定输入**
   - 文件：直接用 `--input` 传路径（可多个）；
   - 用户直接粘贴了表格文本：先保存成 `/tmp/devices.csv`，再按文件处理；
   - 需要临时自检：用 `examples/sample.csv`。

2. **运行**（`${HERMES_SKILL_DIR}` 会被替换成技能目录的绝对路径）：

```bash
python3 "${HERMES_SKILL_DIR}/scripts/csv_stats.py" \
  --input "/path/to/devices.csv" \
  --output "/path/to/统计表_$(date +%Y%m%d).md"
```

   可选参数：`--no-detail` 只输出数量表；`--title "标题"`；`--input -` 从标准输入读；多个 CSV 用空格分隔合并统计。
   不传 `--output` 时写到当前目录的 `统计表_<YYYYMMDD>.md`。

3. **汇报结果**：读一遍生成的 Markdown，告诉用户：合计台数、7 类数量、待复核类型；把 `.md` 文件交给用户（或贴出内容）。

4. **自检**（可选）：

```bash
python3 "${HERMES_SKILL_DIR}/scripts/csv_stats.py" --selftest
```

   预期输出 `SELFTEST PASS`。也可以跑完整样例：

```bash
python3 "${HERMES_SKILL_DIR}/scripts/csv_stats.py" \
  --input "${HERMES_SKILL_DIR}/examples/sample.csv" --output /tmp/demo.md
```

   预期：4 行，服务器 1、交换机 1、防火墙 1、网关 1；「无线网关服务器」出现在「待复核类型」。

## 输入列

表头在前 15 行内自动定位，按下面的别名识别；**多出来的列会被忽略，缺的列留空**：

| 模板列 | 可识别的表头 |
| --- | --- |
| 标签ID | 标签ID、标签id、标签 ID、标签编号 |
| 机柜编号 | 机柜编号、机柜号、机柜 |
| 运行中心编号 | 运行中心编号、运行中心、中心编号 |
| 设备型号 | 设备型号、型号 |
| 设备类型 | 设备类型、类型、设备类别 |
| 所属单位 | 设备所属单位、所属单位、使用单位、所属部门 |
| 设备IP | 设备IP、设备ip、IP地址、IP |
| 管理员 | 管理员、负责人 |

没有「设备类型」列会直接报错（退出码 3）；其余列缺失只留空。

## 规则

- **数量**：只统计「标签ID」非空的行；`合计 = 7 类之和 = 标签ID非空行数`；
- **详情**：所有数据行都保留（标签ID为空的行也保留，但不计数），设备类型列写归并后的类别；
- **类型归并**：精确别名优先，其次关键词（堡垒机 > 防火墙 > 数据库 > 网关 > 交换机 > 服务器），都不命中归「其他」；
- **待复核**：一个类型名同时命中多个类别，或无法识别，会单独列出，不藏着；
- **编码**：自动识别 UTF-8（含 BOM）与 GB18030；
- **分隔符**：自动识别逗号、分号、Tab、竖线。

## Pitfalls

- 表被合并单元格、透视表打乱成多行表头 → 先整理成「一行一台设备」再统计；
- 用户如果只想改某一类的归属，让他直接说，不要自行改类别定义；
- 不要把「待复核类型」当成已确认结论，引用时要说明；
- 不需要安装 openpyxl / pandas；如果环境里没有 Python，先确认 `python3 --version`。

## Verification

- 终端输出「合计 N」；
- Markdown 里 `合计` 等于 7 个类别数字之和；
- 标签ID为空的行存在时，合计小于数据行数，这是正常的（文件里会注明）。
