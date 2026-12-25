# 机房设备表工具集（Hermes 技能）

三个互相独立、只用 Python 标准库的技能：

| 技能 | 作用 | 输入 → 输出 |
| --- | --- | --- |
| `equipment-excel-to-csv` | 多 Sheet Excel 转 CSV，处理合并单元格 | `.xlsx` → 每个 Sheet 一个 `.csv` |
| `equipment-csv-stats` | 按 7 类统计并生成 Markdown 统计表 | `.csv` → `统计表_*.md` |
| `equipment-type-check` | 逐个联网核对型号与类型，出人工确认报告 | `.csv` → `类型核对报告_*.md`（不改 CSV） |

三个技能都可以单独安装、单独使用；不需要 openpyxl / pandas，不需要 API key。

## 一把梭自测（不需要 Hermes / 不需要联网）

在仓库目录下运行：

```bash
python3 quick_test.py
```

它会依次跑三个技能的 `--selftest`，再用示例走一遍「Excel → CSV → 型号核对 → 人工确认 → 统计」，最后打印 `ALL TESTS PASS`。只依赖 Python 标准库。

生成的文件保留在 `quick_test_output/`，可以直接打开 `统计表.md` 和 `核对报告.md` 看效果。

## 典型流程（带人工确认）

```
设备表.xlsx
   │  equipment-excel-to-csv
   ▼
CSV（每个 Sheet 一个）
   │  equipment-type-check
   ▼
型号核对报告 → 人工确认；需要时修正 CSV 的「设备类型」列
   │  equipment-csv-stats
   ▼
统计表.md
```

## 一步跑完整流程（本地）

```bash
python3 run_workflow.py --input 设备表.xlsx
```

它会依次执行「Excel → CSV」「型号核对」，然后**停下来**等你看报告：确认无误或修改好 CSV 的「设备类型」列后，按 `y` 才继续统计。每次运行新建 `workflow_output/workflow_YYYYMMDD_HHMMSS/`，不会覆盖上一次。

常用参数：

```bash
# 不联网快速演练（核对只查表内矛盾）
python3 run_workflow.py --input 设备表.xlsx --offline --yes

# 已经核对过，直接统计
python3 run_workflow.py --input 设备表.csv --skip-check

# 先查前 20 个型号
python3 run_workflow.py --input 设备表.xlsx --limit 20
```

## 安装

在 Hermes 里逐个安装（本仓库名是 `hermes-csv-stats`，路径在 `skills/` 下）：

```bash
hermes skills install phyea/hermes-csv-stats/skills/equipment-excel-to-csv --yes
hermes skills install phyea/hermes-csv-stats/skills/equipment-csv-stats --yes
hermes skills install phyea/hermes-csv-stats/skills/equipment-type-check --yes
```

安装后新开对话。也可以只装其中某一个。

## 使用示例

**1. Excel 转 CSV**

> 用 equipment-excel-to-csv 把这个 Excel 转成 CSV。

**2. CSV 统计**

> 用 equipment-csv-stats 统计这个 CSV，按设备统计表输出 Markdown。

**3. 型号核对**

> 用 equipment-type-check 核对这个 CSV，型号和类型对不上的列出来给我确认。

每个技能里都带 `--selftest`，可以让 Hermes 运行自检：

```bash
python3 "${HERMES_SKILL_DIR}/scripts/xlsx_to_csv.py" --selftest
python3 "${HERMES_SKILL_DIR}/scripts/csv_stats.py" --selftest
python3 "${HERMES_SKILL_DIR}/scripts/type_check.py" --selftest
```

## 目录结构

```
skills/
├── equipment-excel-to-csv/
│   ├── SKILL.md
│   ├── scripts/xlsx_to_csv.py
│   └── examples/sample.xlsx
├── equipment-csv-stats/
│   ├── SKILL.md
│   ├── scripts/csv_stats.py
│   └── examples/sample.csv
└── equipment-type-check/
    ├── SKILL.md
    ├── scripts/type_check.py
    └── examples/{sample.csv, sample_fixture.json}
```

每个技能自包含，不互相 import。Hermes 安装时只会复制 `SKILL.md` 里明确引用的文件，所以不要再加跨技能的公共模块。

## 输入列约定

统计和核对都按表头名识别（前 15 行内自动定位），常见别名都能识别：

| 需要的列 | 可识别的表头 |
| --- | --- |
| 标签ID | 标签ID、标签id、标签 ID、标签编号 |
| 机柜编号 | 机柜编号、机柜号、机柜 |
| 运行中心编号 | 运行中心编号、运行中心、中心编号 |
| 设备型号 | 设备型号、型号 |
| 设备类型 | 设备类型、类型、设备类别 |
| 所属单位 | 设备所属单位、所属单位、使用单位、所属部门 |
| 设备IP | 设备IP、设备ip、IP地址、IP |
| 管理员 | 管理员、负责人 |

7 个标准类别：服务器、交换机、堡垒机、防火墙、网关、数据库、其他。
类型归并规则：精确别名优先，其次关键词（堡垒机 > 防火墙 > 数据库 > 网关 > 交换机 > 服务器），都不命中归「其他」并列入待复核。

## 各技能细节

### equipment-excel-to-csv

- 默认转换全部 Sheet；多 Sheet 时每个 Sheet 一个文件（`原文件名_Sheet名.csv`）；
- 合并单元格默认用左上角值填充（可用 `--no-merge-fill` 关闭）；
- 日期输出 `YYYY-MM-DD`；公式用缓存值，不重算；
- 支持 `--sheet` 指定 Sheet、`--output-dir` 指定输出目录、`--no-overwrite`；
- 只支持 `.xlsx`；`.xls` 请先另存。

### equipment-csv-stats

- 数量区只统计「标签ID」非空的行；`合计 = 7 类之和 = 标签ID非空行数`；
- 详情区保留所有数据行；类型列写归并后的类别；
- 输出含：设备数量、设备详情、类型归并说明、待复核类型；
- `--counts-only` 只输出 7 类数量表（默认文件名 `最终统计表_<YYYYMMDD>.md`），用于「最终统计」；
- `--no-detail` 输出数量 + 归并说明，不含设备明细；
- **不要按型号汇总，也不要因为型号核对报告而过滤统计行**；类型有改动时改 CSV 的「设备类型」列再重跑。

只要 7 类数量表（例如「最终统计」）时：

```bash
python3 skills/equipment-csv-stats/scripts/csv_stats.py \
  --input csv/*.csv --output 最终统计表.md --counts-only
```


### equipment-type-check

- 按型号去重后逐个联网检索（默认 360 桌面版 → 360 手机版 → Bing），只出报告；
- 结论分：一致 / 疑似不一致 / 表内矛盾 / 无法核对 / 未核对；
- 报告带来源链接和「已核验 / 未核验」标记，供人工确认；
- `--offline` 只查表内矛盾；`--probe` 检测网络；`--limit N` 控制本次核对多少型号；
- 缓存文件 `type_check_cache.json`，重复运行更快；
- 不修改 CSV，不生成新 CSV。

## 限制

- 联网核对依赖 Hermes 终端能访问外网；如果终端不能联网但 Hermes 有 `web_search` 工具，技能里给出了人工兜底说明；
- 搜索站点有反爬，个别型号会「无法核对」，这是正常结果，不会编造；
- 合并的多行表头会原样转成多行，复杂表头需要在统计前人工整理；
- 报告是建议，不是结论；「疑似不一致」需要人工确认。

## 本地开发与测试

```bash
# 三项自检（不联网、不需要第三方库）
python3 skills/equipment-excel-to-csv/scripts/xlsx_to_csv.py --selftest
python3 skills/equipment-csv-stats/scripts/csv_stats.py --selftest
python3 skills/equipment-type-check/scripts/type_check.py --selftest

# 联网探测（可选）
python3 skills/equipment-type-check/scripts/type_check.py --probe
```

## 许可

MIT，见 [LICENSE](LICENSE)。
