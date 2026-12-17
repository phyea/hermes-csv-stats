# hermes-equipment-csv-stats

Hermes Agent 技能：把机房设备 CSV 统计成一份 Markdown 统计文件。

- 读取 CSV（UTF-8 / GB18030，逗号 / 分号 / Tab 自动识别）
- 设备类型自动归并到模板的 7 个类别：服务器、交换机、堡垒机、防火墙、网关、数据库、其他
- 输出 Markdown：设备数量、设备详情、类型归并说明、待复核类型
- 只用 Python 标准库；不联网、不生成 Excel、不改原始 CSV

## 目录结构

```
.
├── README.md
├── LICENSE
├── .gitignore
└── skills/
    └── equipment-csv-stats/
        ├── SKILL.md
        ├── scripts/
        │   └── csv_stats.py
        └── examples/
            └── sample.csv
```

## 安装

1. 在 GitHub 新建仓库（例如 `hermes-csv-stats`，选 Public）；
2. 把本目录下的 `README.md`、`LICENSE`、`skills` 上传到仓库根目录；
   结构必须是 `skills/equipment-csv-stats/SKILL.md`；
3. 在 Hermes 里执行（把 `2019272251-ops` 和仓库名换成你的）：

```bash
hermes skills install 2019272251-ops/hermes-csv-stats/skills/equipment-csv-stats --yes
```

4. 新开一个对话，然后上传 CSV，说：

> 用 equipment-csv-stats 统计这个 CSV，按设备统计表输出 Markdown。

也可以直接贴 CSV 文本，告诉它「统计这个表」。

## 输出示例（节选）

```markdown
# 核心机房设备统计

- 数据行：9 行；标签ID非空：9 行
- 合计：9 台

## 设备数量

| 服务器 | 交换机 | 堡垒机 | 防火墙 | 网关 | 数据库 | 其他 | 合计(台) |
| ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| 5 | 3 | 0 | 0 | 1 | 0 | 0 | 9 |

## 设备详情

| 标签ID | 机柜编号 | 运行中心编号 | 设备型号 | 设备类型 | 所属单位 | 设备IP | 管理员 |
| --- | --- | --- | --- | --- | --- | --- | --- |
| 4096 | E02 | 01-202000000001 | Huawei S6720-30C-EI-24S | 交换机 | 网络中心 |  | 任晨 |
...

## 类型归并说明

| 原始类型 | 归入类别 | 行数 | 依据 |
| --- | --- | ---: | --- |
| 交换机 | 交换机 | 2 | 精确匹配 |
| 无线网关服务器 | 网关 | 1 | 关键词（多义） |

## 待复核类型

| 原始类型 | 当前归入 | 行数 | 说明 |
| --- | --- | ---: | --- |
| 无线网关服务器 | 网关 | 1 | 关键词（多义） |
```

## 使用方式

```bash
# 单个 CSV
python3 skills/equipment-csv-stats/scripts/csv_stats.py --input devices.csv

# 指定输出
python3 skills/equipment-csv-stats/scripts/csv_stats.py \
  --input devices.csv --output 统计表_20261217.md

# 只要数量表，不要明细
python3 skills/equipment-csv-stats/scripts/csv_stats.py --input devices.csv --no-detail

# 多个 CSV 合并统计
python3 skills/equipment-csv-stats/scripts/csv_stats.py --input a.csv b.csv

# 从标准输入读（粘贴文本时可用）
cat devices.csv | python3 skills/equipment-csv-stats/scripts/csv_stats.py --input -
```

## 统计口径

- 数量区只统计「标签ID」非空的行；`合计 = 7 类之和 = 标签ID非空行数`；
- 详情区保留所有数据行，类型列写归并后的类别；
- 类型归并：精确别名优先，其次关键词（堡垒机 > 防火墙 > 数据库 > 网关 > 交换机 > 服务器），都不命中归「其他」；
- 多义或未识别类型会进入「待复核类型」，不会悄悄当成确定结论；
- 表头在前 15 行内自动定位；多余列忽略，缺列留空；缺「设备类型」列时报错退出（退出码 3）。

## 为什么这次更稳

- **单脚本**：`SKILL.md` 只引用 `scripts/csv_stats.py` 和 `examples/sample.csv`，引用到的文件都会被 Hermes 复制；没有 `common/` 之类的隐藏子模块，不会出现"装上了但 import 失败"；
- **零第三方依赖**：只用 Python 标准库，不依赖 openpyxl/pandas，Hermes 的终端沙箱里不需要额外安装；
- **不写 Excel、不联网**：不涉及文件写入冲突、不涉及搜索反爬。

## 本地自测

```bash
python3 skills/equipment-csv-stats/scripts/csv_stats.py \
  --input skills/equipment-csv-stats/examples/sample.csv --output /tmp/demo.md
```

预期：4 行，服务器 1、交换机 1、防火墙 1、网关 1；「无线网关服务器」出现在「待复核类型」。

## 许可

MIT，见 [LICENSE](LICENSE)。
