# excel-workbook-automation

[![Tests](https://github.com/shaodi2026/excel-workbook-automation/actions/workflows/tests.yml/badge.svg)](https://github.com/shaodi2026/excel-workbook-automation/actions/workflows/tests.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-blue.svg)](https://www.python.org/downloads/)

**不用装任何第三方包，用纯 Python 标准库真正读写 .xlsx：转换、合并、拆分、透视、模板填充、数据校验、整文件夹批处理，一条命令跑通。**

Real .xlsx read/write with nothing but the Python standard library (zipfile + XML): CSV conversion, merge, split, pivot aggregation, template fill, validation reports and folder batch processing. Zero dependencies, Python 3.11+.

## 快速上手（3 步）

```bash
# 1. 生成示例数据（销售明细 12 行 + 通知模板，含 xlsx 与 csv）
PYTHONPATH=src python3 -m excel_workbook_automation sample --out-dir sample_data

# 2. 按区域透视销售额与数量
PYTHONPATH=src python3 -m excel_workbook_automation pivot sample_data/sales.xlsx pivot.xlsx --keys 区域 --values 销售额,数量 --agg sum,count,avg

# 3. 校验数据质量（查重复键、缺失、类型）
PYTHONPATH=src python3 -m excel_workbook_automation validate sample_data/sales.xlsx --keys 日期,区域,产品
```

也可以直接跑完整演示（透视 + 拆分 + 模板填充 + 校验 + 合并 + 批处理）：

```bash
PYTHONPATH=src python3 examples/demo.py
```

## 示例输出（真实运行）

`PYTHONPATH=src python3 examples/demo.py` 的输出：

```text
Sample workbook: sales.xlsx + sales.csv
Sheets: 销售明细, 通知模板
Sales table: 12 rows x 8 cols
First row: ['2026-12-01', '华东', '云服务器', 12, 899.0, 10788.0, 0.05, True]

Pivot by 区域:
区域 | 销售额_sum | 销售额_count | 销售额_avg | 数量_sum | 数量_count | 数量_avg
华东 | 46429.00 | 4 | 11607.25 | 71.00 | 4 | 17.75
华北 | 35660.00 | 4 | 8915.00 | 40.00 | 4 | 10.00
华南 | 37938.00 | 4 | 9484.50 | 62.00 | 4 | 15.50

Split by 区域:
  华东: 4 rows
  华北: 4 rows
  华南: 4 rows

Template fill:
  标题: 示例科技有限公司 2026年12月 销售简报
  负责人: 张三
  月度目标（万元）: 120
  备注: 本简报由 示例科技有限公司 销售部发布，张三 负责汇总。
  替换 6 处，改动 4 个单元格，缺失键：无

Validation:
表 销售明细：12 行 × 8 列，空行 0 行
- 日期：类型 date，缺失 0/12，不同值 6
- 区域：类型 text，缺失 0/12，不同值 3
- 产品：类型 text，缺失 0/12，不同值 4
- 数量：类型 integer，缺失 0/12，不同值 12，数值 min=2 max=40 mean=14.4167
- 单价：类型 number，缺失 0/12，不同值 4，数值 min=199 max=4999 mean=1507.33
- 销售额：类型 number，缺失 0/12，不同值 12，数值 min=4378 max=17980 mean=10002.2
- 折扣：类型 number，缺失 0/12，不同值 5，数值 min=0 max=0.12 mean=0.0375
- 已回款：类型 boolean，缺失 0/12，不同值 2
重复键（日期+区域+产品）：无

Merge self with dedupe: 12 rows (from 24)

Batch (one corrupt file does not abort the batch):
  total=2 succeeded=1 failed=1
  FAIL broken.xlsx: corrupt zip archive
  OK sales.xlsx: 12 rows x 8 cols -> sales.csv
```

## 功能

| 功能 | 说明 |
| --- | --- |
| 真实 XLSX 写入 | 多工作表、共享字符串去重、整数/浮点/布尔/空单元格、加粗表头、冻结首行、内容自适应列宽（中文按双宽、上限 50、可显式覆盖）、逐列数字格式（`#,##0.00`、`0.0%` 等自定义 numFmts）、日期与时间写为 Excel 序号加日期格式；工作表名自动清洗非法字符 `[]:*?/\`、截断 31 字符、重名加后缀 |
| 真实 XLSX 读取 | 按 workbook 关系映射定位工作表，支持按名/序号选表；共享字符串含富文本多段拼接、inlineStr、单元格类型 `s/b/str/n/e`；空缺单元格读为 None；带日期格式的序号读回为 ISO 字符串（`2026-12-10` 或 `2026-12-10T08:30:00`）；zip 损坏、XML 损坏、部件缺失统一报清晰的 WorkbookError 中文错误 |
| CSV 互转 | 读容忍 UTF-8 BOM；`--coerce` 时推断类型（`true/false` 转布尔、整数转 int、数字转 float，其余留字符串）；写出时布尔为 TRUE/FALSE、日期为 ISO、None 为空字段 |
| 合并 | 多文件多表合并，表头取并集按首次出现顺序对齐，缺失列填 None；`--dedupe 列1,列2` 按key去重保留首行（`1` 与 `"1"` 视为不同key） |
| 拆分 | 按某列的值拆到多张工作表，空值进入「(空)」表，表序为值首次出现顺序 |
| 透视 | 多key分组 + sum/count/avg/min/max；数字字符串参与计算（千分位逗号与百分号亦可），布尔与文本不参与 sum/avg/min/max，count 为非空计数，无数值时 sum/avg/min/max 为 None；输出按key确定性排序，列名形如 `销售额_sum` |
| 模板填充 | 把字符串单元格里的 `{{键}}` 换成映射值（`--data` JSON 文件或重复 `--set k=v`），报告替换处数、改动单元格数与缺失键；`--strict` 时有缺失键直接报错 |
| 校验报告 | 逐列类型推断（integer/number/boolean/date/text/empty/mixed）、缺失数、不同值数、数值 min/max/mean、空行数、按key列查重复键；输出文本、Markdown 或 JSON |
| 批处理 | 扫文件夹内全部 .xlsx/.csv，逐个转 CSV 并在 summary.json 里汇总校验结果；单个坏文件只记一条失败记录，不中断整批 |
| CLI 子命令 | `sample`、`convert`、`merge`、`split`、`pivot`、`fill`、`validate`、`batch`；用户错误一律 stderr 中文提示加退出码 2，不抛 Python 堆栈 |
| 零依赖 | 仅 Python 3.11+ 标准库（zipfile + XML + csv），`PYTHONPATH=src` 即可运行全部功能与测试 |

## 性能基准（本机实测 2026-12-10）

`PYTHONPATH=src python3 benchmarks/bench.py` 本机实测：

| 阶段 | 耗时（秒） | 吞吐 |
| --- | ---: | ---: |
| 写入 20,000 行工作簿（8 列混合类型） | 1.313 | — |
| 读回 20,000 行 | 1.298 | — |
| 写+读合计 | 2.611 | 7,659 行/秒 |
| 50,000 行透视（2 key、2 数值列、3 聚合 -> 20 组） | 0.100 | 500,534 行/秒 |
| 合并 10 个文件 × 5,000 行 | 0.085 | 587,212 行/秒 |

数字随机器负载浮动（同一台机器相邻两次运行写+读合计在 2.4–2.6 秒量级），复跑命令即可复现同量级结果。

## 常用命令

```bash
# CSV 转 XLSX（推断数字与布尔类型）
PYTHONPATH=src python3 -m excel_workbook_automation convert data.csv data.xlsx --coerce

# XLSX 指定工作表转 CSV
PYTHONPATH=src python3 -m excel_workbook_automation convert book.xlsx out.csv --sheet 销售明细

# 合并多个文件并按订单号去重
PYTHONPATH=src python3 -m excel_workbook_automation merge merged.xlsx a.xlsx b.csv --dedupe 订单号

# 按区域拆分到多张工作表
PYTHONPATH=src python3 -m excel_workbook_automation split book.xlsx by_region.xlsx --by 区域

# 模板填充（JSON 数据文件）
PYTHONPATH=src python3 -m excel_workbook_automation fill template.xlsx filled.xlsx --data data.json --strict

# 整文件夹批处理：转 CSV + summary.json 汇总
PYTHONPATH=src python3 -m excel_workbook_automation batch ./inbox --out-dir ./out
```

## Python API

```python
from datetime import date
from excel_workbook_automation import Table, write_workbook, read_sheet, pivot

table = Table(
    headers=["日期", "区域", "销售额"],
    rows=[[date(2026, 12, 1), "华东", 10788.0], [date(2026, 12, 2), "华东", 5970.0]],
    name="销售明细",
    col_formats={2: "#,##0.00"},
)
write_workbook("sales.xlsx", [table])
loaded = read_sheet("sales.xlsx", "销售明细")   # 日期读回为 "2026-12-01" 字符串
result = pivot(loaded, keys=["区域"], values=["销售额"], aggs=["sum", "count"])
print(result.rows)  # [['华东', 16758.0, 2]]
```

## 数据约定

- 表的第一行永远是表头；读取时表头转成字符串，数据行按表头宽度对齐（缺失为 None）。
- 写入支持的单元格类型：None/空字符串（空单元格）、bool、int、float、str、date、datetime。整数写出读回仍是 int，浮点仍是 float。
- 日期单元格写出为 Excel 序号加日期格式，读回为 ISO 字符串（纯日期 `2026-12-10`，带时间 `2026-12-10T08:30:00`），不会读回成 date 对象——需要时用 `datetime.date.fromisoformat` 转换。
- CSV 空字段读为 None；不加 `--coerce` 时其余字段全部是字符串。
- 透视的数值强制转换规则：int/float 直接用；字符串去空格、去千分位逗号、尾随 `%` 除以 100 后能解析为数字的参与计算；布尔、日期、文本不参与 sum/avg/min/max。

## 测试

```bash
PYTHONPATH=src python3 -m unittest discover -s tests -v
```

共 210 个测试，全部通过。包含三组随机对照（固定种子可复现）：透视 vs 朴素字典分组对照、合并 vs 朴素拼接对齐对照、随机表（含中文、浮点、布尔、空单元格、日期）XLSX 写读往返对照；另有损坏 zip/XML、文件缺失、未知列、坏参数等错误路径测试，断言用户错误只报清晰信息不抛堆栈。

## 与同类工具的差异

- 与 openpyxl 相比：本工具零依赖、单文件可搬运，聚焦「表格数据进出与变换」这一窄场景（表头加行列），自带透视、合并、拆分、模板填充、校验与批处理命令；openpyxl 功能面大得多（公式、图表、样式细节、图片），需要那些能力时应直接用 openpyxl。
- 与 pandas 相比：不需要 numpy/pandas 整套依赖与内存模型，适合在受限环境（无网络、只许标准库、嵌入式脚本）里做确定性的表格流水线；pandas 的分析表达力与生态远强于本工具，复杂分析请用 pandas。
- 与 xlsxwriter 相比：本工具既能写也能读，且写的是数据表语义（表头、列格式、冻结首行、自适应列宽一键完成）；xlsxwriter 的格式化与图表能力更强，但只写不读。

## 适用范围与限制（如实说明）

- 不支持公式计算：写入不生成公式，读到公式单元格只取其缓存字符串结果（`str` 类型），不求值。
- 不支持图表、图片、宏（VBA）、数据透视表对象、条件格式、合并单元格的保留：读入时只取单元格值，写出不生成这些部件。用本工具改写一个带图表的文件，图表不会被保留。
- 样式只覆盖加粗表头与数字格式；字体颜色、填充、边框等不处理。
- 读取老式 .xls（二进制格式）不支持，只支持 .xlsx 与 .csv。
- 日期读回为 ISO 字符串而非 date 对象（见「数据约定」）。
- 超大文件（百万行级）会整表载入内存；本工具定位是日常报表与流水线批处理，不是流式引擎。

## FAQ

**问：它写的 xlsx 能用 Excel 和 WPS 打开吗？**
答：能。写出的是标准 Office Open XML 包（workbook、共享字符串、样式、工作表部件齐全），Excel、WPS、LibreOffice 均可打开；表头加粗、首行冻结、列宽与数字格式都会生效。

**问：读一个别人用 Excel 建的文件，日期为什么变成了字符串？**
答：这是刻意约定：带日期格式的序号统一读回为 ISO 字符串（`2026-12-10`），避免时区与类型猜测的歧义；需要 date 对象时一行 `date.fromisoformat` 即可转回，校验报告也会把这类列识别为 date 类型。

**问：CSV 里的数字转成 xlsx 后还是文本怎么办？**
答：加 `--coerce`。转换时会把整数、浮点、`true/false` 推断成对应类型写入；不加该选项则全部按字符串写入，适合保留前导零的编号类数据。

**问：透视时某组全是非数字，sum 会显示什么？**
答：显示为空（None）。sum/avg/min/max 只对可解析为数字的值计算，组内一个数值都没有时结果为 None 而不是 0，避免把「没数据」误读成「合计为零」；count 统计非空单元格数，文本也算。

**问：合并两个表头不完全一样的表会怎样？**
答：表头取并集，按首次出现顺序排列；某个表缺的列在它的行里填 None。需要去重时加 `--dedupe 列名`，按key保留首次出现的行。

**问：文件损坏或列名写错会怎样？会不会抛一堆英文堆栈？**
答：不会。所有用户错误（文件不存在、zip/XML 损坏、工作表或列不存在、JSON 格式错、参数错）都以中文信息打到 stderr 并以退出码 2 结束；批处理里单个坏文件只记入 summary.json，不影响其余文件。

**问：需要安装第三方包或联网吗？**
答：不需要。全部功能仅用 Python 3.11+ 标准库实现，离线可跑；`PYTHONPATH=src` 即可运行，也可以按 pyproject.toml 正常安装后使用 `excel-workbook` 命令。

## 许可证

MIT，见 [LICENSE](LICENSE)。
