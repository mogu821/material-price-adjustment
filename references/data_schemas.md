# 数据格式（project.json + CSV）

所有数据文件使用 **UTF-8（带 BOM 即可）**；数值列不要带单位、不要带千分位；日期用 `YYYY-MM-DD`，月份用 `YYYY-MM`。

## 1. project.json

```json
{
  "project_name": "示例学校改扩建项目",
  "contract_price": 0,
  "buildings": ["宿舍楼", "餐厅楼"],
  "region": "延安",
  "baseline": {
    "mode": "bill",
    "concrete_info_month": "2025-08",
    "steel_info_issue": "2025年第4期"
  },
  "risk_rate": 0.05,
  "vat_rate": 0.09,
  "concrete": {
    "weights": {
      "C20普通": "C20",
      "C20细石": "C20",
      "C20耐油": "C20",
      "C30P10": "C30P10"
    },
    "price_grade": {
      "C20普通": "C20",
      "C20细石": "C20细石",
      "C20耐油": "C20耐油",
      "C30P10": "C30P10"
    }
  },
  "steel": {
    "groups": ["HPB300", "HRB400≤10", "HRB400 12-18", "HRB400 16-25"],
    "price_group": {}
  },
  "fallback": {
    "餐厅楼": {"C15": "2026-09"}
  },
  "expected": {
    "concrete_total": 0,
    "rebar_total": 0
  },
  "data_dir": "data",
  "contract_file": "contract.md",
  "assumptions_file": "assumptions.md",
  "output": "output/示例学校改扩建项目-材料调价表（清单价基准）.xlsx",
  "prepared_date": "2026-12-17",
  "prepared_by": "示例造价工程师"
}
```

字段说明：

| 字段 | 说明 |
|---|---|
| `project_name` | 项目名称，用于标题/文件名 |
| `contract_price` | 签约合同价（可选，用于封面） |
| `buildings` | 楼栋顺序；如不填则从 BOQ 自动提取 |
| `region` | 信息价地区，如“延安”；用于期次标签 |
| `baseline.mode` | `bill`＝基准价（除税）＝清单价；`info`＝基准价＝指定期次信息价 |
| `baseline.concrete_info_month` | `info` 模式下混凝土基准价月份 |
| `baseline.steel_info_issue` | `info` 模式下钢材基准价期次 |
| `risk_rate` | 风险幅度，默认 0.05（±5%） |
| `vat_rate` | 增值税率，默认 0.09（9%） |
| `concrete.weights` | BOQ 强度/子类 → 用于时间权重的浇筑强度（默认同名） |
| `concrete.price_grade` | BOQ 强度/子类 → 取哪个价格行（默认同名） |
| `steel.groups` | 钢筋规格分组顺序 |
| `steel.price_group` | BOQ 规格分组 → 价格行分组（默认同名） |
| `fallback` | 某楼某强度无实际浇筑权重时，整笔归入某月（如餐厅 C15 → 2026-09） |
| `expected` | 期望总量（可选；用于校验） |
| `data_dir` | 存放 CSV 的目录（相对 project.json） |
| `contract_file` / `assumptions_file` | 合同条款/假设文本（Markdown，可选） |
| `output` | 输出 Excel 路径（相对 project.json） |
| `prepared_date` / `prepared_by` | 封面落款 |

## 2. boq_concrete.csv（混凝土清单人材机）

| 列 | 说明 |
|---|---|
| `building` | 楼栋，如“宿舍楼”“餐厅楼” |
| `grade` | 强度等级/子类，如 C15、C20普通、C20细石、C30、C30P10 |
| `quantity` | 清单人材机数量（m³） |
| `bid_price` | 清单材料单价（除税，元/m³） |
| `source` | 来源（文件/表/行号） |
| `note` | 备注 |

示例：

```csv
building,grade,quantity,bid_price,source,note
宿舍楼,C15,200.0000,400.00,宿舍人材机.xlsx!项目人材机明细!R618,预拌混凝土C15
宿舍楼,C20普通,80.0000,410.00,宿舍人材机.xlsx!项目人材机明细!R619,预拌混凝土C20
宿舍楼,C25,250.0000,420.00,宿舍人材机.xlsx!项目人材机明细!R620,预拌混凝土C25
宿舍楼,C30,4000.0000,430.00,宿舍人材机.xlsx!项目人材机明细!R622,预拌混凝土C30
宿舍楼,C40,800.0000,460.00,宿舍人材机.xlsx!项目人材机明细!R623,预拌混凝土C40
```

## 3. boq_rebar.csv（钢筋清单人材机）

| 列 | 说明 |
|---|---|
| `building` | 楼栋 |
| `group` | 规格分组，如 HPB300、HRB400≤10、HRB400 12-18、HRB400 16-25 |
| `quantity_t` | 清单人材机数量（t） |
| `bid_price` | 清单材料单价（除税，元/t） |
| `source` | 来源（文件/表/行号） |
| `note` | 备注 |

示例：

```csv
building,group,quantity_t,bid_price,source,note
宿舍楼,HPB300,20.0000,3730.00,宿舍人材机.xlsx!R14,HPB300 φ10以内
宿舍楼,HRB400≤10,200.0000,3730.00,宿舍人材机.xlsx!R16,HRB400 φ10以内
宿舍楼,HRB400 12-18,150.0000,3730.00,宿舍人材机.xlsx!R18,HRB400 ≤18
宿舍楼,HRB400 16-25,250.0000,3730.00,宿舍人材机.xlsx!R20,HRB400 ≤25
```

## 4. pours.csv（浇筑记录）

| 列 | 说明 |
|---|---|
| `date_start` | 起始日期 YYYY-MM-DD |
| `date_end` | 结束日期 YYYY-MM-DD；同一天则相同 |
| `month` | 归属月份 YYYY-MM（可选；不填则用 date_start 前7位；后期整笔可填 2026-09） |
| `building` | 楼栋 |
| `grade_raw` | 原始强度，如 C30、C35P10、C30P10 |
| `grade_mapped` | 归并后强度（用于匹配 `concrete.weights`/BOQ 的 `grade`） |
| `volume` | 数量（m³） |
| `is_temp` | Y/N；Y 为临时工程，不参与权重 |
| `note` | 备注（跨日、后期、拆分等） |

示例：

```csv
date_start,date_end,month,building,grade_raw,grade_mapped,volume,is_temp,note
2025-10-25,2025-10-25,2025-10,餐厅楼,C40,C40,500.00,N,餐厅桩基
2026-05-14,2026-05-15,2026-05,餐厅楼,C35P10,C30P10,800.00,N,筏板；跨日按日拆分
2026-08-21,2026-11-20,2026-09,餐厅楼,C20,C20,103.00,N,后期二次结构整笔
2025-11-04,2025-11-04,2025-11,临时工程,C20,C20,50.00,Y,临时道路硬化
```

## 5. concrete_prices.csv（混凝土信息价，长表）

| 列 | 说明 |
|---|---|
| `month` | 月份 YYYY-MM |
| `grade` | 强度/子类，如 C15、C20、C20细石、C30、C30P10；需覆盖 `price_grade` 中所有值 |
| `price_incl` | 含税信息价（元/m³） |
| `price_ex` | 除税信息价（元/m³） |
| `tax_rate` | 含税口径税率（0.03/0.13） |
| `source` | 来源（文件/URL/发布日期） |

示例：

```csv
month,grade,price_incl,price_ex,tax_rate,source
2026-05,C30,370.00,327.43,0.13,陕西省预拌混凝土信息价格一览表（2026、5）延安列
2026-05,C20细石,360.00,318.58,0.13,同上（C20+细石10含税）
```

> 细石/耐油价格：建议在价格表中直接给出除税价，避免脚本里再按税率加价。C20细石 = C20 + 10元/m³（含税）按税率折算；C20耐油按项目口径。

## 6. steel_prices.csv（钢材信息价，长表）

| 列 | 说明 |
|---|---|
| `issue` | 期次，如“2025年第6期”“2026年第2期” |
| `month_start` | 适用起始月 YYYY-MM |
| `month_end` | 适用结束月 YYYY-MM |
| `group` | 规格分组（需覆盖 `steel.price_group` 的值） |
| `price_incl` | 含税信息价（元/t） |
| `price_ex` | 除税信息价（元/t） |
| `source` | 来源（URL/文件/发布日期） |

示例：

```csv
issue,month_start,month_end,group,price_incl,price_ex,source
2025年第6期,2025-11,2025-12,HPB300,3559.61,3150.10,延安市2025年第6期信息价
2025年第6期,2025-11,2025-12,HRB400≤10,3568.44,3157.91,同上
2025年第6期,2025-11,2025-12,HRB400 12-18,3505.44,3102.16,同上
2025年第6期,2025-11,2025-12,HRB400 16-25,3457.57,3059.80,同上
```

> 延安钢材为双月期次；“HRB400 12-18”可用 12-14 信息价近似，需在说明中写明。

## 7. 可选文本

- `contract.md`：合同条款摘录、基准价取值说明。生成器会原样写入“合同条款与依据”表。
- `assumptions.md`：项目特有的假设、异常、待确认事项。生成器会原样写入“口径与假设”表。

## 8. 常见数据问题

- 数量列有千分位/单位：先清洗为纯数字。
- 日期是 Excel 序列号：先转换为日期；跨日区间拆分。
- 强度大小写/空格不一致：统一大写、去空格。
- 同一 BOQ `grade` 多个 `bid_price`：说明不同子目/子类，应拆成不同 grade（如 C20普通/C20细石）；生成器按行加权时要求同一 grade 的 bid_price 一致，否则报错/取加权。
- 钢筋原单位 kg 与 t 混用：统一折算为 t。
