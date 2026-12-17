# 信息价自动/半自动取价指南

本模块说明如何让 skill 的取价环节（SKILL.md 工作流第 3 步）自动化。
结论先行：**钢材可全自动抓取；混凝土只能半自动（Agent 读图/读文章→录入→脚本标准化）**。

## 一、为什么两种材料不一样

| 材料 | 数据源 | 页面形态 | 可否纯脚本抓取 |
|---|---|---|---|
| 钢材 | 造价建材库网 `zjcku.com/pricefile.aspx?city=6106` | 详情页把价格以 `application/ld+json` 的 ItemList 内嵌，含除税价 `chushuijia`、含税价 `hanshuijia` | ✅ 可，站点无需登录、结构稳定 |
| 混凝土 | 陕西省混凝土行业协会（微信公众号文章，建筑业协会站 `sxjzy.org` 转载） | 正文为图片表格；协会站有反爬（直连返回空） | ❌ 不可，需 Agent 读图/OCR 后录入 |

因此采用两套脚本：钢材全自动 `fetch_info_prices.py`，混凝土半自动 `ingest_concrete_prices.py`。

## 二、钢材：全自动抓取

```bash
# 1. 抓取延安全部可见期次（2024—2026），输出标准 CSV
python scripts/fetch_info_prices.py \
    --years 2024 2025 2026 \
    --out data/steel_prices.csv

# 2. 只抓某几年、追加合并（保留已人工核对的行）
python scripts/fetch_info_prices.py \
    --years 2026 --merge --out data/steel_prices.csv

# 3. 离线复核（用上次缓存，不联网）
python scripts/fetch_info_prices.py --offline --out data/steel_prices.csv
```

脚本行为：
- 列表页自动枚举期次；详情页解析 ld+json；按双月期次映射 `month_start/month_end`。
- 规格映射为 skill 口径：`HPB300`、`HRB400≤10`、`HRB400 12-18`、`HRB400 16-25`、`HRB400 28-32`。
- 站点缺除税价时，若有含税价则按 `--steel-tax`（默认 13%）确定性换算 `除税=含税÷1.13`，并在 `source` 标注"换算"——符合 skill 规则，不编造。
- 抓不到的期次/规格**留空并记录**到同名 `.取价说明.txt`，不填假数（对应硬规则第 9 条）。
- 每行 `source` 保留详情页 URL 与原始材料名/规格，可审计。
- 仅用 Python 标准库，无第三方依赖；带本地缓存与重试。

已实测：延安 2025–2026 共 10 期 × 5 规格 = 50 行，端到端通过 skill 的 `validate.py` 与 `build_workbook.py`。

## 三、混凝土：半自动（Agent 取价 + 脚本标准化）

步骤：
1. Agent（WorkBuddy）用联网检索/网页读取打开最新一期《陕西省预拌混凝土信息价格一览表》，读取其中"延安"列 C15/C20/C25/C30/C35/C40/C30P10/C35P10 等含税价。注意表注（细石+10、泵送已含、冬季措施费另计、2026-02 起 13%）。
2. 把读到的价格写成简易 CSV（表头 `month,grade,price_incl,source`，source 可留空）：

```csv
month,grade,price_incl,source
2026-09,C30,415,https://www.sxjzy.org/h-nd-43117.html
2026-09,C35,430,
```

3. 运行标准化脚本，自动按月份切换税率换算除税价：

```bash
python scripts/ingest_concrete_prices.py \
    --in raw_concrete.csv \
    --out data/concrete_prices.csv \
    --default-source "陕西省混凝土行业协会2026年9月信息价" \
    --merge
```

脚本行为：
- 税率切换：`2026-02` 之前 3%、含当月起 13%（可用 `--switch-month/--tax-before/--tax-after` 覆盖，以当期政策为准）。
- `price_ex = price_incl ÷ (1+税率)`，写入 `tax_rate` 列。
- 同键（month+grade）以新值覆盖，`--merge` 保留人工已核对行。

## 四、接入 skill 工作流

取价完成后，把生成的两个 CSV 放到项目 `data_dir` 指定目录（默认 `data/`），保持文件名 `steel_prices.csv` / `concrete_prices.csv`，后续照常：

```bash
python scripts/build_workbook.py --project project.json
python scripts/validate.py --project project.json
```

## 五、可靠性与合规提示

- 造价建材库网为第三方整理站，**期次与数值应与官方《延安工程造价信息》/协会发布核对**后用于正式结算；本脚本仅替代人工抄录。
- 信息价数据版权归原发布机构；抓取仅限项目内部测算使用，遵守来源站使用条款。
- 混凝土读图存在识别误差，C30/C35/C40/C30P10 等关键等级务必人工复核；不确定的格子留空标注，不要猜。
- 各期"未获取/暂代"关系在 `.取价说明.txt` 与 skill 的"口径与假设"Sheet 中同步说明。

## 六、扩展到其它城市

- 钢材：把 `LIST_URL` 的 `city=6106`（延安）换成目标城市代码，并核对详情页 ld+json 字段是否一致。
- 混凝土：换用当地造价管理机构/行业协会发布源，按同样的"读取→简易 CSV→标准化"流程处理；期次可能是月/季/双月，映射表按当地规则调整。
