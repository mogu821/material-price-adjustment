# Changelog

## 1.1.0 (2026-12-17)

- 新增 `scripts/fetch_info_prices.py`：从造价建材库网自动抓取延安钢材信息价（ld+json 结构化解析、期次枚举、双月映射、规格归一、缺除税价按13%换算并标注、缺项留空记录、URL 留痕、本地缓存、仅标准库）。已实测 2025–2026 共50行并通过 validate/build 端到端。
- 新增 `scripts/ingest_concrete_prices.py`：混凝土价格简易表标准化，按 2026-02 前后 3%→13% 自动换算除税价。
- 新增 `references/auto_fetch_info_prices.md`：钢材全自动 / 混凝土半自动取价指南与合规提示。
- `SKILL.md` 工作流第3步、`README.md` 快速开始接入自动取价说明。

## 1.0.0 (2026-12-17)

- Initial open-source release.
- `SKILL.md` with hard rules and full workflow.
- Generic `build_workbook.py` (concrete + rebar, per-building sheets, monthly/bimonthly price periods, temporary works, steel spec weights, summary).
- `validate.py` for quantity/amount reconciliation.
- Demo project with public Yan'an information prices and fictional quantities.
- Reference docs: contract clauses, methodology, information-price sources, data schemas, Excel layout, case study.
