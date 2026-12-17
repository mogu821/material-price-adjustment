# Construction Material Price Adjustment Skill (Concrete & Rebar)

> A reusable agent skill and Python toolkit that turns an owner contract, BOQ 人材机 quantities, actual pour records, and time-matched information prices into an auditable, building-by-building Excel price-adjustment workbook.

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](https://www.python.org/)

## What it does

- Reads the price-adjustment clause in an owner contract (baseline price, ±5% risk band, adjustable materials).
- Uses **contract BOQ 人材机 quantities** (not actual consumption) for quantities.
- Uses **actual pour dates/months only as time-allocation weights**.
- Selects the **information price by the pour month / corresponding issue** — concrete monthly, rebar bimonthly in Yan'an — and labels the issue used on every row.
- Splits the workbook by building (dormitory, canteen, etc.).
- Excludes temporary works, handles later secondary-structure pours, grade mapping, tax-rate changes (3% → 13% for concrete in Feb 2026), and ex-tax comparison.
- Allocates rebar by concrete pour progress and weights steel prices by specification group.
- Produces a fully auditable workbook: cover, summary, monthly price selection, per-building concrete/rebar sheets, steel spec weights, price tables, BOQ quantities, pour details, temporary works, contract clauses, assumptions.

## Quick start

```bash
pip install -r requirements.txt
python scripts/build_workbook.py --project examples/demo/project.json
python scripts/validate.py --project examples/demo/project.json
```

Output: `examples/demo/output/示例学校改扩建项目-材料调价表（清单价基准）.xlsx`

The demo uses public Yan'an information prices and fictional quantities/pours. The project name is fictional.

## Default baseline

The default is **基准价（除税）＝清单价** (contract bill price, ex-tax), which corresponds to special clause ③. A different baseline (e.g. a specific information-price issue) can be configured with `baseline.mode = "info"`.

Unified adjustment rule (covers clauses ①/②/③):

```text
up   = max(bill_price, baseline_price) × (1 + risk_rate)
down = min(bill_price, baseline_price) × (1 - risk_rate)
if current > up:   adjustment = current - up
elif current < down: adjustment = current - down
else:              adjustment = 0
```

## Use as an agent skill

Place the whole folder under your agent's skills directory, keeping `SKILL.md` at the root. The agent loads `SKILL.md` and follows the workflow (read contract → extract BOQ → parse pours → collect time-matched prices → build data → run generator → validate → deliver).

## License

MIT. See [LICENSE](LICENSE).

## Disclaimer

This tool produces a cost-estimation workbook. It does not replace contract confirmation, measurement/payment, audit, or tax treatment. Information-price data remains subject to the original publishers' terms.
