#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ingest_concrete_prices.py — 把"人工/Agent 从信息价文章或图片表格读出的混凝土价格"
标准化为 skill 可直接消费的 concrete_prices.csv，并自动按政策税率换算除税价。

背景：陕西省预拌混凝土信息价（含延安列）由陕西省混凝土行业协会按月发布在
微信公众号，站点正文有反爬、表格为图片，无法用纯脚本稳定抓取。因此混凝土
采用"Agent 读图/读文章 -> 录入简易表 -> 本脚本标准化"的半自动方式。

税率政策（以项目实际/当期文件为准）：
  - 2025-08 ~ 2026-01：3%（简易计税）
  - 2026-02 起：13%（一般计税）  —— 依据财政部税务总局公告2026年第10号
可用 --switch-month / --tax-before / --tax-after 覆盖。

输入简易 CSV（表头：month,grade,price_incl,source）：
  month,grade,price_incl,source
  2026-09,C30,415,https://www.sxjzy.org/h-nd-43117.html
  2026-09,C35,430,
source 可留空，用 --default-source 统一填。

输出字段（与 skill 一致）：
  month,grade,price_incl,price_ex,tax_rate,source

用法：
  python scripts/ingest_concrete_prices.py --in raw_concrete.csv \
      --out examples/demo/data/concrete_prices.csv \
      --default-source "陕西省混凝土行业协会2026年9月信息价" --merge

依赖：仅标准库。
"""

import argparse
import csv
import os
import sys

FIELDS = ["month", "grade", "price_incl", "price_ex", "tax_rate", "source"]


def tax_rate_for(month, switch_month, tax_before, tax_after):
    return tax_after if month >= switch_month else tax_before


def main():
    ap = argparse.ArgumentParser(description="混凝土价格标准化 + 除税换算")
    ap.add_argument("--in", dest="inp", required=True, help="简易输入 CSV：month,grade,price_incl[,source]")
    ap.add_argument("--out", required=True, help="输出 concrete_prices.csv 路径")
    ap.add_argument("--default-source", default="", help="source 为空时统一填入的来源说明")
    ap.add_argument("--switch-month", default="2026-02", help="税率切换月份（含），默认 2026-02")
    ap.add_argument("--tax-before", type=float, default=0.03, help="切换前税率，默认 0.03")
    ap.add_argument("--tax-after", type=float, default=0.13, help="切换后税率，默认 0.13")
    ap.add_argument("--merge", action="store_true", help="与已有输出合并，同键以新值覆盖")
    args = ap.parse_args()

    rows = {}
    if args.merge and os.path.exists(args.out):
        with open(args.out, encoding="utf-8-sig") as f:
            for r in csv.DictReader(f):
                rows[(r.get("month", "").strip(), r.get("grade", "").strip())] = r

    skipped = []
    with open(args.inp, encoding="utf-8-sig") as f:
        for i, r in enumerate(csv.DictReader(f), 2):
            month = (r.get("month") or "").strip()
            grade = (r.get("grade") or "").strip()
            incl_s = (r.get("price_incl") or "").strip()
            if not month or not grade or not incl_s:
                skipped.append("第%d行：month/grade/price_incl 不完整，跳过" % i)
                continue
            try:
                incl = float(incl_s)
            except ValueError:
                skipped.append("第%d行：price_incl 非数值(%s)，跳过" % (i, incl_s))
                continue
            tax = tax_rate_for(month, args.switch_month, args.tax_before, args.tax_after)
            ex = incl / (1.0 + tax)
            src = (r.get("source") or "").strip() or args.default_source
            rows[(month, grade)] = {
                "month": month, "grade": grade,
                "price_incl": "%.2f" % incl, "price_ex": "%.2f" % ex,
                "tax_rate": ("%g" % tax), "source": src,
            }

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    ordered = [rows[k] for k in sorted(rows)]
    with open(args.out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS)
        w.writeheader()
        for r in ordered:
            w.writerow({k: r.get(k, "") for k in FIELDS})

    print("完成：写入 %d 行 -> %s" % (len(ordered), args.out))
    if skipped:
        print("跳过 %d 行：" % len(skipped), file=sys.stderr)
        for s in skipped:
            print("  - " + s, file=sys.stderr)


if __name__ == "__main__":
    main()
