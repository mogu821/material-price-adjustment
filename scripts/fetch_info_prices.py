#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
fetch_info_prices.py — 从造价建材库网自动抓取延安市钢材信息价，
输出为 material-price-adjustment skill 可直接消费的 steel_prices.csv。

数据源：https://zjcku.com/pricefile.aspx?city=6106 （延安材料信息价列表）
详情页把价格以 <script type="application/ld+json"> 的 ItemList 内嵌，
每条含 name / spec / unit / chushuijia(除税) / hanshuijia(含税) / beizhu。
本脚本只做「取数 + 规范化」，不编造缺失值；抓不到的期次留空并在日志标注。

延安钢材为双月期次：第1期1-2月 … 第6期11-12月。

用法示例：
  # 抓默认全部期次（列表页可见的），输出到示例数据目录
  python scripts/fetch_info_prices.py --out examples/demo/data/steel_prices.csv

  # 只抓 2025、2026 两年
  python scripts/fetch_info_prices.py --years 2025 2026 --out steel_prices.csv

  # 合并到已有 CSV（保留人工已核对的行，同键以新抓取覆盖）
  python scripts/fetch_info_prices.py --years 2026 --out steel_prices.csv --merge

  # 只用缓存、不联网（离线复核）
  python scripts/fetch_info_prices.py --offline --out steel_prices.csv

依赖：仅 Python 标准库（urllib/re/json/csv/argparse），无需第三方包。
"""

import argparse
import csv
import json
import os
import re
import sys
import time
import urllib.request
from datetime import datetime

LIST_URL = "https://zjcku.com/pricefile.aspx?city=6106"
DETAIL_URL = "https://zjcku.com/pricefilede.aspx?fileid={fid}"
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
TIMEOUT = 20
RETRY = 2

# 双月期次 -> (month_start, month_end)
ISSUE_MONTHS = {
    1: ("01", "02"), 2: ("03", "04"), 3: ("05", "06"),
    4: ("07", "08"), 5: ("09", "10"), 6: ("11", "12"),
}

# 规格映射：把站点 (name, spec) 归一到 skill 的 group 口径
# 左侧为匹配规则（name 关键词 + spec 关键词），右侧为 group 名
GROUP_RULES = [
    (("高线", "光圆"), ("6.5",), "HPB300"),
    (("HRB400",), ("8", "10"), "HRB400≤10"),
    (("HRB400",), ("12", "14"), "HRB400 12-18"),
    (("HRB400",), ("16", "25"), "HRB400 16-25"),
    (("HRB400",), ("28", "32"), "HRB400 28-32"),
]
GROUPS = ["HPB300", "HRB400≤10", "HRB400 12-18", "HRB400 16-25", "HRB400 28-32"]

FIELDS = ["issue", "month_start", "month_end", "group", "price_incl", "price_ex", "source"]


def log(msg):
    print("[取价] " + str(msg), file=sys.stderr)


def http_get(url):
    last = None
    for attempt in range(RETRY + 1):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": UA})
            with urllib.request.urlopen(req, timeout=TIMEOUT) as resp:
                return resp.read().decode("utf-8", "ignore")
        except Exception as e:  # noqa: BLE001
            last = e
            if attempt < RETRY:
                time.sleep(1.5 * (attempt + 1))
    raise RuntimeError("请求失败 %s : %s" % (url, last))


def parse_issue_name(name):
    """'延安市2026年第4期信息价' -> (2026, 4) 或 None"""
    m = re.search(r"(20\d{2})\s*年\s*第\s*([1-6])\s*期", name)
    if not m:
        return None
    return int(m.group(1)), int(m.group(2))


def list_issues(html):
    """从列表页解析出 [(year, issue, fid)]，按年份/期次倒序。"""
    pairs = re.findall(
        r'pricefilede\.aspx\?fileid=([0-9a-f]{32})[^>]*>\s*([^<]*?信息价)',
        html, re.I,
    )
    out = []
    seen = set()
    for fid, name in pairs:
        p = parse_issue_name(re.sub(r"\s+", "", name))
        if not p:
            continue
        year, issue = p
        if (year, issue) in seen:
            continue
        seen.add((year, issue))
        out.append((year, issue, fid))
    out.sort(key=lambda x: (x[0], x[1]), reverse=True)
    return out


def map_group(name, spec):
    """把站点材料名/规格映射到 skill 的 group；非目标钢材返回 None。"""
    n = name or ""
    s = spec or ""
    for name_kws, spec_kws, group in GROUP_RULES:
        if not all(k in n for k in name_kws):
            continue
        # spec 关键词做数字级别匹配，避免 '6.5' 误命中其它
        if all(re.search(r"(?<!\d)%s(?!\d)" % re.escape(k), s) or k in s for k in spec_kws):
            return group
    return None


def to_ex(incl, ex, tax_rate):
    """站点缺除税价时，若含税价存在，按法定税率确定换算：除税 = 含税 /(1+税率)。
    这是技能规则允许的确定性换算（非编造），并在来源列标注。"""
    ex = (ex or "").strip()
    incl = (incl or "").strip()
    if ex:
        return ex, False
    if incl:
        try:
            return "%.2f" % (float(incl) / (1.0 + tax_rate)), True
        except ValueError:
            return "", False
    return "", False


def parse_detail(html):
    """从详情页 ld+json ItemList 解析出 {group: (price_incl, price_ex, name, spec)}。"""
    blocks = re.findall(
        r'<script type="application/ld\+json">(.*?)</script>', html, re.S | re.I
    )
    items = []
    for b in blocks:
        try:
            d = json.loads(b)
        except Exception:  # noqa: BLE001
            continue
        if isinstance(d, dict) and "itemListElement" in d:
            items = d["itemListElement"]
            if any("chushuijia" in (it or {}) for it in items):
                break
    result = {}
    for it in items:
        if not isinstance(it, dict) or "chushuijia" not in it:
            continue
        group = map_group(it.get("name"), it.get("spec"))
        if not group:
            continue
        incl = (it.get("hanshuijia") or "").strip()
        ex = (it.get("chushuijia") or "").strip()
        result[group] = (incl, ex, it.get("name", ""), it.get("spec", ""))
    return result


def fetch_all(years=None, cache_dir=None, use_cache_only=False, steel_tax=0.13):
    """返回 (rows, log_lines)。rows 为符合 FIELDS 的 dict 列表。"""
    issues = []
    cache_file = os.path.join(cache_dir, "_zjcku_list.html") if cache_dir else None
    if use_cache_only and cache_file and os.path.exists(cache_file):
        with open(cache_file, encoding="utf-8") as f:
            list_html = f.read()
    else:
        list_html = http_get(LIST_URL)
        if cache_file:
            os.makedirs(cache_dir, exist_ok=True)
            with open(cache_file, "w", encoding="utf-8") as f:
                f.write(list_html)
    issues = list_issues(list_html)
    if years:
        issues = [x for x in issues if x[0] in years]
    if not issues:
        log("警告：列表页未解析到任何期次")
        return [], ["列表页未解析到期次"]

    rows, notes = [], []
    for year, issue, fid in issues:
        issue_name = "%d年第%d期" % (year, issue)
        m1, m2 = ISSUE_MONTHS[issue]
        month_start, month_end = "%d-%s" % (year, m1), "%d-%s" % (year, m2)
        src = DETAIL_URL.format(fid=fid)
        detail_cache = os.path.join(cache_dir, "detail_%d_%d.html" % (year, issue)) if cache_dir else None
        try:
            if use_cache_only and detail_cache and os.path.exists(detail_cache):
                with open(detail_cache, encoding="utf-8") as f:
                    detail_html = f.read()
            else:
                detail_html = http_get(src)
                if detail_cache:
                    with open(detail_cache, "w", encoding="utf-8") as f:
                        f.write(detail_html)
            prices = parse_detail(detail_html)
        except Exception as e:  # noqa: BLE001
            notes.append("%s：抓取失败（%s），未写入" % (issue_name, e))
            log("%s 抓取失败：%s" % (issue_name, e))
            continue
        if not prices:
            notes.append("%s：详情页未解析到目标钢材价格，未写入" % issue_name)
            continue
        for group in GROUPS:
            if group not in prices:
                notes.append("%s：缺 %s，留空待补（不编造）" % (issue_name, group))
                continue
            incl, ex, name, spec = prices[group]
            ex, converted = to_ex(incl, ex, steel_tax)
            note = " | 除税价=含税价÷%.0f%%换算" % (steel_tax * 100) if converted else ""
            rows.append({
                "issue": issue_name,
                "month_start": month_start,
                "month_end": month_end,
                "group": group,
                "price_incl": incl,
                "price_ex": ex,
                "source": src + " | " + name + " " + spec + note,
            })
        log("%s 抓取完成，%d 个规格" % (issue_name, len(prices)))
        time.sleep(0.4)
    return rows, notes


def write_csv(path, rows, merge=False):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    existing = {}
    if merge and os.path.exists(path):
        with open(path, encoding="utf-8-sig") as f:
            for r in csv.DictReader(f):
                existing[(r.get("issue"), r.get("group"))] = r
    for r in rows:
        existing[(r["issue"], r["group"])] = r
    merged = [existing[k] for k in sorted(existing, key=lambda x: (x[0] or "", x[1] or ""), reverse=True)]
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS)
        w.writeheader()
        for r in merged:
            w.writerow({k: r.get(k, "") for k in FIELDS})
    return len(merged)


def main():
    ap = argparse.ArgumentParser(description="抓取延安钢材信息价 -> steel_prices.csv")
    ap.add_argument("--out", default="steel_prices.csv", help="输出 CSV 路径")
    ap.add_argument("--years", nargs="*", type=int, default=None, help="只抓指定年份，如 2025 2026")
    ap.add_argument("--merge", action="store_true", help="与已有 CSV 合并，同键以新值覆盖")
    ap.add_argument("--offline", action="store_true", help="只用缓存，不联网")
    ap.add_argument("--cache-dir", default=".price_cache", help="缓存目录")
    ap.add_argument("--steel-tax", type=float, default=0.13, help="钢材增值税率，用于缺除税价时换算（默认0.13）")
    args = ap.parse_args()

    cache = args.cache_dir if not args.offline else args.cache_dir
    rows, notes = fetch_all(args.years, cache_dir=cache, use_cache_only=args.offline, steel_tax=args.steel_tax)
    total = write_csv(args.out, rows, merge=args.merge)
    print("完成：写入 %d 行 -> %s" % (total, args.out))
    if notes:
        note_path = os.path.splitext(args.out)[0] + ".取价说明.txt"
        with open(note_path, "w", encoding="utf-8") as f:
            f.write("取价时间：%s\n数据源：%s\n" % (datetime.now().strftime("%Y-%m-%d %H:%M"), LIST_URL))
            f.write("说明：以下期次/规格未取到，已留空或以暂代处理，请人工核对后补录。\n\n")
            f.write("\n".join(notes))
        print("未取到项已记录：%s（共 %d 条）" % (note_path, len(notes)))


if __name__ == "__main__":
    main()
