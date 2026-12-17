#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Extract BOQ 人材机 rows from a 人材机 workbook into the standard CSV format.

This is a helper / starting point. Real 人材机 exports vary by software and
column names; adjust the header names below if needed.

Examples:
    python scripts/extract_boq.py \
        --input "宿舍人材机.xlsx" --sheet "项目人材机明细所有人材机表" --header-row 2 \
        --building "宿舍楼" --kind concrete --output data/boq_concrete.csv

    python scripts/extract_boq.py \
        --input "宿舍人材机.xlsx" --sheet "项目人材机明细所有人材机表" --header-row 2 \
        --building "宿舍楼" --kind rebar --output data/boq_rebar.csv
"""
from __future__ import annotations
import argparse, csv, os, re, sys
from openpyxl import load_workbook

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass

# Header names in the source sheet. Adjust if the export uses different names.
COL = {
    "code": "编号",
    "name": "名称",
    "spec": "规格型号",
    "unit": "单位",
    "qty": "数量",
    "price": "市场价",
}

STANDARD_GRADES = ["C15", "C20", "C25", "C30", "C35", "C40", "C45", "C50", "C55", "C60"]


def num(x):
    if x is None:
        return 0.0
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x).replace(",", "").strip()
    if not s:
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def concrete_grade(name: str, spec: str) -> str:
    text = f"{name} {spec}".upper()
    m = re.search(r"C(\d{2})(P\d+)?", text)
    if not m:
        return ""
    base = "C" + m.group(1) + (m.group(2) or "")
    # Normalize P10/P8 etc.
    base = re.sub(r"P(\d+)", lambda x: "P" + x.group(1), base)
    extra = ""
    if "细石" in text:
        extra += "细石"
    if "耐油" in text:
        extra += "耐油"
    return base + extra


def rebar_group(name: str, spec: str) -> str:
    text = f"{name} {spec}".upper()
    # HPB300 / plain round / wire rod
    if any(k in text for k in ["HPB300", "光圆", "圆钢", "盘条", "高线"]):
        if not any(k in text for k in ["HRB400", "带肋", "螺纹", "三级"]):
            return "HPB300"
    if any(k in text for k in ["HRB400", "带肋", "螺纹", "三级"]):
        if "28" in text or "32" in text:
            return "HRB400 28-32"
        if any(k in text for k in ["≤25", "16-25", "16～25", "16~25"]):
            return "HRB400 16-25"
        if any(k in text for k in ["≤18", "12-18", "12～18", "12~18", "Φ14", "φ14", "Ф14"]):
            return "HRB400 12-18"
        if any(k in text for k in ["≤10", "8-10", "8～10", "8~10", "φ10以内", "Φ10以内", "Ф10以内"]):
            return "HRB400≤10"
        return "HRB400 其他"
    if "钢筋" in text:
        return "其他（未注明牌号）"
    return ""


def main():
    ap = argparse.ArgumentParser(description="Extract BOQ concrete/rebar rows from a 人材机 workbook.")
    ap.add_argument("--input", required=True)
    ap.add_argument("--sheet", default="")
    ap.add_argument("--header-row", type=int, default=2)
    ap.add_argument("--building", required=True)
    ap.add_argument("--kind", choices=["concrete", "rebar"], required=True)
    ap.add_argument("--output", required=True)
    args = ap.parse_args()

    wb = load_workbook(args.input, data_only=True, read_only=True)
    ws = wb[args.sheet] if args.sheet else wb.worksheets[0]
    headers = {}
    for c in range(1, ws.max_column + 1):
        h = ws.cell(row=args.header_row, column=c).value
        if h:
            headers[str(h).strip()] = c
    missing = [k for k, v in COL.items() if v not in headers]
    if missing:
        raise SystemExit(f"缺少表头列: {missing}；当前表头: {list(headers.keys())}")
    out_rows = []
    skipped = []
    for r in range(args.header_row + 1, ws.max_row + 1):
        name = str(ws.cell(row=r, column=headers[COL["name"]]).value or "").strip()
        spec = str(ws.cell(row=r, column=headers[COL["spec"]]).value or "").strip()
        unit = str(ws.cell(row=r, column=headers[COL["unit"]]).value or "").strip().lower()
        qty = num(ws.cell(row=r, column=headers[COL["qty"]]).value)
        price = num(ws.cell(row=r, column=headers[COL["price"]]).value)
        code = str(ws.cell(row=r, column=headers[COL["code"]]).value or "").strip()
        if qty == 0:
            continue
        if args.kind == "concrete":
            if "混凝土" not in name or any(k in name for k in ["砌块", "砖", "抹平机"]):
                continue
            if not any(u in unit for u in ["m3", "m³", "立方米"]):
                continue
            grade = concrete_grade(name, spec)
            if not grade:
                skipped.append((r, name, spec))
                continue
            out_rows.append([args.building, grade, f"{qty:.4f}", f"{price:.2f}", f"{code} / 行{r}", f"{name} {spec}".strip()])
        else:
            if not any(k in name or k in spec for k in ["钢筋", "螺纹钢", "圆钢", "盘条", "高线"]):
                continue
            if any(k in name for k in ["镀锌", "钢丝", "钢丝绳", "钢丝刷", "机械", "调直", "切断", "弯曲", "套筒", "篦子", "吊杆", "棚"]):
                continue
            if unit not in ("kg", "t", "吨", "公斤"):
                continue
            group = rebar_group(name, spec)
            if not group:
                skipped.append((r, name, spec))
                continue
            qty_t = qty / 1000.0 if unit in ("kg", "公斤") else qty
            price_t = price * 1000.0 if unit in ("kg", "公斤") else price
            out_rows.append([args.building, group, f"{qty_t:.4f}", f"{price_t:.2f}", f"{code} / 行{r}", f"{name} {spec}".strip()])
    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    header = ["building", "grade", "quantity", "bid_price", "source", "note"] if args.kind == "concrete" else ["building", "group", "quantity_t", "bid_price", "source", "note"]
    with open(args.output, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(out_rows)
    print(f"OK: {args.output} — {len(out_rows)} rows")
    if args.kind == "concrete":
        from collections import defaultdict
        s = defaultdict(float)
        for row in out_rows:
            s[row[1]] += float(row[2])
        print("按强度合计:", ", ".join(f"{k} {v:.4f}" for k, v in sorted(s.items())))
    else:
        from collections import defaultdict
        s = defaultdict(float)
        for row in out_rows:
            s[row[1]] += float(row[2])
        print("按规格合计(t):", ", ".join(f"{k} {v:.4f}" for k, v in sorted(s.items())))
    if skipped:
        print(f"WARN: {len(skipped)} rows skipped (no grade/group):")
        for r, n, sp in skipped[:10]:
            print(f"  行{r}: {n} | {sp}")


if __name__ == "__main__":
    main()
