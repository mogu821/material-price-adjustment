#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Parse a concrete pour ledger (Excel) into the standard pours.csv format.

This is a helper / starting point for ledgers with columns like:
序号 / 物资名称 / 型号规格 / 施工部位 / 计量单位 / 浇筑方式 / 数量 / 施工时间

It:
- parses single dates, cross-day ranges, Excel serial dates, and common typos;
- infers building from 施工部位 (餐厅/宿舍);
- marks temporary works (临时/临建/场地硬化/洗车台/塔吊/施工电梯/钢筋场地...);
- splits mixed "餐厅、宿舍" rows 50/50 (marked for review);
- writes date_start,date_end,month,building,grade_raw,grade_mapped,volume,is_temp,note.

Example:
    python scripts/parse_pours.py \
        --input "混凝土对账单.xlsx" --sheet "混凝土——封顶前明细" --header-row 4 \
        --output data/pours.csv
"""
from __future__ import annotations
import argparse, csv, os, re, sys
from datetime import date, datetime, timedelta
from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass

COL = {
    "date": "施工时间",
    "grade": "型号规格",
    "part": "施工部位",
    "volume": "数量",
    "method": "浇筑方式",
    "name": "物资名称",
}

TEMP_KEYWORDS = ["临时", "临建", "场地硬化", "路面硬化", "道路硬化", "洗车台", "塔吊", "施工电梯", "钢筋场地", "钢筋后台", "钢筋棚", "临建宿舍门口"]


def num(x):
    if x is None:
        return 0.0
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x).replace(",", "").strip()
    try:
        return float(s) if s else 0.0
    except ValueError:
        return 0.0


def to_date(x):
    """Return (start_date, end_date, month, note) or None."""
    note = ""
    if isinstance(x, datetime):
        d = x.date(); return d, d, d.strftime("%Y-%m"), note
    if isinstance(x, date):
        return x, x, x.strftime("%Y-%m"), note
    if isinstance(x, (int, float)):
        try:
            d = from_excel(x).date(); return d, d, d.strftime("%Y-%m"), note
        except Exception:
            return None
    s = str(x).strip().replace("年", ".").replace("月", ".").replace("日", "")
    s = s.replace("/", ".")
    s = re.sub(r"(\d{4})-(\d{1,2})-(\d{1,2})", r"\1.\2.\3", s)
    s = re.sub(r"\s+", " ", s)
    s = s.replace("～", "~").replace("—", "-").replace("–", "-")
    # typo: 20268.19 -> 2026.8.19
    s = re.sub(r"^(\d{4})(\d)\.(\d{1,2})", r"\1.\2.\3", s)
    # date with time
    s = re.sub(r"\.(\d{1,2})\.(\d{1,2})\s+\d{1,2}:\d{2}(:\d{2})?$", r".\1.\2", s)

    def mk(y, m, d):
        return date(int(y), int(m), int(d))

    # two full dates separated by whitespace (e.g. 2026.6.5 2026.6.6)
    m = re.match(r"^(\d{4})\.(\d{1,2})\.(\d{1,2})\s+(\d{4})\.(\d{1,2})\.(\d{1,2})$", s)
    if m:
        ds = mk(m.group(1), m.group(2), m.group(3)); de = mk(m.group(4), m.group(5), m.group(6))
        return ds, de, ds.strftime("%Y-%m"), note
    # full date - full date
    m = re.match(r"^(\d{4})\.(\d{1,2})\.(\d{1,2})\s*(?:~|-)\s*(\d{4})\.(\d{1,2})\.(\d{1,2})$", s)
    if m:
        return mk(m.group(1), m.group(2), m.group(3)), mk(m.group(4), m.group(5), m.group(6)), f"{int(m.group(1)):04d}-{int(m.group(2)):02d}", note
    # start month/day - end month/day (same year)
    m = re.match(r"^(\d{4})\.(\d{1,2})\.(\d{1,2})\s*(?:~|-)\s*(\d{1,2})\.(\d{1,2})$", s)
    if m:
        ds = mk(m.group(1), m.group(2), m.group(3)); de = mk(m.group(1), m.group(4), m.group(5))
        return ds, de, ds.strftime("%Y-%m"), note
    # start date - end day (same month)
    m = re.match(r"^(\d{4})\.(\d{1,2})\.(\d{1,2})\s*(?:~|-)\s*(\d{1,2})$", s)
    if m:
        ds = mk(m.group(1), m.group(2), m.group(3)); de = mk(m.group(1), m.group(2), m.group(4))
        return ds, de, ds.strftime("%Y-%m"), note
    # single date
    m = re.match(r"^(\d{4})\.(\d{1,2})\.(\d{1,2})$", s)
    if m:
        d = mk(m.group(1), m.group(2), m.group(3))
        return d, d, d.strftime("%Y-%m"), note
    return None


def grade_info(raw: str):
    text = str(raw or "").upper()
    m = re.search(r"C(\d{2})(P\d+)?", text)
    if not m:
        return "", ""
    base = "C" + m.group(1) + (m.group(2) or "")
    raw_grade = base
    if "细石" in text:
        raw_grade += "细石"
    if "耐油" in text:
        raw_grade += "耐油"
    if "防冻" in text:
        raw_grade += "防冻"
    if "微膨胀" in text:
        raw_grade += "微膨胀"
    # mapped: base grade (strip fine/oil/freeze/expansion); project config can remap
    mapped = base
    return raw_grade, mapped


def main():
    ap = argparse.ArgumentParser(description="Parse a concrete pour ledger into pours.csv.")
    ap.add_argument("--input", required=True)
    ap.add_argument("--sheet", default="")
    ap.add_argument("--header-row", type=int, default=4)
    ap.add_argument("--output", required=True)
    ap.add_argument("--dining-name", default="餐厅楼")
    ap.add_argument("--dorm-name", default="宿舍楼")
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
    rows = []
    skipped = []
    for r in range(args.header_row + 1, ws.max_row + 1):
        vol = num(ws.cell(row=r, column=headers[COL["volume"]]).value)
        if vol == 0:
            continue
        dcell = ws.cell(row=r, column=headers[COL["date"]]).value
        parsed = to_date(dcell)
        if not parsed:
            skipped.append((r, dcell)); continue
        ds, de, month, dnote = parsed
        part = str(ws.cell(row=r, column=headers[COL["part"]]).value or "").strip()
        raw = str(ws.cell(row=r, column=headers[COL["grade"]]).value or "").strip()
        if not raw:
            raw = str(ws.cell(row=r, column=headers[COL["name"]]).value or "").strip()
        grade_raw, grade_mapped = grade_info(raw)
        if not grade_raw:
            skipped.append((r, raw)); continue
        is_temp = "Y" if any(k in part for k in TEMP_KEYWORDS) else "N"
        # building
        has_c = "餐厅" in part; has_d = "宿舍" in part
        if has_c and has_d:
            # mixed; split 50/50, mark for review
            for b in [args.dining_name, args.dorm_name]:
                rows.append([ds.isoformat(), de.isoformat(), month, b, grade_raw, grade_mapped, f"{vol/2:.3f}", is_temp, f"混合部位50/50拆分，请复核；{part}"])
            continue
        if has_c:
            b = args.dining_name
        elif has_d:
            b = args.dorm_name
        elif is_temp == "Y" or "临时" in part:
            b = "临时工程"
        else:
            b = "其他"
        rows.append([ds.isoformat(), de.isoformat(), month, b, grade_raw, grade_mapped, f"{vol:.3f}", is_temp, part])
    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    rows.sort(key=lambda x: (x[0], x[3], x[4]))
    with open(args.output, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["date_start", "date_end", "month", "building", "grade_raw", "grade_mapped", "volume", "is_temp", "note"])
        w.writerows(rows)
    total = sum(float(r[6]) for r in rows)
    temp = sum(float(r[6]) for r in rows if r[7] == "Y")
    print(f"OK: {args.output} — {len(rows)} rows; total {total:.3f} m³; temp {temp:.3f} m³")
    if skipped:
        print(f"WARN: {len(skipped)} rows skipped (date/grade parse):")
        for r, v in skipped[:10]:
            print(f"  行{r}: {v!r}")


if __name__ == "__main__":
    main()
