#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generic construction material price adjustment workbook builder.

Usage:
    python scripts/build_workbook.py --project examples/demo/project.json

Reads project.json + CSV data, computes concrete/rebar price adjustments
(per-building, per-pour-month), and writes an auditable Excel workbook.
"""
from __future__ import annotations
import argparse, csv, json, os, math, sys
try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, Reference
from openpyxl.worksheet.page import PageMargins

FONT = "微软雅黑"
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
C_TITLE = "1F3864"; C_HEAD = "2F5597"; C_SUB = "D9E2F3"; C_TOTAL = "FFF2CC"; C_NOTE = "F2F2F2"; C_ALT = "F7F9FC"; C_RED = "C00000"


def title(ws, text, ncols, row=1, size=16, height=30):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row, 1, text)
    c.font = Font(name=FONT, size=size, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=C_TITLE)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row].height = height


def note(ws, row, text, ncols, height=20, fill=None, bold=False, color="404040", align="left", size=9):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row, 1, text)
    c.font = Font(name=FONT, size=size, bold=bold, color=color)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    ws.row_dimensions[row].height = height


def section(ws, row, text, ncols):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row, 1, text)
    c.font = Font(name=FONT, size=11, bold=True, color="1F3864")
    c.fill = PatternFill("solid", fgColor=C_SUB)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 22


def header(ws, row, headers, height=30):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row, j, h)
        c.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=C_HEAD)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = height


def cell(ws, row, col, value, bold=False, fill=None, color="000000", align="center", wrap=False, numfmt=None, size=10):
    c = ws.cell(row, col, value)
    c.font = Font(name=FONT, size=size, bold=bold, color=color)
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    c.border = BORDER
    if numfmt:
        c.number_format = numfmt
    return c


def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def add_row(ws, row, vals, fill=None, bold=False, money=(), qty=(), price=(), pct=(), left=(), wrap=()):
    for j, v in enumerate(vals, 1):
        nf = "#,##0.00" if j in money or j in price else ("#,##0.0000" if j in qty else ("0.00%" if j in pct else None))
        c = "000000"
        if isinstance(v, (int, float)) and v < 0:
            c = C_RED
        al = "left" if j in left else "center"
        cell(ws, row, j, v, bold=bold, fill=fill, color=c, align=al, wrap=(j in wrap), numfmt=nf)


def setup_sheet(ws, landscape=True):
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins = PageMargins(left=0.3, right=0.3, top=0.4, bottom=0.4)


def read_csv(path):
    with open(path, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


# ---------------------------------------------------------------------------
# Config / data loading
# ---------------------------------------------------------------------------
def load_config(path):
    with open(path, encoding="utf-8-sig") as f:
        cfg = json.load(f)
    cfg["_project_dir"] = os.path.dirname(os.path.abspath(path))
    cfg.setdefault("region", "")
    cfg.setdefault("buildings", [])
    cfg.setdefault("risk_rate", 0.05)
    cfg.setdefault("vat_rate", 0.09)
    cfg.setdefault("concrete", {})
    cfg.setdefault("steel", {})
    cfg.setdefault("baseline", {"mode": "bill"})
    cfg.setdefault("steel_fallback", {})
    cfg.setdefault("fallback", {})
    cfg.setdefault("expected", {})
    cfg.setdefault("data_dir", "data")
    cfg.setdefault("contract_file", "contract.md")
    cfg.setdefault("assumptions_file", "assumptions.md")
    cfg.setdefault("output", "output/材料调价表.xlsx")
    cfg.setdefault("prepared_date", "")
    cfg.setdefault("prepared_by", "")
    return cfg


def load_data(cfg):
    ddir = os.path.join(cfg["_project_dir"], cfg["data_dir"])
    data = {}
    data["boq_concrete"] = read_csv(os.path.join(ddir, "boq_concrete.csv"))
    data["boq_rebar"] = read_csv(os.path.join(ddir, "boq_rebar.csv"))
    data["pours"] = read_csv(os.path.join(ddir, "pours.csv"))
    data["concrete_prices"] = read_csv(os.path.join(ddir, "concrete_prices.csv"))
    data["steel_prices"] = read_csv(os.path.join(ddir, "steel_prices.csv"))
    return data


# ---------------------------------------------------------------------------
# Computation
# ---------------------------------------------------------------------------
def fnum(x, default=0.0):
    try:
        if x is None or str(x).strip() == "":
            return default
        return float(str(x).replace(",", "").strip())
    except Exception:
        raise ValueError(f"无法解析数值: {x!r}")


def compute(cfg, data):
    risk = float(cfg["risk_rate"])
    mode = cfg["baseline"].get("mode", "bill")
    region = cfg.get("region", "")
    # --- BOQ concrete ---
    conc_boq = defaultdict(dict)
    for row in data["boq_concrete"]:
        b = row["building"].strip(); g = row["grade"].strip()
        q = fnum(row["quantity"]); p = fnum(row["bid_price"])
        if g in conc_boq[b]:
            if abs(conc_boq[b][g]["bid"] - p) > 0.01:
                raise ValueError(f"同一楼栋/强度存在不同清单价: {b} {g} {conc_boq[b][g]['bid']} vs {p}；请拆分子类或合并")
            conc_boq[b][g]["qty"] += q
        else:
            conc_boq[b][g] = {"qty": q, "bid": p, "source": row.get("source", ""), "note": row.get("note", "")}
    # --- BOQ rebar ---
    reb_boq = defaultdict(dict)
    for row in data["boq_rebar"]:
        b = row["building"].strip(); g = row["group"].strip()
        q = fnum(row["quantity_t"]); p = fnum(row["bid_price"])
        if g in reb_boq[b]:
            if abs(reb_boq[b][g]["bid"] - p) > 0.01:
                raise ValueError(f"同一楼栋/规格存在不同清单价: {b} {g} {reb_boq[b][g]['bid']} vs {p}")
            reb_boq[b][g]["qty"] += q
        else:
            reb_boq[b][g] = {"qty": q, "bid": p, "source": row.get("source", ""), "note": row.get("note", "")}
    # --- buildings ---
    buildings = cfg.get("buildings") or sorted(set(list(conc_boq.keys()) + list(reb_boq.keys())))
    # --- pours ---
    month_weights = defaultdict(lambda: defaultdict(float))
    bld_month_weights = defaultdict(lambda: defaultdict(float))
    non_temp = []; temp = []
    for row in data["pours"]:
        is_temp = str(row.get("is_temp", "")).strip().upper() in ("Y", "YES", "TRUE", "1")
        b = row["building"].strip()
        g = (row.get("grade_mapped", "") or row.get("grade_raw", "")).strip()
        m = (row.get("month", "") or row.get("date_start", "")[:7]).strip()
        vol = fnum(row.get("volume", 0))
        rec = dict(row); rec["_month"] = m; rec["_grade"] = g
        if is_temp:
            temp.append(rec)
            continue
        non_temp.append(rec)
        if vol:
            month_weights[(b, g)][m] += vol
            bld_month_weights[b][m] += vol
    # --- prices ---
    cprice = {}
    for row in data["concrete_prices"]:
        cprice[(row["month"].strip(), row["grade"].strip())] = {
            "incl": fnum(row["price_incl"]), "ex": fnum(row["price_ex"]),
            "tax": fnum(row.get("tax_rate", 0)), "source": row.get("source", ""),
        }
    steel_price = {}
    issue_period = {}
    for row in data["steel_prices"]:
        issue = row["issue"].strip(); g = row["group"].strip()
        steel_price[(issue, g)] = {
            "incl": fnum(row["price_incl"]), "ex": fnum(row["price_ex"]),
            "source": row.get("source", ""),
        }
        issue_period[issue] = (row["month_start"].strip(), row["month_end"].strip())
    # --- baseline mode / labels ---
    bill_mode = (mode == "bill")
    base_conc_month = cfg["baseline"].get("concrete_info_month", "")
    base_steel_issue = cfg["baseline"].get("steel_info_issue", "")

    def conc_period(m):
        y, mm = m.split("-")
        return f"{y}年{int(mm)}月{region}商品混凝土信息价"

    def baseline_conc_label():
        if bill_mode:
            return "基准价（除税）＝清单价"
        y, mm = base_conc_month.split("-")
        return f"基准价（除税）＝{y}年{int(mm)}月{region}商品混凝土信息价"

    def baseline_steel_label():
        if bill_mode:
            return "基准价（除税）＝清单价"
        return f"基准价（除税）＝{region}{base_steel_issue}信息价"

    # --- concrete allocation ---
    wmap = cfg["concrete"].get("weights", {})
    pmap = cfg["concrete"].get("price_grade", {})
    conc_details = []
    alloc_b_m = defaultdict(lambda: defaultdict(float))
    for b in buildings:
        for g, boq in conc_boq.get(b, {}).items():
            wg = wmap.get(g, g); pg = pmap.get(g, g)
            w = dict(month_weights.get((b, wg), {}))
            fallback_used = None
            if not w or sum(w.values()) <= 0:
                fb = cfg.get("fallback", {}).get(b, {}).get(g)
                if fb:
                    w = {fb: 1.0}; fallback_used = fb
                else:
                    w = dict(bld_month_weights.get(b, {}))
                if not w or sum(w.values()) <= 0:
                    raise ValueError(f"楼栋 {b} 强度 {g} 无实际浇筑权重，且未配置 fallback")
            W = sum(w.values())
            bid = boq["bid"]
            if bill_mode:
                base = bid
            else:
                if (base_conc_month, pg) not in cprice:
                    raise ValueError(f"缺少基准期混凝土价格: {base_conc_month} {pg}")
                base = cprice[(base_conc_month, pg)]["ex"]
            up = max(bid, base) * (1 + risk); down = min(bid, base) * (1 - risk)
            for m in sorted(w):
                if w[m] <= 0:
                    continue
                q = boq["qty"] * w[m] / W
                if (m, pg) not in cprice:
                    raise ValueError(f"缺少混凝土信息价: {m} {pg}（强度 {g} 需要 {pg}）")
                cur = cprice[(m, pg)]["ex"]
                adj = cur - up if cur > up else (cur - down if cur < down else 0.0)
                note_txt = f"无实际{g}浇筑记录，按{fallback_used}整笔归集" if fallback_used else ""
                conc_details.append(dict(building=b, grade=g, month=m, qty=q, bid=bid, base=base,
                                         cur=cur, adj=adj, amount=q * adj, weight=w[m],
                                         period=conc_period(m), note=note_txt, price_grade=pg))
                alloc_b_m[b][m] += q
    # --- rebar allocation ---
    steel_fallback = cfg.get("steel_fallback", {})
    smap = cfg["steel"].get("price_group", {})

    def find_issue(m):
        for issue, (ms, me) in issue_period.items():
            if ms <= m <= me:
                return issue, False
        if m in steel_fallback:
            return steel_fallback[m], True
        return None, False

    reb_details = []
    reb_spec = defaultdict(list)
    for b in buildings:
        reb_total = sum(x["qty"] for x in reb_boq.get(b, {}).values())
        conc_total = sum(x["qty"] for x in conc_boq.get(b, {}).values())
        if conc_total <= 0:
            raise ValueError(f"楼栋 {b} 混凝土清单量为0，无法分摊钢筋")
        month_qty = defaultdict(float)
        for m, q in alloc_b_m.get(b, {}).items():
            month_qty[m] += q
        # group-level summary
        group_rows = []
        for g, boq in reb_boq.get(b, {}).items():
            pg = smap.get(g, g)
            bid = boq["bid"]
            if bill_mode:
                base = bid
            else:
                if (base_steel_issue, pg) not in steel_price:
                    raise ValueError(f"缺少基准期钢材价格: {base_steel_issue} {pg}")
                base = steel_price[(base_steel_issue, pg)]["ex"]
            up = max(bid, base) * (1 + risk); down = min(bid, base) * (1 - risk)
            qty = 0.0; amount = 0.0; cur_w = 0.0; base_w = 0.0
            for m in sorted(month_qty):
                share = month_qty[m] / conc_total
                q = boq["qty"] * share
                issue, is_fb = find_issue(m)
                if issue is None:
                    raise ValueError(f"缺少钢材信息价：{m} 无对应期次；请补充 steel_prices.csv 或 steel_fallback")
                if (issue, pg) not in steel_price:
                    raise ValueError(f"缺少钢材规格价格: {issue} {pg}")
                cur = steel_price[(issue, pg)]["ex"]
                adj = cur - up if cur > up else (cur - down if cur < down else 0.0)
                qty += q; amount += q * adj; cur_w += q * cur; base_w += q * base
            group_rows.append(dict(group=g, qty=qty, bid=bid, base=base,
                                   cur=cur_w / qty if qty else 0,
                                   adj=amount / qty if qty else 0, amount=amount, price_group=pg))
        reb_spec[b] = group_rows
        # monthly building-level
        for m in sorted(month_qty):
            share = month_qty[m] / conc_total
            q_total = reb_total * share
            issue, is_fb = find_issue(m)
            if issue is None:
                raise ValueError(f"缺少钢材信息价：{m} 无对应期次")
            cur_sum = base_sum = adj_sum = amount_sum = 0.0
            for g, boq in reb_boq.get(b, {}).items():
                pg = smap.get(g, g)
                if (issue, pg) not in steel_price:
                    raise ValueError(f"缺少钢材规格价格: {issue} {pg}")
                cur = steel_price[(issue, pg)]["ex"]
                if bill_mode:
                    base = boq["bid"]
                else:
                    if (base_steel_issue, pg) not in steel_price:
                        raise ValueError(f"缺少基准期钢材价格: {base_steel_issue} {pg}")
                    base = steel_price[(base_steel_issue, pg)]["ex"]
                up = max(boq["bid"], base) * (1 + risk); down = min(boq["bid"], base) * (1 - risk)
                adj = cur - up if cur > up else (cur - down if cur < down else 0.0)
                qg = boq["qty"] * share
                cur_sum += qg * cur; base_sum += qg * base; adj_sum += qg * adj; amount_sum += qg * adj
            ms, me = issue_period.get(issue, ("", ""))
            label = f"{issue}（{ms}—{me}）" if not is_fb else f"{issue}（{ms}—{me}；{m}无对应期次，暂代）"
            reb_details.append(dict(building=b, month=m, issue=issue, issue_label=label,
                                    qty=q_total, bid=0.0,
                                    base=base_sum / q_total if q_total else 0,
                                    cur=cur_sum / q_total if q_total else 0,
                                    adj=amount_sum / q_total if q_total else 0,
                                    amount=amount_sum, fallback=is_fb))
    # fixed bid for rebar monthly detail
    for d in reb_details:
        b = d["building"]
        total = sum(boq["qty"] for boq in reb_boq.get(b, {}).values())
        d["bid"] = sum(boq["qty"] * boq["bid"] for boq in reb_boq.get(b, {}).values()) / total if total else 0
    # --- summary ---
    summary = []
    for b in buildings:
        cds = [d for d in conc_details if d["building"] == b]
        cq = sum(d["qty"] for d in cds)
        cl = sum(d["qty"] * d["bid"] for d in cds)
        ca = sum(d["amount"] for d in cds)
        rq = sum(x["qty"] for x in reb_boq.get(b, {}).values())
        rl = sum(x["qty"] * x["bid"] for x in reb_boq.get(b, {}).values())
        ra = sum(x["amount"] for x in reb_spec.get(b, []))
        summary.append(dict(building=b, cq=cq, cl=cl, ca=ca, rq=rq, rl=rl, ra=ra))
    tot = dict(cq=sum(x["cq"] for x in summary), cl=sum(x["cl"] for x in summary), ca=sum(x["ca"] for x in summary),
               rq=sum(x["rq"] for x in summary), rl=sum(x["rl"] for x in summary), ra=sum(x["ra"] for x in summary))
    reb_bids = {}
    for b in buildings:
        for g, v in reb_boq.get(b, {}).items():
            reb_bids[g] = v["bid"]
    reb_base_text = "、".join(f"{g} {v:.2f}" for g, v in reb_bids.items())
    return dict(buildings=buildings, conc_boq=conc_boq, reb_boq=reb_boq, conc_details=conc_details,
                reb_details=reb_details, reb_spec=reb_spec, summary=summary, tot=tot,
                alloc_b_m=alloc_b_m, month_weights=month_weights, bld_month_weights=bld_month_weights,
                non_temp=non_temp, temp=temp, cprice=cprice, steel_price=steel_price,
                issue_period=issue_period, bill_mode=bill_mode,
                baseline_conc_label=baseline_conc_label(), baseline_steel_label=baseline_steel_label(),
                base_conc_month=base_conc_month, base_steel_issue=base_steel_issue,
                conc_period=conc_period, find_issue=find_issue, reb_base_text=reb_base_text)


# ---------------------------------------------------------------------------
# Workbook helpers / sheets
# ---------------------------------------------------------------------------
def conc_boq_first(res):
    out = {}
    for b in res["buildings"]:
        for g, boq in res["conc_boq"].get(b, {}).items():
            out[g] = boq
    return out


def build_workbook(cfg, data, res):
    wb = Workbook()
    ws0 = wb.active; ws0.title = "封面与说明"; setup_sheet(ws0, landscape=False); ws0.sheet_properties.tabColor = C_TITLE
    widths(ws0, [3, 20, 14, 8, 18, 18, 18, 18])
    project = cfg.get("project_name", "项目")
    baseline_line = res["baseline_conc_label"] if res["bill_mode"] else f"混凝土{res['baseline_conc_label']}；钢筋{res['baseline_steel_label']}"
    title(ws0, project, 8, 1, size=20, height=38)
    ws0.merge_cells("A2:H2"); c = ws0.cell(2, 1, "混凝土及钢筋材料调价表"); c.font = Font(name=FONT, size=16, bold=True, color="1F3864"); c.alignment = Alignment(horizontal="center", vertical="center")
    ws0.merge_cells("A3:H3"); c = ws0.cell(3, 1, f"{baseline_line}                         编制日期：{cfg.get('prepared_date','')}"); c.font = Font(name=FONT, size=11, bold=True, color="C00000"); c.alignment = Alignment(horizontal="center", vertical="center")
    section(ws0, 5, "一、调价规则", 8)
    lines = [
        f"1. 合同价格形式：固定综合单价合同；签约合同价 {cfg.get('contract_price',0):,.2f} 元。" if cfg.get('contract_price') else "1. 合同价格形式：固定综合单价合同。",
        "2. 调价条款：专用合同条款11.1约定“市场价格波动允许调整”，采用第2种方式（造价信息调整）；本次按合同可调材料计算商品混凝土和钢筋。",
        f"3. 基准价：本表按 {baseline_line} 计算。",
        f"4. 风险幅度：材料单价涨跌幅超过±{cfg['risk_rate']*100:.2f}%的部分据实调整；调价公式见“口径与假设”。",
        "5. 价格口径：清单价为除税价；信息价为含税价，按税率换算除税价；调价金额为除税金额，仅计材料价差，未计管理费、利润；增值税9%单列。",
        "6. 当期信息价：按浇筑月份逐月取用，混凝土取当月信息价，钢材取对应期次；各月采用期次见“月度信息价采用表”及明细表。",
        f"7. 数量：混凝土按合同清单人材机数量 {res['tot']['cq']:,.4f}m³；钢筋按合同清单人材机数量 {res['tot']['rq']:,.4f}t；临时工程不参与调价。",
        "8. 提示：本表为测算，不替代合同双方确认、计量支付、审计及税务处理。",
    ]
    r = 6
    for t in lines:
        note(ws0, r, t, 8, height=32, align="left", size=9.5); r += 1
    section(ws0, 17, "二、调价结果（金额单位：元；负数为调减）", 8)
    header(ws0, 18, ["项目", "清单数量", "单位", "清单金额(除税)", "调价金额(除税)", "增值税9%", "含税调价合计", "调价占清单金额"])
    rows_core = [
        ["商品混凝土", res["tot"]["cq"], "m³", res["tot"]["cl"], res["tot"]["ca"], res["tot"]["ca"] * cfg["vat_rate"], res["tot"]["ca"] * (1 + cfg["vat_rate"]), res["tot"]["ca"] / res["tot"]["cl"] if res["tot"]["cl"] else 0],
        ["钢筋", res["tot"]["rq"], "t", res["tot"]["rl"], res["tot"]["ra"], res["tot"]["ra"] * cfg["vat_rate"], res["tot"]["ra"] * (1 + cfg["vat_rate"]), res["tot"]["ra"] / res["tot"]["rl"] if res["tot"]["rl"] else 0],
        ["合计", None, None, res["tot"]["cl"] + res["tot"]["rl"], res["tot"]["ca"] + res["tot"]["ra"], (res["tot"]["ca"] + res["tot"]["ra"]) * cfg["vat_rate"], (res["tot"]["ca"] + res["tot"]["ra"]) * (1 + cfg["vat_rate"]), (res["tot"]["ca"] + res["tot"]["ra"]) / (res["tot"]["cl"] + res["tot"]["rl"]) if (res["tot"]["cl"] + res["tot"]["rl"]) else 0],
    ]
    r = 19
    for i, vals in enumerate(rows_core):
        fill = C_TOTAL if i == 2 else (C_ALT if i % 2 == 0 else None)
        for j, v in enumerate(vals, 1):
            nf = "#,##0.0000" if j == 2 else ("#,##0.00" if j in (4, 5, 6, 7) else ("0.00%" if j == 8 else None))
            color = C_RED if isinstance(v, (int, float)) and v < 0 else "000000"
            cell(ws0, r, j, v, bold=(i == 2), fill=fill, color=color, align="left" if j == 1 else "center", numfmt=nf)
        r += 1
    note(ws0, 22, "注：调价金额＝清单量×调价单价；含税调价＝除税调价×1.09。基准价的具体数值见“合同条款与依据”或明细表。", 8, height=26, fill=C_NOTE, size=8.5)
    section(ws0, 24, "三、编制说明", 8)
    cover_notes = cfg.get("cover_notes", [])
    if not cover_notes:
        cover_notes = [
            "1. 信息价按浇筑月份取用：混凝土取当月信息价，钢材取对应期次；未获取的期次已在表中标注。",
            "2. 临时工程（临时道路、场地硬化、洗车台、钢筋场地、塔吊/施工电梯基础、临建等）已剔除，不参与调价。",
            "3. 税率变化：如混凝土含税价由3%改为13%，须用除税价比较，避免将税率变化误判为涨价。",
            "4. 本表为材料调价测算，不替代合同确认、计量支付、审计及税务处理。",
        ]
    r = 25
    for t in cover_notes:
        note(ws0, r, t, 8, height=32, align="left", size=9.5); r += 1
    section(ws0, r + 1, "四、主要数据来源", 8); r += 2
    sources = cfg.get("sources", ["项目合同、已标价工程量清单、分楼人材机表、浇筑对账单、对应期信息价。"])
    for i, t in enumerate(sources, 1):
        note(ws0, r, f"{i}. {t}", 8, height=24, align="left", size=9.5); r += 1
    note(ws0, r + 1, f"编制：{cfg.get('prepared_by','')}    复核：________    审核：________", 8, height=26, align="center", size=10, bold=True)

    # ---------------- 调价汇总 ----------------
    ws1 = wb.create_sheet("调价汇总"); setup_sheet(ws1); ws1.sheet_properties.tabColor = C_HEAD
    widths(ws1, [6, 14, 10, 14, 8, 18, 18, 15, 18, 16])
    title(ws1, f"调价汇总（{baseline_line}）", 10, 1)
    note(ws1, 2, "金额单位：元；除税口径；负数为调减。基准价见标题；风险幅度±5%；当期信息价按浇筑月份逐月取用。", 10, height=24, fill=C_NOTE, size=9)
    section(ws1, 4, "一、调价汇总", 10)
    if res["bill_mode"]:
        bvals = "、".join(f"{g} {v['bid']:.2f}" for g, v in sorted(conc_boq_first(res).items()))
        base_note = f"基准价（除税）＝清单价：商品混凝土 {bvals} 元/m³；钢筋 {res['reb_base_text']}。"
    else:
        base_note = f"{res['baseline_conc_label']}；{res['baseline_steel_label']}。具体数值见“信息价”表。"
    note(ws1, 5, base_note, 10, height=34, fill=C_NOTE, size=8.5)
    header(ws1, 6, ["序号", "材料", "楼栋", "清单数量", "单位", "清单金额(除税)", "调价金额(除税)", "增值税9%", "含税调价合计", "调价占清单金额"])
    r = 7; seq = 0
    for s in res["summary"]:
        seq += 1
        vals = [seq, "商品混凝土", s["building"], s["cq"], "m³", s["cl"], s["ca"], s["ca"] * cfg["vat_rate"], s["ca"] * (1 + cfg["vat_rate"]), s["ca"] / s["cl"] if s["cl"] else 0]
        add_row(ws1, r, vals, fill=(C_ALT if r % 2 == 0 else None), money=(6, 7, 8, 9), qty=(4,), pct=(10,), left=(2, 3)); r += 1
    vals = ["", "商品混凝土小计", "", res["tot"]["cq"], "m³", res["tot"]["cl"], res["tot"]["ca"], res["tot"]["ca"] * cfg["vat_rate"], res["tot"]["ca"] * (1 + cfg["vat_rate"]), res["tot"]["ca"] / res["tot"]["cl"] if res["tot"]["cl"] else 0]
    add_row(ws1, r, vals, fill=C_SUB, bold=True, money=(6, 7, 8, 9), qty=(4,), pct=(10,), left=(2, 3)); r += 1
    seq = 0
    for s in res["summary"]:
        seq += 1
        vals = [seq, "钢筋", s["building"], s["rq"], "t", s["rl"], s["ra"], s["ra"] * cfg["vat_rate"], s["ra"] * (1 + cfg["vat_rate"]), s["ra"] / s["rl"] if s["rl"] else 0]
        add_row(ws1, r, vals, fill=(C_ALT if r % 2 == 0 else None), money=(6, 7, 8, 9), qty=(4,), pct=(10,), left=(2, 3)); r += 1
    vals = ["", "钢筋小计", "", res["tot"]["rq"], "t", res["tot"]["rl"], res["tot"]["ra"], res["tot"]["ra"] * cfg["vat_rate"], res["tot"]["ra"] * (1 + cfg["vat_rate"]), res["tot"]["ra"] / res["tot"]["rl"] if res["tot"]["rl"] else 0]
    add_row(ws1, r, vals, fill=C_SUB, bold=True, money=(6, 7, 8, 9), qty=(4,), pct=(10,), left=(2, 3)); r += 1
    tot_a = res["tot"]["ca"] + res["tot"]["ra"]; tot_l = res["tot"]["cl"] + res["tot"]["rl"]
    vals = ["", "合计", "", None, "", tot_l, tot_a, tot_a * cfg["vat_rate"], tot_a * (1 + cfg["vat_rate"]), tot_a / tot_l if tot_l else 0]
    add_row(ws1, r, vals, fill=C_TOTAL, bold=True, money=(6, 7, 8, 9), qty=(4,), pct=(10,), left=(2, 3)); r += 1
    note(ws1, r + 1, "注：调价金额＝清单量×调价单价；分项四舍五入至0.01元，合计与分项之和可能相差0.01元。", 10, height=24, fill=C_NOTE, size=9)

    start = r + 3
    section(ws1, start, "二、分月调价", 10)
    header(ws1, start + 1, ["月份", "混凝土调价(除税)", "钢筋调价(除税)", "合计(除税)", "增值税9%", "含税合计", "采用混凝土信息价期次", "采用钢材信息价期次", "备注"])
    months = sorted(set([d["month"] for d in res["conc_details"]] + [d["month"] for d in res["reb_details"]]))
    rr = start + 2
    for m in months:
        c = sum(d["amount"] for d in res["conc_details"] if d["month"] == m)
        s = sum(d["amount"] for d in res["reb_details"] if d["month"] == m)
        cperiod = res["conc_period"](m)
        sissue = next((d["issue_label"] for d in res["reb_details"] if d["month"] == m), "")
        vals = [m, c, s, c + s, (c + s) * cfg["vat_rate"], (c + s) * (1 + cfg["vat_rate"]), cperiod, sissue, ""]
        for j, v in enumerate(vals, 1):
            nf = "#,##0.00" if j in (2, 3, 4, 5, 6) else None
            color = C_RED if isinstance(v, (int, float)) and v < 0 else "000000"
            cell(ws1, rr, j, v, color=color, align="left" if j in (1, 7, 8, 9) else "center", numfmt=nf, wrap=(j in (7, 8)))
        ws1.row_dimensions[rr].height = 24; rr += 1
    c_tot = sum(d["amount"] for d in res["conc_details"]); s_tot = sum(d["amount"] for d in res["reb_details"])
    vals = ["合计", c_tot, s_tot, c_tot + s_tot, (c_tot + s_tot) * cfg["vat_rate"], (c_tot + s_tot) * (1 + cfg["vat_rate"]), "", "", ""]
    for j, v in enumerate(vals, 1):
        nf = "#,##0.00" if j in (2, 3, 4, 5, 6) else None
        color = C_RED if isinstance(v, (int, float)) and v < 0 else "000000"
        cell(ws1, rr, j, v, bold=True, fill=C_TOTAL, color=color, align="left" if j in (1, 7, 8, 9) else "center", numfmt=nf)
    note(ws1, rr + 1, "注：无实体浇筑的月份不列示；各月采用期次见G、H列。混凝土取当月信息价，钢材取对应期次。", 10, height=30, fill=C_NOTE, size=9)

    # ---------------- 月度信息价采用表 ----------------
    ws2 = wb.create_sheet("月度信息价采用表"); setup_sheet(ws2); ws2.sheet_properties.tabColor = "FFC000"
    widths(ws2, [6, 11, 34, 9, 9, 9, 9, 9, 9, 9, 12, 12, 12, 12, 12, 36])
    title(ws2, "月度信息价采用表（按混凝土使用/浇筑月份逐月取价）", 16, 1)
    note(ws2, 2, "混凝土按浇筑月份采用当月信息价；钢材按浇筑月份采用对应期次。基准价见封面；当期信息价不是一期价。", 16, height=28, fill=C_NOTE, size=9)
    section(ws2, 3, "一、商品混凝土：按浇筑月份采用当月信息价（除税，元/m³）", 16)
    grades = sorted({g for b in res["buildings"] for g in res["conc_boq"].get(b, {})})
    hdr = ["序号", "浇筑月份", "采用信息价期次"] + grades + ["实际浇筑合计(m³)", "清单分摊合计(m³)", "备注"]
    header(ws2, 4, hdr)
    r = 5
    for i, m in enumerate(months, 1):
        vals = [i, m, res["conc_period"](m)]
        for g in grades:
            key = (m, g); vals.append(res["cprice"][key]["ex"] if key in res["cprice"] else None)
        act = sum(res["bld_month_weights"].get(b, {}).get(m, 0) for b in res["buildings"])
        alloc = sum(res["alloc_b_m"].get(b, {}).get(m, 0) for b in res["buildings"])
        vals += [act, alloc, ""]
        for j, v in enumerate(vals, 1):
            nf = "#,##0.00" if 4 <= j <= 3 + len(grades) else ("#,##0.0000" if j in (4 + len(grades), 5 + len(grades)) else None)
            cell(ws2, r, j, v, align="left" if j in (2, 3, len(vals)) else "center", numfmt=nf, fill=(C_ALT if i % 2 == 0 else None), wrap=(j == 3))
        ws2.row_dimensions[r].height = 22; r += 1
    note(ws2, r, "注：表中仅列示有实体浇筑的月份；价格按浇筑月份对应期次取用。", 16, height=24, fill=C_NOTE, size=8.5)
    r += 2
    section(ws2, r, "二、钢筋：按浇筑月份采用对应期次（除税，元/t）", 16); r += 1
    sgroups = cfg["steel"].get("groups", [])
    hdr2 = ["序号", "浇筑月份", "采用钢材信息价期次"] + sgroups + ["分摊钢筋合计(t)", "备注"]
    header(ws2, r, hdr2); r += 1
    for i, m in enumerate(months, 1):
        issue, is_fb = res["find_issue"](m)
        ms, me = res["issue_period"].get(issue, ("", ""))
        label = f"{issue}（{ms}—{me}）" if not is_fb else f"{issue}（{ms}—{me}；{m}无对应期次，暂代）"
        vals = [i, m, label]
        for g in sgroups:
            key = (issue, g); vals.append(res["steel_price"][key]["ex"] if key in res["steel_price"] else None)
        rq = sum(d["qty"] for d in res["reb_details"] if d["month"] == m)
        vals += [rq, ""]
        for j, v in enumerate(vals, 1):
            nf = "#,##0.00" if 4 <= j <= 3 + len(sgroups) else ("#,##0.0000" if j == 4 + len(sgroups) else None)
            cell(ws2, r, j, v, align="left" if j in (2, 3, len(vals)) else "center", numfmt=nf, fill=(C_ALT if i % 2 == 0 else None), wrap=(j == 3))
        ws2.row_dimensions[r].height = 24; r += 1
    note(ws2, r, "注：钢材期次以数据源为准；未获取的期次留空/暂代并在备注中说明；不要用含税价直接比较。", 16, height=24, fill=C_NOTE, size=8.5)

    # ---------------- 混凝土/钢筋明细 ----------------
    for b in res["buildings"]:
        ws = wb.create_sheet(f"混凝土调价-{b}"); setup_sheet(ws); ws.sheet_properties.tabColor = "8EA9DB"
        widths(ws, [6, 11, 11, 13, 14, 15, 11, 13, 15, 13, 34, 38])
        title(ws, f"商品混凝土材料调价表 — {b}", 12, 1)
        note(ws, 2, f"金额单位：元；除税口径；负数为调减。{baseline_line}；风险幅度±{cfg['risk_rate']*100:.0f}%；当期信息价按浇筑月份取用。", 12, height=30, fill=C_NOTE, size=9)
        header(ws, 3, ["序号", "浇筑月份", "强度等级/子类", "分配清单量(m³)", ("清单价（基准价，元/m³，除税）" if res["bill_mode"] else "基准价（元/m³，除税）"), "当期信息价（元/m³，除税）", "较基准价涨跌幅", "调价单价（元/m³）", "调价金额（元，除税）", "实际浇筑权重(m³)", "采用信息价期次", "备注"])
        ds = [d for d in res["conc_details"] if d["building"] == b]
        grades_b = sorted({d["grade"] for d in ds}, key=lambda x: (len(x), x))
        r = 4; seq = 0
        for g in grades_b:
            dg = sorted([d for d in ds if d["grade"] == g], key=lambda x: x["month"])
            for d in dg:
                seq += 1
                base_val = d["bid"] if res["bill_mode"] else d["base"]
                vals = [seq, d["month"], g, d["qty"], base_val, d["cur"], (d["cur"] - d["base"]) / d["base"] if d["base"] else 0, d["adj"], d["amount"], d["weight"], d["period"], d["note"]]
                add_row(ws, r, vals, fill=(C_ALT if seq % 2 == 0 else None), money=(9,), qty=(4, 10), price=(5, 6, 8), pct=(7,), left=(11, 12), wrap=(11, 12))
                ws.row_dimensions[r].height = 22; r += 1
            q = sum(d["qty"] for d in dg); amt = sum(d["amount"] for d in dg)
            bid = sum(d["qty"] * d["bid"] for d in dg) / q; base_w = bid if res["bill_mode"] else sum(d["qty"] * d["base"] for d in dg) / q; cur = sum(d["qty"] * d["cur"] for d in dg) / q; w = sum(d["weight"] for d in dg)
            vals = ["", "", f"小计-{g}", q, base_w, cur, (cur - base_w) / base_w if base_w else 0, amt / q, amt, w, "按各月期次加权", f"清单量{q:,.4f}m³；加权调价{amt/q:.2f}元/m³"]
            add_row(ws, r, vals, fill=C_SUB, bold=True, money=(9,), qty=(4, 10), price=(5, 6, 8), pct=(7,), left=(11, 12), wrap=(11, 12))
            ws.row_dimensions[r].height = 22; r += 1
        q = sum(d["qty"] for d in ds); amt = sum(d["amount"] for d in ds)
        bid = sum(d["qty"] * d["bid"] for d in ds) / q if q else 0; base_w = bid if res["bill_mode"] else (sum(d["qty"] * d["base"] for d in ds) / q if q else 0); cur = sum(d["qty"] * d["cur"] for d in ds) / q if q else 0; w = sum(d["weight"] for d in ds)
        vals = ["", "", "合计", q, base_w, cur, (cur - base_w) / base_w if base_w else 0, amt / q if q else 0, amt, w, "按各月期次加权", f"清单量合计{q:,.4f}m³；调价合计{amt:,.2f}元（除税）"]
        add_row(ws, r, vals, fill=C_TOTAL, bold=True, money=(9,), qty=(4, 10), price=(5, 6, 8), pct=(7,), left=(11, 12), wrap=(11, 12))
        r += 2
        note(ws, r, "说明：分配清单量＝清单量×当月权重/权重合计；实际浇筑权重仅用于时间分摊；基准价（除税）见封面；金额为除税，仅计材料价差，未计管理费、利润，增值税另计。", 12, height=40, fill=C_NOTE, size=8.5)

        ws = wb.create_sheet(f"钢筋调价-{b}"); setup_sheet(ws); ws.sheet_properties.tabColor = "A9D08E"
        widths(ws, [6, 11, 40, 13, 14, 16, 11, 14, 16, 36])
        title(ws, f"钢筋材料调价表 — {b}", 10, 1)
        note(ws, 2, f"金额单位：元；除税口径；负数为调减。{baseline_line}；风险幅度±{cfg['risk_rate']*100:.0f}%；当期信息价按浇筑月份对应期次取用（分规格加权）。", 10, height=30, fill=C_NOTE, size=9)
        header(ws, 3, ["序号", "浇筑月份", "采用钢材信息价期次", "分摊钢筋量(t)", ("清单价（基准价，元/t，除税）" if res["bill_mode"] else "基准价（元/t，除税）"), "当期信息价（元/t，除税，加权）", "较基准价涨跌幅", "调价单价（元/t）", "调价金额（元，除税）", "备注"])
        ds = [d for d in res["reb_details"] if d["building"] == b]
        r = 4
        for i, d in enumerate(sorted(ds, key=lambda x: x["month"]), 1):
            base_val = d["bid"] if res["bill_mode"] else d["base"]
            vals = [i, d["month"], d["issue_label"], d["qty"], base_val, d["cur"], (d["cur"] - d["base"]) / d["base"] if d["base"] else 0, d["adj"], d["amount"], "期次暂代" if d["fallback"] else ""]
            add_row(ws, r, vals, fill=(C_ALT if i % 2 == 0 else None), money=(9,), qty=(4,), price=(5, 6, 8), pct=(7,), left=(3, 10), wrap=(3, 10))
            ws.row_dimensions[r].height = 26; r += 1
        q = sum(d["qty"] for d in ds); amt = sum(d["amount"] for d in ds)
        bid = sum(d["qty"] * d["bid"] for d in ds) / q if q else 0; base_w = bid if res["bill_mode"] else (sum(d["qty"] * d["base"] for d in ds) / q if q else 0); cur = sum(d["qty"] * d["cur"] for d in ds) / q if q else 0
        vals = ["", "", "合计", q, base_w, cur, (cur - base_w) / base_w if base_w else 0, amt / q if q else 0, amt, f"钢筋量合计{q:,.4f}t；调价合计{amt:,.2f}元（除税）"]
        add_row(ws, r, vals, fill=C_TOTAL, bold=True, money=(9,), qty=(4,), price=(5, 6, 8), pct=(7,), left=(3, 10), wrap=(3, 10))
        r += 2
        note(ws, r, "说明：分摊钢筋量＝该楼钢筋清单总量×当月混凝土分摊量/该楼混凝土清单总量；当期信息价为分规格加权价；基准价（除税）见封面；金额为除税，仅计材料价差，未计管理费、利润，增值税另计。", 10, height=40, fill=C_NOTE, size=8.5)

    # ---------------- 钢筋规格权重 ----------------
    ws3 = wb.create_sheet("钢筋规格权重"); setup_sheet(ws3); ws3.sheet_properties.tabColor = "A9D08E"
    widths(ws3, [8, 20, 12, 9, 12, 15, 16, 11, 14, 16, 34])
    title(ws3, "钢筋规格分组、权重及调价", 11, 1)
    note(ws3, 2, f"金额单位：元；除税口径；负数为调减。{baseline_line}。各规格组数量合计=清单钢筋总量；当期信息价为按各月分摊量加权。", 11, height=26, fill=C_NOTE, size=9)
    header(ws3, 3, ["序号", "楼栋", "规格分组", "数量(t)", "占比", ("清单价（元/t，除税）" if res["bill_mode"] else "基准价（元/t，除税）"), "加权平均当期信息价（元/t，除税）", "较基准价涨跌幅", "加权调价单价（元/t）", "调价金额（元，除税）", "备注"])
    r = 4; seq = 0
    for b in res["buildings"]:
        rows = res["reb_spec"].get(b, []); q = sum(x["qty"] for x in rows)
        for x in rows:
            seq += 1
            base_val = x["bid"] if res["bill_mode"] else x["base"]
            vals = [seq, b, x["group"], x["qty"], x["qty"] / q if q else 0, base_val, x["cur"], (x["cur"] - x["base"]) / x["base"] if x["base"] else 0, x["adj"], x["amount"], ""]
            add_row(ws3, r, vals, fill=(C_ALT if seq % 2 == 0 else None), money=(10,), qty=(4,), price=(6, 7, 9), pct=(5, 8), left=(3, 11), wrap=(11,))
            ws3.row_dimensions[r].height = 20; r += 1
        amt = sum(x["amount"] for x in rows)
        base_w = (sum(x["qty"] * x["bid"] for x in rows) if res["bill_mode"] else sum(x["qty"] * x["base"] for x in rows)) / q if q else 0
        vals = ["", b, "小计", q, 1.0, base_w, sum(x["qty"] * x["cur"] for x in rows) / q if q else 0, None, amt / q if q else 0, amt, ""]
        add_row(ws3, r, vals, fill=C_SUB, bold=True, money=(10,), qty=(4,), price=(6, 7, 9), pct=(5,), left=(3,))
        ws3.row_dimensions[r].height = 20; r += 1
    q = sum(x["qty"] for b in res["buildings"] for x in res["reb_spec"].get(b, [])); amt = sum(x["amount"] for b in res["buildings"] for x in res["reb_spec"].get(b, []))
    base_w = (sum(x["qty"] * x["bid"] for b in res["buildings"] for x in res["reb_spec"].get(b, [])) if res["bill_mode"] else sum(x["qty"] * x["base"] for b in res["buildings"] for x in res["reb_spec"].get(b, []))) / q if q else 0
    vals = ["", "", "合计", q, 1.0, base_w, sum(x["qty"] * x["cur"] for b in res["buildings"] for x in res["reb_spec"].get(b, [])) / q if q else 0, None, amt / q if q else 0, amt, ""]
    add_row(ws3, r, vals, fill=C_TOTAL, bold=True, money=(10,), qty=(4,), price=(6, 7, 9), pct=(5,), left=(3,))
    r += 2
    note(ws3, r, "注：1. 清单价为合同清单人材机除税价；2. 较基准价涨跌幅为加权当期信息价相对基准价的变化；3. 规格组金额合计与两张钢筋调价表一致；4. 采用期次见“月度信息价采用表”及钢筋调价明细表。", 11, height=34, fill=C_NOTE, size=8.5)

    # ---------------- 信息价 ----------------
    ws4 = wb.create_sheet("信息价"); setup_sheet(ws4); ws4.sheet_properties.tabColor = "FFD966"
    widths(ws4, [10, 12, 9, 9, 9, 9, 9, 9, 10, 10, 10, 9, 9, 46])
    title(ws4, "地区信息价", 14, 1)
    note(ws4, 2, f"{cfg.get('region','')}地区信息价；含税、除税并列；计算采用除税价。本表为各期价格，调价按浇筑月份对应期次取用。", 14, height=28, fill=C_NOTE, size=9)
    price_months = sorted({m for (m, g) in res["cprice"].keys()})
    section(ws4, 3, "一、商品混凝土信息价（除税，元/m³）", 14)
    header(ws4, 4, ["月份", "税率"] + grades + ["来源/备注"])
    r = 5
    for m in price_months:
        tax = next((res["cprice"][(m, g)]["tax"] for g in grades if (m, g) in res["cprice"]), 0)
        vals = [m, f"{tax*100:.0f}%" if tax else ""]
        for g in grades:
            key = (m, g); vals.append(res["cprice"][key]["ex"] if key in res["cprice"] else None)
        src = next((res["cprice"][(m, g)]["source"] for g in grades if (m, g) in res["cprice"]), "")
        vals.append(src)
        for j, v in enumerate(vals, 1):
            nf = "#,##0.00" if 3 <= j <= 2 + len(grades) else None
            cell(ws4, r, j, v, align="left" if j == len(vals) else "center", numfmt=nf, fill=(C_ALT if r % 2 == 0 else None), wrap=(j == len(vals)))
        r += 1
    note(ws4, r, "注：含税/除税均取自数据源；公开信息价请遵守来源条款。", 14, height=24, fill=C_NOTE, size=8.5)
    r += 2
    section(ws4, r, "二、商品混凝土信息价（含税，元/m³）", 14); r += 1
    header(ws4, r, ["月份", "税率"] + grades + ["来源/备注"]); r += 1
    for m in price_months:
        tax = next((res["cprice"][(m, g)]["tax"] for g in grades if (m, g) in res["cprice"]), 0)
        vals = [m, f"{tax*100:.0f}%" if tax else ""]
        for g in grades:
            key = (m, g); vals.append(res["cprice"][key]["incl"] if key in res["cprice"] else None)
        src = next((res["cprice"][(m, g)]["source"] for g in grades if (m, g) in res["cprice"]), "")
        vals.append(src)
        for j, v in enumerate(vals, 1):
            nf = "#,##0.00" if 3 <= j <= 2 + len(grades) else None
            cell(ws4, r, j, v, align="left" if j == len(vals) else "center", numfmt=nf, fill=(C_ALT if r % 2 == 0 else None), wrap=(j == len(vals)))
        r += 1
    note(ws4, r, "注：含税价按当期税率发布；计算时换算为除税价。", 14, height=24, fill=C_NOTE, size=8.5)
    r += 2
    section(ws4, r, "三、钢材信息价（除税，元/t）", 14); r += 1
    header(ws4, r, ["期次", "适用月份"] + sgroups + ["备注"]); r += 1
    for issue, (ms, me) in res["issue_period"].items():
        vals = [issue, f"{ms}~{me}"]
        for g in sgroups:
            key = (issue, g); vals.append(res["steel_price"][key]["ex"] if key in res["steel_price"] else None)
        vals.append("")
        for j, v in enumerate(vals, 1):
            nf = "#,##0.00" if 3 <= j <= 2 + len(sgroups) else None
            cell(ws4, r, j, v, align="left" if j == len(vals) else "center", numfmt=nf, fill=(C_ALT if r % 2 == 0 else None))
        r += 1
    note(ws4, r, "注：钢材期次以数据源为准；2026年第5期未获取时在配置中设置 steel_fallback 并标注暂代。", 14, height=24, fill=C_NOTE, size=8.5)
    r += 2
    section(ws4, r, "四、钢材信息价（含税，元/t）", 14); r += 1
    header(ws4, r, ["期次", "适用月份"] + sgroups + ["备注"]); r += 1
    for issue, (ms, me) in res["issue_period"].items():
        vals = [issue, f"{ms}~{me}"]
        for g in sgroups:
            key = (issue, g); vals.append(res["steel_price"][key]["incl"] if key in res["steel_price"] else None)
        vals.append("")
        for j, v in enumerate(vals, 1):
            nf = "#,##0.00" if 3 <= j <= 2 + len(sgroups) else None
            cell(ws4, r, j, v, align="left" if j == len(vals) else "center", numfmt=nf, fill=(C_ALT if r % 2 == 0 else None))
        r += 1
    note(ws4, r, "注：钢材含税价为发布口径；计算时换算为除税价。", 14, height=24, fill=C_NOTE, size=8.5)

    # ---------------- 清单工程量 ----------------
    ws5 = wb.create_sheet("清单工程量"); setup_sheet(ws5); ws5.sheet_properties.tabColor = "BFBFBF"
    widths(ws5, [6, 10, 12, 14, 13, 16, 12, 12, 30])
    title(ws5, "合同清单人材机工程量", 9, 1)
    note(ws5, 2, f"混凝土清单量合计{res['tot']['cq']:,.4f}m³；钢筋清单量合计{res['tot']['rq']:,.4f}t。", 9, height=22, fill=C_NOTE, size=9)
    section(ws5, 3, "一、混凝土按楼栋/强度等级", 9)
    header(ws5, 4, ["序号", "楼栋", "强度等级", "清单量(m³)", "清单价(元/m³)", "清单金额(元)", "占比", "来源", "备注"])
    r = 5; seq = 0
    for b in res["buildings"]:
        for g, boq in res["conc_boq"].get(b, {}).items():
            seq += 1; vals = [seq, b, g, boq["qty"], boq["bid"], boq["qty"] * boq["bid"], boq["qty"] / res["tot"]["cq"] if res["tot"]["cq"] else 0, boq.get("source", ""), boq.get("note", "")]
            add_row(ws5, r, vals, money=(6,), qty=(4,), price=(5,), pct=(7,), left=(2, 3, 8, 9), wrap=(8, 9), fill=(C_ALT if r % 2 == 0 else None)); r += 1
    vals = ["", "合计", "", res["tot"]["cq"], None, res["tot"]["cl"], 1.0, "", ""]
    add_row(ws5, r, vals, fill=C_TOTAL, bold=True, money=(6,), qty=(4,), pct=(7,), left=(2, 3, 8, 9)); r += 2
    section(ws5, r, "二、钢筋按楼栋/规格分组", 9); r += 1
    header(ws5, r, ["序号", "楼栋", "规格分组", "数量(t)", "清单价(元/t)", "清单金额(元)", "占比", "来源", "备注"]); r += 1
    seq = 0
    for b in res["buildings"]:
        for g, boq in res["reb_boq"].get(b, {}).items():
            seq += 1; vals = [seq, b, g, boq["qty"], boq["bid"], boq["qty"] * boq["bid"], boq["qty"] / res["tot"]["rq"] if res["tot"]["rq"] else 0, boq.get("source", ""), boq.get("note", "")]
            add_row(ws5, r, vals, money=(6,), qty=(4,), price=(5,), pct=(7,), left=(2, 3, 8, 9), wrap=(8, 9), fill=(C_ALT if r % 2 == 0 else None)); r += 1
    vals = ["", "合计", "", res["tot"]["rq"], None, res["tot"]["rl"], 1.0, "", ""]
    add_row(ws5, r, vals, fill=C_TOTAL, bold=True, money=(6,), qty=(4,), pct=(7,), left=(2, 3, 8, 9)); r += 2
    note(ws5, r, "核对：清单量合计应与用户给定/合同总控数一致；分楼合计应等于全项目材料表对应行合计。", 9, height=24, fill=C_NOTE, size=9)

    # ---------------- 浇筑明细 / 临时工程 ----------------
    ws6 = wb.create_sheet("浇筑日期明细"); setup_sheet(ws6); ws6.sheet_properties.tabColor = "F4B183"
    widths(ws6, [6, 10, 18, 9, 11, 9, 11, 30, 9, 34])
    title(ws6, "混凝土浇筑日期明细（剔除临时工程）", 10, 1)
    note(ws6, 2, f"共{len(res['non_temp'])}条（不含临时工程{len(res['temp'])}条）；跨日按日拆分用于月度归集；后期无逐日日期整笔归入约定月份。", 10, height=26, fill=C_NOTE, size=9)
    header(ws6, 3, ["序号", "归属月份", "日期", "楼栋", "强度原文", "强度归并", "数量(m³)", "部位", "浇筑方式", "备注"])
    r = 4
    for i, p in enumerate(sorted(res["non_temp"], key=lambda x: (x.get("date_start", ""), x.get("building", ""))), 1):
        dt = p.get("date_start", "") if p.get("date_start", "") == p.get("date_end", "") else f"{p.get('date_start','')}~{p.get('date_end','')}"
        vals = [i, p["_month"], dt, p["building"], p.get("grade_raw", ""), p["_grade"], fnum(p.get("volume", 0)), p.get("note", ""), "", p.get("note", "")]
        add_row(ws6, r, vals, qty=(7,), left=(3, 8, 10), wrap=(8, 10), fill=(C_ALT if i % 2 == 0 else None)); r += 1
    vals = ["", "合计", "", "", "", "", sum(fnum(p.get("volume", 0)) for p in res["non_temp"]), "", "", ""]
    add_row(ws6, r, vals, fill=C_TOTAL, bold=True, qty=(7,)); r += 2
    note(ws6, r, "注：临时工程已单列；有逐日记录按日期归属月份，后期无逐日记录按约定月份归集。", 10, height=24, fill=C_NOTE, size=9)

    ws7 = wb.create_sheet("临时工程剔除"); setup_sheet(ws7); ws7.sheet_properties.tabColor = "C9C9C9"
    widths(ws7, [6, 12, 10, 11, 11, 32, 9, 30])
    title(ws7, "临时工程混凝土（不参与调价）", 8, 1)
    note(ws7, 2, f"临时工程混凝土合计{sum(fnum(p.get('volume', 0)) for p in res['temp']):,.2f}m³，不参与本次材料调价。", 8, height=22, fill=C_NOTE, size=9)
    header(ws7, 3, ["序号", "日期", "楼栋", "强度", "数量(m³)", "部位", "浇筑方式", "备注"])
    r = 4
    for i, p in enumerate(sorted(res["temp"], key=lambda x: x.get("date_start", "")), 1):
        vals = [i, p.get("date_start", ""), p["building"], p.get("grade_raw", ""), fnum(p.get("volume", 0)), p.get("note", ""), "", p.get("note", "")]
        add_row(ws7, r, vals, qty=(5,), left=(6, 8), wrap=(6, 8), fill=(C_ALT if i % 2 == 0 else None)); r += 1
    vals = ["", "合计", "", "", sum(fnum(p.get("volume", 0)) for p in res["temp"]), "", "", ""]
    add_row(ws7, r, vals, fill=C_TOTAL, bold=True, qty=(5,)); r += 2
    note(ws7, r, "注：临时工程不进入权重、不作为调价数量；逐条保留供审计。", 8, height=22, fill=C_NOTE, size=9)

    # ---------------- 合同条款 / 假设 ----------------
    write_text_sheet(wb, "合同条款与依据", cfg.get("contract_file", ""), cfg, res, "contract")
    write_text_sheet(wb, "口径与假设", cfg.get("assumptions_file", ""), cfg, res, "assumptions")

    out_path = os.path.join(cfg["_project_dir"], cfg["output"])
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    wb.save(out_path)
    return out_path


def write_text_sheet(wb, name, filename, cfg, res, kind):
    ws = wb.create_sheet(name); setup_sheet(ws, landscape=False); ws.sheet_properties.tabColor = "7030A0"
    widths(ws, [4, 18, 14, 14, 14, 14, 14])
    section_title = "合同调价条款、基准价依据与信息来源" if kind == "contract" else "计算口径、假设与例外事项"
    title(ws, section_title, 7, 1)
    note(ws, 2, "本表为项目说明，正式报送前请结合合同确认、发包人/监理意见及审计要求复核。", 7, height=22, fill=C_NOTE, size=9)
    r = 3
    path = os.path.join(cfg["_project_dir"], filename)
    if os.path.exists(path):
        with open(path, encoding="utf-8-sig") as f:
            lines = [ln.rstrip() for ln in f]
        for ln in lines:
            if not ln.strip():
                r += 1
                continue
            if ln.startswith("#"):
                section(ws, r, ln.lstrip("#").strip(), 7); r += 1
            else:
                txt = ln.lstrip("-* ").strip() if ln.strip().startswith(("-", "*")) else ln.strip()
                note(ws, r, txt, 7, height=30, align="left", size=9.5); r += 1
    else:
        note(ws, r, "未提供说明文件；请参考 SKILL.md 及 references/ 中的默认口径。", 7, height=26, align="left", size=9.5); r += 1
    if kind == "contract":
        r += 1
        section(ws, r, "基准价取值", 7); r += 1
        if res["bill_mode"]:
            note(ws, r, "本表按 基准价（除税）＝清单价 计算。清单价具体数值见“清单工程量”表。", 7, height=26, align="left", size=9.5); r += 1
        else:
            note(ws, r, f"本表按 {res['baseline_conc_label']}；{res['baseline_steel_label']} 计算。具体数值见“信息价”表。", 7, height=26, align="left", size=9.5); r += 1
    note(ws, r + 1, f"编制：{cfg.get('prepared_by','')}    复核：________    日期：{cfg.get('prepared_date','')}", 7, height=26, align="center", size=10, bold=True)


def main():
    ap = argparse.ArgumentParser(description="Build a construction material price adjustment workbook from project.json + CSVs.")
    ap.add_argument("--project", required=True, help="path to project.json")
    args = ap.parse_args()
    cfg = load_config(args.project)
    data = load_data(cfg)
    res = compute(cfg, data)
    out = build_workbook(cfg, data, res)
    print(f"OK: {out}")
    print(f"混凝土清单量: {res['tot']['cq']:,.4f} m³; 钢筋清单量: {res['tot']['rq']:,.4f} t")
    print(f"混凝土调价(除税): {res['tot']['ca']:,.2f}; 钢筋调价(除税): {res['tot']['ra']:,.2f}; 合计: {res['tot']['ca']+res['tot']['ra']:,.2f}")


if __name__ == "__main__":
    main()
