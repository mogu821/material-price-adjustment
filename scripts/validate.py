#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Validate the computed quantities and adjustment totals.

Usage:
    python scripts/validate.py --project examples/demo/project.json
"""
from __future__ import annotations
import argparse, os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from build_workbook import load_config, load_data, compute


def main():
    ap = argparse.ArgumentParser(description="Validate BOQ / pour / adjustment reconciliations.")
    ap.add_argument("--project", required=True, help="path to project.json")
    args = ap.parse_args()
    cfg = load_config(args.project)
    data = load_data(cfg)
    res = compute(cfg, data)
    ok = True

    def check(name, cond, detail=""):
        nonlocal ok
        status = "PASS" if cond else "FAIL"
        if not cond:
            ok = False
        print(f"[{status}] {name}" + (f" — {detail}" if detail else ""))

    # expected totals
    exp = cfg.get("expected", {}) or {}
    exp_c = exp.get("concrete_total", 0) or 0
    exp_r = exp.get("rebar_total", 0) or 0
    if exp_c:
        check("混凝土清单总量", abs(res["tot"]["cq"] - exp_c) < 0.01, f"{res['tot']['cq']:.4f} vs {exp_c:.4f}")
    if exp_r:
        check("钢筋清单总量", abs(res["tot"]["rq"] - exp_r) < 0.01, f"{res['tot']['rq']:.4f} vs {exp_r:.4f}")

    # per-building allocation
    for b in res["buildings"]:
        bc = sum(x["qty"] for x in res["conc_boq"].get(b, {}).values())
        ac = sum(d["qty"] for d in res["conc_details"] if d["building"] == b)
        check(f"{b} 混凝土分楼分摊合计", abs(bc - ac) < 0.01, f"{ac:.4f} vs {bc:.4f}")
        br = sum(x["qty"] for x in res["reb_boq"].get(b, {}).values())
        ar = sum(d["qty"] for d in res["reb_details"] if d["building"] == b)
        check(f"{b} 钢筋分楼分摊合计", abs(br - ar) < 0.01, f"{ar:.4f} vs {br:.4f}")

    # totals
    ca = sum(d["amount"] for d in res["conc_details"])
    ra = sum(d["amount"] for d in res["reb_details"])
    check("混凝土调价金额合计", abs(ca - res["tot"]["ca"]) < 0.02, f"{ca:.2f} vs {res['tot']['ca']:.2f}")
    check("钢筋调价金额合计", abs(ra - res["tot"]["ra"]) < 0.02, f"{ra:.2f} vs {res['tot']['ra']:.2f}")
    check("混凝土/钢筋清单金额合计",
          abs(res["tot"]["cl"] - sum(x["qty"] * x["bid"] for x in res["conc_details"])) < 0.02,
          f"{res['tot']['cl']:.2f}")
    check("钢筋清单金额合计",
          abs(res["tot"]["rl"] - sum(x["qty"] * x["bid"] for b in res["buildings"] for x in res["reb_boq"].get(b, {}).values())) < 0.02,
          f"{res['tot']['rl']:.2f}")

    # period coverage
    conc_months = {d["month"] for d in res["conc_details"]}
    reb_months = {d["month"] for d in res["reb_details"]}
    check("混凝土月度期次覆盖", len(conc_months) > 0, ", ".join(sorted(conc_months)))
    check("钢筋月度期次覆盖", len(reb_months) > 0, ", ".join(sorted(reb_months)))

    # temp works
    temp_qty = sum(float(p.get("volume", 0) or 0) for p in res["temp"])
    print(f"[INFO] 临时工程剔除: {temp_qty:.3f} m³；实体浇筑: {sum(float(p.get('volume',0) or 0) for p in res['non_temp']):.3f} m³")
    print(f"[INFO] 混凝土调价(除税): {res['tot']['ca']:,.2f}; 钢筋调价(除税): {res['tot']['ra']:,.2f}; 合计: {res['tot']['ca']+res['tot']['ra']:,.2f}")
    print("RESULT:", "PASS" if ok else "FAIL")
    if not ok:
        sys.exit(1)


if __name__ == "__main__":
    main()
