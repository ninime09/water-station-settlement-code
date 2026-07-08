#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
差异核对（订单级）：本期往期重算 vs 上周同周期版本，按【订单号】逐单比对。

用户口径：
  上周按「已送达」结算并付了钱，结算后若有单被取消/退款，这周重算同一往期时该单会消失。
  - 按【订单号】对比同一往期的两周订单统计（订单号已在预处理里取消合并+ffill 填充）。
  - 上周有、这周没了的订单 = 取消 → 多结 → 本期扣回（用该单上周记录里的实际
    应补货数量/配送费合计金额，天然不受两周间改价影响，套餐倍数也准）。
  - 这周有、上周没的订单 = 新增 → 只标注到差异明细，不动金额（只扣多结）。

落位：
  - 扣款的 (库房,水站,品种) 在本期有对应行 → 填 G/H（_diff_adjust.csv）
  - 本期无对应行（暂停合作水站已下线等）→ 只写「未抵扣」（_diff_未抵扣.csv）
  - 订单级证据 → _diff_订单明细.csv（含 取消/新增 标注）

输出到 本期档案/产出/。
"""
import argparse
import glob
import json
import os
import sys

import pandas as pd

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import (  # noqa: E402
    emit, archive_dir, is_valid_root, ledger_path, ARCH_OUT, ARCH_COMPARE,
)

KEY = ["所属库房", "配送商户", "品种"]
SUBTOTAL = {"小计", "总计"}
ID = "订单号"
DETAIL_COLS = ["差异周期", "差异类型", "订单号", "第三方订单号", "所属库房", "配送商户",
               "品种", "商品名称", "商品编号", "商品数量", "应补货数量", "配送费合计金额"]
PERIOD_COLS = ["差异周期", "品种",
               "出货数量_上周", "应补货数量_上周", "配送费_上周",
               "出货数量_本周", "应补货数量_本周", "配送费_本周",
               "应补货数量差异", "配送费差异"]
AGG = ["出货数量", "应补货数量", "配送费合计金额"]


def find_bystation_keys(folder):
    """本期 By水站 的明细级 (库房,水站,品种) 键集合，用于判断差异能否抵扣。"""
    hits = glob.glob(os.path.join(folder, "*By水站*.xlsx"))
    if not hits:
        return set()
    df = pd.read_excel(hits[0])
    df = df[~df["品种"].isin(SUBTOTAL) & ~df["配送商户"].isin(SUBTOTAL)]
    return {(r["所属库房"], r["配送商户"], r["品种"]) for _, r in df.iterrows()}


def find_orders(folder):
    hits = glob.glob(os.path.join(folder, "*订单统计*.csv"))
    if not hits:
        return None
    return pd.read_csv(hits[0])


def locate_period_folder(archive, period):
    cand = os.path.join(archive, ARCH_COMPARE, period)
    if glob.glob(os.path.join(cand, "*By水站*.xlsx")):
        return cand
    out = os.path.join(archive, ARCH_OUT)
    if glob.glob(os.path.join(out, f"【{period}】*By水站*.xlsx")):
        return out
    return None


def auto_prior_archive(root, benqi_daterange):
    base = os.path.dirname(archive_dir(root, benqi_daterange))
    names = [os.path.basename(d) for d in glob.glob(os.path.join(base, "*")) if os.path.isdir(d)]
    prior = [n for n in names if n < benqi_daterange]
    return os.path.join(base, max(prior)) if prior else None


def detail_rows(df, period, kind):
    """从订单行取差异明细列。"""
    cols = [c for c in DETAIL_COLS if c in df.columns or c in ("差异周期", "差异类型")]
    out = pd.DataFrame()
    for c in DETAIL_COLS:
        if c == "差异周期":
            out[c] = [period] * len(df)
        elif c == "差异类型":
            out[c] = [kind] * len(df)
        elif c in df.columns:
            out[c] = df[c].values
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", required=True)
    ap.add_argument("--benqi-daterange", required=True)
    ap.add_argument("--periods", required=True, help='往期 JSON，如 [{"period":"6.4-6.10"}]')
    ap.add_argument("--prior-archive", default=None, help="上周档案路径；默认自动定位")
    ap.add_argument("--maketag", default="", help="做表日，用于台账留痕")
    args = ap.parse_args()

    if not is_valid_root(args.root):
        emit("FATAL", {"reason": "根目录无效", "root": args.root}); sys.exit(3)

    benqi_archive = archive_dir(args.root, args.benqi_daterange)
    out_dir = os.path.join(benqi_archive, ARCH_OUT)
    os.makedirs(out_dir, exist_ok=True)
    periods = json.loads(args.periods)

    def write_empty(reason):
        pd.DataFrame(columns=KEY + ["补货数量差异", "配送费差异"]).to_csv(
            os.path.join(out_dir, "_diff_adjust.csv"), index=False, encoding="utf-8-sig")
        pd.DataFrame(columns=DETAIL_COLS).to_csv(
            os.path.join(out_dir, "_diff_订单明细.csv"), index=False, encoding="utf-8-sig")

    prior = args.prior_archive or auto_prior_archive(args.root, args.benqi_daterange)
    if not prior or not os.path.isdir(prior):
        write_empty("no_prior")
        emit("DIFF", {"有基准": False, "说明": "未找到上周档案，本期差异=0（首期正常）",
                      "可抵扣条数": 0, "未抵扣条数": 0, "取消订单": 0, "新增订单": 0})
        sys.exit(0)

    adjust = {}          # (库房,水站,品种) -> [Σ应补货扣, Σ配送费扣]（负）
    details = []
    period_diffs = []
    per_period = []
    for p in periods:
        period = p["period"]
        this_folder = os.path.join(benqi_archive, ARCH_COMPARE, period)
        last_folder = locate_period_folder(prior, period)
        this_o = find_orders(this_folder)
        last_o = find_orders(last_folder) if last_folder else None
        if last_o is None or this_o is None:
            per_period.append({"周期": period, "跳过": "缺上周或本周订单统计"}); continue
        if ID not in last_o.columns or ID not in this_o.columns:
            per_period.append({"周期": period, "跳过": f"订单统计缺「{ID}」列（旧数据）"}); continue

        # 粒度=订单号+商品编号（+组内序号处理同单同品多行），可捕捉合并订单里的部分商品取消
        def line_keys(df):
            occ = df.groupby([ID, "商品编号"]).cumcount()
            return list(zip(df[ID].astype(str), df["商品编号"].astype(str), occ)), occ
        last_keys, last_occ = line_keys(last_o)
        this_keys, this_occ = line_keys(this_o)
        last_set, this_set = set(last_keys), set(this_keys)
        gone_mask = [k not in this_set for k in last_keys]   # 上周有这周没：取消行
        added_mask = [k not in last_set for k in this_keys]  # 这周有上周没：新增行
        gone_rows = last_o[pd.Series(gone_mask, index=last_o.index)]
        added_rows = this_o[pd.Series(added_mask, index=this_o.index)]

        # 扣款：取消订单按 (库房,水站,品种) 汇总实际 应补货/配送费（取负）
        if not gone_rows.empty:
            g = gone_rows.groupby(KEY)[["应补货数量", "配送费合计金额"]].sum()
            for k, r in g.iterrows():
                cur = adjust.setdefault(k, [0.0, 0.0])
                cur[0] = round(cur[0] - float(r["应补货数量"]), 2)
                cur[1] = round(cur[1] - float(r["配送费合计金额"]), 2)
            details.append(detail_rows(gone_rows, period, "取消/扣款"))
        if not added_rows.empty:
            details.append(detail_rows(added_rows, period, "新增/仅标注"))
        per_period.append({"周期": period, "取消订单": int(len(gone_rows)),
                           "新增订单": int(len(added_rows))})

        # 每期差异（品种级，粗筛用）：本周 vs 上周 By结算周期，列全部品种 + 总计（像人工表）
        la = last_o.groupby("品种")[AGG].sum()
        ta = this_o.groupby("品种")[AGG].sum()
        tot = {"lo": 0.0, "lb": 0.0, "lf": 0.0, "to": 0.0, "tb": 0.0, "tf": 0.0}
        for pz in sorted(set(la.index) | set(ta.index)):
            l = la.loc[pz] if pz in la.index else None
            t = ta.loc[pz] if pz in ta.index else None
            lo, lb, lf = (float(l[AGG[0]]), float(l[AGG[1]]), float(l[AGG[2]])) if l is not None else (0.0, 0.0, 0.0)
            to, tb, tf = (float(t[AGG[0]]), float(t[AGG[1]]), float(t[AGG[2]])) if t is not None else (0.0, 0.0, 0.0)
            tot["lo"] += lo; tot["lb"] += lb; tot["lf"] += lf
            tot["to"] += to; tot["tb"] += tb; tot["tf"] += tf
            period_diffs.append({
                "差异周期": period, "品种": pz,
                "出货数量_上周": lo, "应补货数量_上周": lb, "配送费_上周": round(lf, 2),
                "出货数量_本周": to, "应补货数量_本周": tb, "配送费_本周": round(tf, 2),
                "应补货数量差异": round(tb - lb, 2), "配送费差异": round(tf - lf, 2),
            })
        period_diffs.append({
            "差异周期": period, "品种": "总计",
            "出货数量_上周": tot["lo"], "应补货数量_上周": tot["lb"], "配送费_上周": round(tot["lf"], 2),
            "出货数量_本周": tot["to"], "应补货数量_本周": tot["tb"], "配送费_本周": round(tot["tf"], 2),
            "应补货数量差异": round(tot["tb"] - tot["lb"], 2), "配送费差异": round(tot["tf"] - tot["lf"], 2),
        })

    # 拆分可抵扣/未抵扣
    benqi_keys = find_bystation_keys(out_dir)
    dedu, undedu = [], []
    for k, (g, h) in adjust.items():
        if not (g or h):
            continue
        row = {"所属库房": k[0], "配送商户": k[1], "品种": k[2],
               "补货数量差异": g, "配送费差异": h}
        (dedu if k in benqi_keys else undedu).append(row)

    pd.DataFrame(dedu, columns=KEY + ["补货数量差异", "配送费差异"]).to_csv(
        os.path.join(out_dir, "_diff_adjust.csv"), index=False, encoding="utf-8-sig")
    pd.DataFrame(undedu, columns=KEY + ["补货数量差异", "配送费差异"]).to_csv(
        os.path.join(out_dir, "_diff_未抵扣.csv"), index=False, encoding="utf-8-sig")
    detail_df = pd.concat(details, ignore_index=True) if details else pd.DataFrame(columns=DETAIL_COLS)
    # 抵扣状态：取消单看其 (库房,水站,品种) 是否在本期有对应行；新增单固定「仅标注」
    def status(r):
        if r["差异类型"] != "取消/扣款":
            return "仅标注"
        return "可抵扣" if (r["所属库房"], r["配送商户"], r["品种"]) in benqi_keys else "未抵扣"
    if not detail_df.empty:
        detail_df.insert(2, "抵扣状态", detail_df.apply(status, axis=1))
    detail_df.to_csv(os.path.join(out_dir, "_diff_订单明细.csv"), index=False, encoding="utf-8-sig")

    period_df = pd.DataFrame(period_diffs, columns=PERIOD_COLS)

    # 累积台账 xlsx（两 sheet：每期差异 品种级 + 差异明细 订单级）。以「本期结算日期」幂等，重跑替换
    def stamp(df):
        d = df.copy()
        d.insert(0, "本期结算日期", args.benqi_daterange)
        d.insert(1, "做表日", args.maketag)
        return d
    if not detail_df.empty or not period_df.empty:
        lp = ledger_path(args.root)
        new = {"每期差异": stamp(period_df), "差异明细": stamp(detail_df)}
        old = {}
        if os.path.exists(lp):
            try:
                old = pd.read_excel(lp, sheet_name=None, dtype=str)
            except Exception:
                old = {}
        merged = {}
        for name in ("每期差异", "差异明细"):
            parts = []
            if name in old and "本期结算日期" in old[name].columns:
                parts.append(old[name][old[name]["本期结算日期"] != args.benqi_daterange])
            parts.append(new[name].astype(str))
            merged[name] = pd.concat(parts, ignore_index=True)
        with pd.ExcelWriter(lp, engine="openpyxl") as w:
            merged["每期差异"].to_excel(w, sheet_name="每期差异", index=False)
            merged["差异明细"].to_excel(w, sheet_name="差异明细", index=False)
        format_ledger(lp)


def format_ledger(lp):
    """给「每期差异」sheet 加样式：表头加粗、总计行加粗浅蓝、有差异的行浅黄高亮。"""
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Color
    wb = load_workbook(lp)
    ws = wb["每期差异"]
    hdr = {c.value: i + 1 for i, c in enumerate(ws[1])}
    bold = Font(bold=True)
    fill_total = PatternFill("solid", fgColor=Color(theme=4, tint=0.8))
    fill_diff = PatternFill("solid", fgColor=Color(rgb="FFFFF2CC"))
    for c in ws[1]:
        c.font = bold
    ci_pz = hdr.get("品种"); ci_db = hdr.get("应补货数量差异"); ci_hf = hdr.get("配送费差异")
    for r in range(2, ws.max_row + 1):
        is_total = ws.cell(r, ci_pz).value == "总计"
        db = ws.cell(r, ci_db).value; hf = ws.cell(r, ci_hf).value
        try:
            has_diff = (float(db) if db not in (None, "") else 0) or (float(hf) if hf not in (None, "") else 0)
        except (ValueError, TypeError):
            has_diff = False
        for c in ws[r]:
            if is_total:
                c.font = bold; c.fill = fill_total
            elif has_diff:
                c.fill = fill_diff
    ws.freeze_panes = "A2"
    wb.save(lp)

    emit("DIFF", {
        "台账": ledger_path(args.root),
        "有基准": True, "上周档案": prior, "各往期": per_period,
        "可抵扣条数": len(dedu), "未抵扣条数": len(undedu),
        "取消订单": int((detail_df["差异类型"] == "取消/扣款").sum()) if not detail_df.empty else 0,
        "新增订单": int((detail_df["差异类型"] == "新增/仅标注").sum()) if not detail_df.empty else 0,
        "每期差异品种数": int(len(period_df)),
        "本期差异数量": len(dedu),
    })
    sys.exit(0)


if __name__ == "__main__":
    main()
