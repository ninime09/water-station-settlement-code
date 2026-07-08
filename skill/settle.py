#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
水站结算核心脚本 —— 忠实复刻「订单统计.ipynb」的 Part1/2/3 逻辑。

一次运行做两件事之一：
  1) 若订单统计表存在空值（有新水站/新商品未进资源表），
     导出「含有NaN的行.csv」并向 stdout 打印一段 JSON 缺失报告，退出码 2。
  2) 若无空值，产出 订单统计.csv / By结算周期.xlsx / By水站.xlsx / 最终水站结算.xlsx，退出码 0。

资源表（从 <root>/资源表/ 读取）：
  门店列表.csv          配送商户 → 门店类别/门店结算类型/门店归属
  水站-库房索引表.csv    配送商户 → 所属库房
  新配送费标准.csv       商品编号+门店结算类型 → 配送标准/套餐内垫付数量/品种 等
  特殊配送规则.csv       配送商户+商品编号 → 特殊一口价等（水站级覆盖）
  库房规则.csv           所属库房+品种 → 商品结算类型/配送标准（库房级补丁，可选）

输出到 <root>/结算档案/<daterange>/产出/，最终表另拷 <root>/最终汇总/。
"""
import argparse
import os
import sys
import unicodedata

import numpy as np
import pandas as pd

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import (  # noqa: E402
    emit, res_path, res_dir, archive_dir, final_pool_dir, is_valid_root,
    ARCH_OUT,
)

# 三方名称/第三方订单号/订单号：允许为空，完全忽略（订单号为差异核对主键，透传）
IGNORE_NAN_COLS = ["三方名称", "第三方订单号", "订单号"]
# 透传列：来自源数据、不参与计算。为空时只提醒、不阻断
PASSTHROUGH_WARN_COLS = ["商品类别", "商品单价", "商品总价", "商品名称"]
# 阻断列：资源表查出的 + 参与计算的关键列。为空 = 资源表缺录或源数据关键字段缺失，必须先补
BLOCKING_COLS = [
    "商品编号", "商品数量", "配送商户",
    "门店类别", "门店结算类型", "门店归属", "所属库房",
    "商品ID", "商品结算类型", "配送标准", "套餐内垫付数量", "品种",
    "出货数量", "应补货数量", "配送费合计金额", "结算周期",
]

# 最终订单统计表的列顺序（与 notebook 完全一致）
FINAL_ORDER = [
    "订单号", "商品名称", "三方名称", "商品编号", "商品类别", "商品数量", "商品单价", "商品总价",
    "第三方订单号", "配送商户", "门店类别", "门店结算类型", "商品结算类型", "配送标准",
    "配送费合计金额", "商品ID", "品种", "套餐内垫付数量", "出货数量", "应补货数量",
    "所属库房", "结算周期", "门店归属",
]

# 校验取值域（异常提前拦截）
VALID_门店类别 = {"A", "B", "C"}
VALID_商品结算类型 = {"补货", "非补货"}

BRANDS = ["怡宝", "娃哈哈", "景田", "农夫山泉", "百岁山", "恒大", "雀巢", "甘佑山泉"]


def load_resources(root):
    req = {
        "门店列表": res_path(root, "门店列表"),
        "水站-库房索引表": res_path(root, "水站库房"),
        "新配送费标准": res_path(root, "配送费标准"),
        "特殊配送规则": res_path(root, "特殊规则"),
    }
    missing = [k for k, p in req.items() if not os.path.exists(p)]
    if missing:
        emit("FATAL", {"reason": "资源表缺失", "files": missing, "资源表目录": res_dir(root)})
        sys.exit(3)
    mendian = pd.read_csv(req["门店列表"])
    kufang = pd.read_csv(req["水站-库房索引表"])
    price = pd.read_csv(req["新配送费标准"])
    special = pd.read_csv(req["特殊配送规则"])
    # 库房规则可选
    kufang_rule_path = res_path(root, "库房规则")
    kufang_rule = pd.read_csv(kufang_rule_path) if os.path.exists(kufang_rule_path) else None
    return mendian, kufang, price, special, kufang_rule


def build_order_table(df, mendian, kufang, price, special, kufang_rule, period):
    """复刻 Part1：合并资源表 + 库房规则 + 特殊规则 + 各项计算。"""
    # 1) 门店列表
    df = df.merge(
        mendian[["配送商户", "门店类别", "门店结算类型", "门店归属"]],
        on="配送商户", how="left", validate="m:1",
    )
    # 2) 水站-库房索引
    df = df.merge(kufang, on="配送商户", how="left", validate="m:1")
    # 3) 配送费标准
    df = df.merge(
        price[["商品编号", "门店结算类型", "商品ID", "商品结算类型",
               "配送标准", "套餐内垫付数量", "品种"]],
        on=["商品编号", "门店结算类型"], how="left", validate="m:1",
    )

    # 出货数量：用原始套餐内垫付数量，不受后续变更影响
    df["出货数量"] = df["套餐内垫付数量"] * df["商品数量"]

    # 库房级规则（原“南库农夫山泉19L 改 23.5 非补货”，现由 库房规则.csv 驱动）
    if kufang_rule is not None:
        for _, r in kufang_rule.iterrows():
            mask = (df["品种"] == r["品种"]) & (df["所属库房"] == r["所属库房"])
            if pd.notna(r.get("商品结算类型")) and str(r.get("商品结算类型")).strip():
                df.loc[mask, "商品结算类型"] = r["商品结算类型"]
            if pd.notna(r.get("配送标准")) and str(r.get("配送标准")).strip() != "":
                df.loc[mask, "配送标准"] = float(r["配送标准"])

    # 特殊水站调整（水站级覆盖，fillna 保留库房规则改过的值）
    merged = pd.merge(
        df,
        special[["配送商户", "商品编号", "特殊一口价", "特殊套餐内垫付数量", "特殊商品结算类型"]],
        on=["配送商户", "商品编号"], how="left", validate="m:1",
    )
    df["配送标准"] = merged["特殊一口价"].fillna(merged["配送标准"])
    df["套餐内垫付数量"] = merged["特殊套餐内垫付数量"].fillna(merged["套餐内垫付数量"])
    df["商品结算类型"] = merged["特殊商品结算类型"].fillna(merged["商品结算类型"])

    # 应补货数量：C=0；B且补货→按量；其余补货→按量；否则 0
    df["应补货数量"] = np.where(
        df["门店类别"] == "C", 0,
        np.where(
            (df["门店类别"] == "B") & (df["商品结算类型"] == "补货"),
            df["套餐内垫付数量"] * df["商品数量"],
            np.where(
                df["商品结算类型"] == "补货",
                df["套餐内垫付数量"] * df["商品数量"],
                0,
            ),
        ),
    )

    df["配送费合计金额"] = df["配送标准"] * df["商品数量"]
    df["结算周期"] = period
    df = df[FINAL_ORDER]
    return df


def diagnose_missing(df):
    """把阻断性空值归类成可交互的补录任务；透传列空值只作提醒。
    返回 (missing_dict_or_None, passthrough_warn_list)。"""
    # 透传列提醒（不阻断）
    pt_cols = [c for c in PASSTHROUGH_WARN_COLS if c in df.columns]
    pt_bad = df[df[pt_cols].isna().any(axis=1)] if pt_cols else df.iloc[0:0]
    passthrough_warn = []
    for _, row in pt_bad.iterrows():
        empty = [c for c in pt_cols if pd.isna(row[c])]
        passthrough_warn.append({
            "配送商户": _py(row["配送商户"]),
            "商品名称": _py(row.get("商品名称")),
            "商品编号": _py(row.get("商品编号")),
            "空白列": empty,
        })

    # 阻断性空值
    blk_cols = [c for c in BLOCKING_COLS if c in df.columns]
    bad = df[df[blk_cols].isna().any(axis=1)]
    if bad.empty:
        return None, passthrough_warn

    店铺缺失, 库房缺失, 商品缺失 = {}, {}, {}
    for _, row in bad.iterrows():
        merchant = row["配送商户"]
        # 门店列表缺失（类别/结算类型/归属任一为空）
        if pd.isna(row["门店类别"]) or pd.isna(row["门店结算类型"]) or pd.isna(row["门店归属"]):
            店铺缺失.setdefault(merchant, {"配送商户": merchant})
        # 水库索引缺失
        if pd.isna(row["所属库房"]):
            库房缺失.setdefault(merchant, {"配送商户": merchant})
        # 价格表缺失（门店结算类型有值但价格列为空）
        price_na = any(pd.isna(row[c]) for c in ["商品ID", "商品结算类型", "配送标准", "套餐内垫付数量", "品种"])
        if price_na and pd.notna(row["门店结算类型"]):
            key = (row["商品编号"], row["门店结算类型"])
            商品缺失.setdefault(key, {
                "商品编号": _py(row["商品编号"]),
                "商品名称": _py(row["商品名称"]),
                "门店结算类型": _py(row["门店结算类型"]),
                "配送商户示例": merchant,
            })

    return {
        "门店列表_缺失水站": list(店铺缺失.values()),
        "水站库房索引_缺失水站": list(库房缺失.values()),
        "配送费标准_缺失商品": list(商品缺失.values()),
        "含阻断性NaN行数": int(len(bad)),
    }, passthrough_warn


def _py(v):
    if isinstance(v, (np.integer,)):
        return int(v)
    if isinstance(v, (np.floating,)):
        return float(v)
    return v


def validate_domains(df):
    warns = []
    bad_cat = set(df["门店类别"].dropna().unique()) - VALID_门店类别
    if bad_cat:
        warns.append(f"门店类别出现异常取值：{sorted(bad_cat)}（预期 A/B/C）")
    bad_settle = set(df["商品结算类型"].dropna().unique()) - VALID_商品结算类型
    if bad_settle:
        warns.append(f"商品结算类型出现异常取值：{sorted(bad_settle)}（预期 补货/非补货）")
    return warns


def make_pivots(df, outdir, period, maketag, title, daterange):
    # ---- Part2: By-结算周期 ----
    pivot_period = pd.pivot_table(
        df, index=["结算周期", "品种"],
        values=["出货数量", "应补货数量", "配送费合计金额"],
        aggfunc="sum", margins=True, margins_name="总计",
    )
    p2 = os.path.join(outdir, f"【{period}】-{maketag}-By结算周期.xlsx")
    pivot_period.to_excel(p2)

    # ---- Part3: By-水站（含各级小计/总计）----
    pivot = pd.pivot_table(
        df, index=["所属库房", "配送商户", "品种"],
        values=["出货数量", "应补货数量", "配送费合计金额"], aggfunc="sum",
    )
    flat = pivot.reset_index()
    value_cols = ["出货数量", "应补货数量", "配送费合计金额"]

    sub_merchant = flat.groupby(["所属库房", "配送商户"], as_index=False)[value_cols].sum()
    sub_merchant["品种"] = "小计"
    sub_wh = flat.groupby(["所属库房"], as_index=False)[value_cols].sum()
    sub_wh["配送商户"] = "小计"
    sub_wh["品种"] = "小计"
    grand = pd.DataFrame({
        "所属库房": ["总计"], "配送商户": ["总计"], "品种": ["总计"],
        value_cols[0]: [flat[value_cols[0]].sum()],
        value_cols[1]: [flat[value_cols[1]].sum()],
        value_cols[2]: [flat[value_cols[2]].sum()],
    })
    all_rows = pd.concat([flat, sub_merchant, sub_wh, grand], ignore_index=True)

    def ordered_categories(series, tail_labels=("小计", "总计")):
        uniq = [x for x in series.dropna().unique().tolist() if x not in tail_labels]
        return pd.Categorical(series, categories=uniq + list(tail_labels), ordered=True)

    a = all_rows.copy()
    a["所属库房"] = ordered_categories(a["所属库房"])
    a["配送商户"] = ordered_categories(a["配送商户"])
    a["品种"] = ordered_categories(a["品种"])
    a = a.sort_values(["所属库房", "配送商户", "品种"])
    pivot_station = a.set_index(["所属库房", "配送商户", "品种"])
    pivot_station[value_cols] = pivot_station[value_cols].astype(float)
    p3 = os.path.join(outdir, f"【{period}】-{maketag}-By水站.xlsx")
    pivot_station.to_excel(p3, merge_cells=False)

    # ---- 最终：按品牌顺序重排 ----
    df1 = all_rows.copy()

    def norm(s):
        s = "" if pd.isna(s) else str(s).strip()
        return unicodedata.normalize("NFKC", s)

    for col in ["所属库房", "配送商户", "品种"]:
        df1[col] = df1[col].map(norm)

    def get_brand(x):
        x = str(x)
        if x in ("小计", "总计"):
            return x
        for b in BRANDS:
            if b in x:
                return b
        return "其他"

    df1["品牌"] = df1["品种"].map(get_brand)
    is_global = (df1["所属库房"] == "总计") & (df1["配送商户"] == "总计") & (df1["品种"] == "总计")
    is_wh_sub = df1["品种"].eq("小计") & df1["配送商户"].isin(["小计", "汇总"])
    is_shop_sub = df1["品种"].eq("小计") & ~is_wh_sub
    df1["层级序"] = np.select([is_global, is_wh_sub, is_shop_sub], [3, 2, 1], default=0).astype(int)

    def cat_tail(series, tails):
        tails = list(tails)
        uniq = [x for x in series.dropna().unique().tolist() if x not in tails]
        return pd.Categorical(series, categories=uniq + tails, ordered=True)

    df1["所属库房"] = cat_tail(df1["所属库房"], ["总计"])
    df1["配送商户"] = cat_tail(df1["配送商户"], ["小计", "汇总", "总计"])
    df1["品种"] = cat_tail(df1["品种"], ["小计", "总计"])
    df1 = df1.sort_values(["所属库房", "配送商户", "层级序", "品牌", "品种"]).reset_index(drop=True)
    df1 = pd.concat([df1.loc[~is_global], df1.loc[is_global]], ignore_index=True)
    df1 = df1.drop(columns=["层级序", "品牌"], errors="ignore")
    # 统一列顺序（供样式化最终表使用）
    df1 = df1[["所属库房", "配送商户", "品种", "出货数量", "应补货数量", "配送费合计金额"]]
    # 消除浮点尾差，保持与人工表一致
    for col in ["出货数量", "应补货数量", "配送费合计金额"]:
        df1[col] = df1[col].astype(float).round(2)
    return p2, p3, df1


def full_year_range(daterange):
    """'26.06.25-26.07.01' -> '2026.06.25-2026.07.01'。"""
    parts = daterange.split("-")
    return "-".join("20" + p if len(p.split(".")[0]) == 2 else p for p in parts)


def write_styled_final(df1, outdir, daterange, title, adjust=None, detail_sheets=None):
    """按人工参考文件 1:1 复刻的样式化最终结算表（10 列 + 标题块 + I/J 公式）。
    A-F=df1；G/H=差异核对调整（adjust 提供则填，否则留空）；I=E+G，J=F+H。
    adjust: dict[(所属库房,配送商户,品种)]=(补货数量差异,配送费差异)，负值。
    detail_sheets: [(sheet名, DataFrame)]，追加为额外工作表（差异明细/未抵扣）。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, Color

    adjust = adjust or {}

    F_TITLE = Font(name="Arial Narrow", size=11)
    F_TITLE_B = Font(name="Arial Narrow", size=11, bold=True)
    F_DATA = Font(name="Arial Narrow", size=11)
    F_BOLD = Font(name="Arial Narrow", size=11, bold=True)
    thin = Side(style="thin")
    BORDER_ALL = Border(top=thin, bottom=thin, left=thin, right=thin)
    CENTER = Alignment(horizontal="center", vertical="center")
    # 填充（复刻 3.2-3.8 人工参考的配色：灰阶递进 + 浅蓝点缀 + 黄色标最终列）
    def solid(color):
        return PatternFill(fill_type="solid", fgColor=color)
    FILL_TITLE = solid(Color(theme=4, tint=0.8))      # 标题块/以此列为最终结算/总计 浅蓝
    FILL_DIFF = solid(Color(theme=5, tint=0.8))       # G2/H2 本期差异数量 浅橙
    FILL_FINAL_HDR = solid(Color(rgb="FFFFFF00"))     # I3/J3 列头 黄色
    FILL_SHOP = solid(Color(theme=0, tint=-0.05))     # 商户小计 极浅灰
    FILL_WH = solid(Color(theme=0, tint=-0.15))       # 库房小计 浅灰
    FILL_TOTAL = FILL_TITLE                            # 总计 浅蓝（同标题）
    WIDTHS = {"A": 35.6, "B": 40.8, "C": 37.2, "D": 10.3, "E": 12.8,
              "F": 17.6, "G": 9.0, "H": 13.0, "I": 12.5, "J": 17.4}
    HEADERS = ["所属库房", "配送商户", "品种", "出货数量", "应补货数量",
               "配送费合计金额", "补货数量差异", "配送费差异", "应补货数量", "配送费合计金额"]

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for col, w in WIDTHS.items():
        ws.column_dimensions[col].width = w

    # 本期差异数量 = 有 G/H 调整的（明细）行数
    ndiff = sum(1 for v in adjust.values() if (v[0] or v[1]))
    # 逐级上卷：商户小计/库房小计/总计的 G/H = 其下明细之和，保证 I=E+G 各层自洽
    shop_gh, wh_gh, total_gh = {}, {}, [0.0, 0.0]
    for (kf, mer, pz), (g, h) in adjust.items():
        s = shop_gh.setdefault((kf, mer), [0.0, 0.0]); s[0] += g; s[1] += h
        w = wh_gh.setdefault(kf, [0.0, 0.0]); w[0] += g; w[1] += h
        total_gh[0] += g; total_gh[1] += h

    # 标题块
    ws["A1"] = "结算周期"; ws["A1"].font = F_TITLE; ws["A1"].alignment = CENTER; ws["A1"].fill = FILL_TITLE
    ws["B1"] = full_year_range(daterange); ws["B1"].font = F_TITLE_B; ws["B1"].alignment = CENTER; ws["B1"].fill = FILL_TITLE
    ws["G2"] = f"本期差异数量：{ndiff}"; ws["G2"].font = F_TITLE
    ws["G2"].fill = FILL_DIFF; ws["H2"].fill = FILL_DIFF
    ws.merge_cells("I2:J2")
    ws["I2"] = "以此列为最终结算"; ws["I2"].font = F_TITLE; ws["I2"].alignment = CENTER; ws["I2"].fill = FILL_TITLE

    # 列头（行3）：I/J 两列黄色高亮
    for j, name in enumerate(HEADERS, start=1):
        c = ws.cell(3, j, name)
        c.font = F_BOLD; c.border = BORDER_ALL; c.alignment = CENTER
        if j in (9, 10):
            c.fill = FILL_FINAL_HDR

    # 数据（行4起）
    for i, row in enumerate(df1.itertuples(index=False), start=4):
        merchant = str(row[1]); pinzhong = str(row[2])
        is_total = pinzhong == "总计"
        is_wh_sub = pinzhong == "小计" and merchant == "小计"
        is_shop_sub = pinzhong == "小计" and merchant != "小计"
        bold = is_total or pinzhong == "小计"
        font = F_BOLD if bold else F_DATA
        # 数值列四舍五入到 2 位，消除浮点尾差（88.39999→88.4）
        d = round(float(row[3]), 2); e = round(float(row[4]), 2); f = round(float(row[5]), 2)
        # G/H：差异核对调整，按层级取（明细/商户小计/库房小计/总计），逐级上卷
        if is_total:
            adj = tuple(total_gh)
        elif is_wh_sub:
            adj = tuple(wh_gh.get(row[0], (0.0, 0.0)))
        elif is_shop_sub:
            adj = tuple(shop_gh.get((row[0], row[1]), (0.0, 0.0)))
        else:
            adj = adjust.get((row[0], row[1], row[2]), (0.0, 0.0))
        g_val = round(adj[0], 2) or None
        h_val = round(adj[1], 2) or None
        vals = [row[0], row[1], row[2], d, e, f, g_val, h_val]
        for j, v in enumerate(vals, start=1):
            c = ws.cell(i, j, v)
            c.font = font
        ci = ws.cell(i, 9, f"=E{i}+G{i}"); ci.font = font
        cj = ws.cell(i, 10, f"=F{i}+H{i}"); cj.font = font
        # 行填充
        if is_total:
            for j in range(1, 11):
                ws.cell(i, j).fill = FILL_TOTAL
        elif is_wh_sub:
            for j in range(1, 11):
                ws.cell(i, j).fill = FILL_WH
        elif is_shop_sub:
            for j in range(2, 11):   # B:J，A(所属库房)不填
                ws.cell(i, j).fill = FILL_SHOP

    # 追加差异明细工作表（订单级证据 / 未抵扣差异）
    for sheet_name, sdf in (detail_sheets or []):
        if sdf is None or sdf.empty:
            continue
        sws = wb.create_sheet(title=sheet_name[:31])
        sws.append(list(sdf.columns))
        for _, r in sdf.iterrows():
            sws.append([None if pd.isna(v) else v for v in r.tolist()])
        for c in sws[1]:
            c.font = F_BOLD

    final_name = f"{title}{daterange}水站结算.xlsx"
    final_path = os.path.join(outdir, final_name)
    wb.save(final_path)
    return final_path, final_name


def load_diff(diff_dir):
    """读 diff.py 产出：返回 (adjust dict, detail_sheets list)。"""
    adjust = {}
    adj_p = os.path.join(diff_dir, "_diff_adjust.csv")
    if os.path.exists(adj_p):
        a = pd.read_csv(adj_p)
        for _, r in a.iterrows():
            adjust[(r["所属库房"], r["配送商户"], r["品种"])] = (
                float(r["补货数量差异"]), float(r["配送费差异"]))
    sheets = []
    order_p = os.path.join(diff_dir, "_diff_订单明细.csv")
    if os.path.exists(order_p):
        odf = pd.read_csv(order_p)
        if not odf.empty:
            sheets.append(("差异明细", odf))
    undedu_p = os.path.join(diff_dir, "_diff_未抵扣.csv")
    if os.path.exists(undedu_p):
        udf = pd.read_csv(undedu_p)
        if not udf.empty:
            sheets.append(("未抵扣差异", udf))
    return adjust, sheets


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", required=True, help="水站结算系统 根目录")
    ap.add_argument("--data", required=True, help="预处理好的干净 csv 路径（本期档案/清洗/）")
    ap.add_argument("--outdir", required=True,
                    help="产出目录。本期→本期档案/产出/；往期→本期档案/往期对比/<周期>/")
    ap.add_argument("--daterange", required=True, help="该期完整日期，如 26.04.23-26.04.29（用于最终表命名）")
    ap.add_argument("--period", default=None, help="结算周期短标签；默认取 data 文件名")
    ap.add_argument("--maketag", required=True, help="做表日，如 5.4")
    ap.add_argument("--title", default="【北京&天津】")
    ap.add_argument("--final", action="store_true",
                    help="仅本期加此开关：额外产出样式化最终结算表并拷入 最终汇总/")
    ap.add_argument("--diff-dir", default=None,
                    help="差异核对产出目录（含 _diff_adjust.csv 等）；提供则填 G/H 并附差异明细 sheet")
    args = ap.parse_args()

    if not is_valid_root(args.root):
        emit("FATAL", {"reason": "不是有效的结算根目录（缺 资源表/ 子文件夹）", "root": args.root})
        sys.exit(3)
    if not os.path.exists(args.data):
        emit("FATAL", {"reason": "本期数据文件不存在", "path": args.data})
        sys.exit(3)

    period = args.period or os.path.splitext(os.path.basename(args.data))[0]
    outdir = args.outdir

    df_raw = pd.read_csv(args.data)
    mendian, kufang, price, special, kufang_rule = load_resources(args.root)

    try:
        df = build_order_table(df_raw, mendian, kufang, price, special, kufang_rule, period)
    except pd.errors.MergeError as e:
        emit("FATAL", {"reason": "资源表存在重复键(m:1 校验失败)", "detail": str(e)})
        sys.exit(3)

    # 缺失诊断
    missing, passthrough_warn = diagnose_missing(df)
    os.makedirs(outdir, exist_ok=True)
    if missing is not None:
        blk_cols = [c for c in BLOCKING_COLS if c in df.columns]
        nan_path = os.path.join(outdir, "含有NaN的行.csv")
        df[df[blk_cols].isna().any(axis=1)].to_csv(nan_path, index=False, encoding="utf-8-sig")
        missing["含NaN行导出"] = nan_path
        emit("MISSING", missing)
        sys.exit(2)

    warns = validate_domains(df)
    if warns or passthrough_warn:
        emit("WARN", {"取值域异常": warns, "透传列空白(不阻断)": passthrough_warn})

    # 无空值 → 产出（订单统计 + 两张透视表；最终样式表仅本期）
    order_path = os.path.join(outdir, f"【{period}】-{args.maketag}-订单统计.csv")
    df.to_csv(order_path, index=False, encoding="utf-8-sig")
    p2, p3, df1 = make_pivots(
        df, outdir, period, args.maketag, args.title, args.daterange
    )

    final_path = copied = None
    if args.final:
        adjust, detail_sheets = {}, []
        if args.diff_dir:
            adjust, detail_sheets = load_diff(args.diff_dir)
        final_path, final_name = write_styled_final(
            df1, outdir, args.daterange, args.title, adjust=adjust, detail_sheets=detail_sheets)
        import shutil
        pool = final_pool_dir(args.root)
        os.makedirs(pool, exist_ok=True)
        copied = os.path.join(pool, final_name)
        shutil.copy2(final_path, copied)

    emit("DONE", {
        "本期最终表": bool(args.final),
        "订单统计": order_path,
        "By结算周期": p2,
        "By水站": p3,
        "最终结算表": final_path,
        "拷贝到最终汇总": copied,
        "总行数": int(len(df)),
        "配送费合计": float(df["配送费合计金额"].sum()),
        "出货数量合计": int(df["出货数量"].sum()),
        "应补货数量合计": float(df["应补货数量"].sum()),
    })
    sys.exit(0)


if __name__ == "__main__":
    main()
