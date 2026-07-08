#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
原始订单 excel → 干净 csv 预处理（Part0），归档到「本期」档案。

一次结算 = 一个本期（最新一周）+ 往期若干周（差异核对用）。待结算/ 里的所有 excel
都属于同一次结算：结束日期最晚的是【本期】，其余是【往期】。全部归档到 **同一个**
以本期命名的档案文件夹：
  结算档案/<本期daterange>/原始/   ← 所有原始 excel（本期+往期）
  结算档案/<本期daterange>/清洗/   ← 所有干净 csv

每个 excel（读第一个 sheet「订单统计」）依次：
  0) 配送商户列 ffill 填充（等价 WPS「取消合并并填充」）
  1) 删商品编号为空的行（空桶/电子水票）——报告被删商品名供人工确认
  2) 删辅助标记非空的行（取消/退款）
  3) 删商品名称含“京觅”的行
  4) 按 列模板.csv 裁剪列
向 stdout 打印 <<<PREPROCESS>>> 块，标明本期 / 往期及各自清洗 csv 路径。
"""
import argparse
import glob
import os
import shutil
import sys

import pandas as pd

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import (  # noqa: E402
    emit, res_path, inbox_dir, archive_dir, is_valid_root,
    derive_daterange, ARCH_RAW, ARCH_CLEAN,
)

FILL_COLS = ["配送商户", "订单号"]   # 订单级合并列，转 csv 前 ffill 填充
AUX_COL = "辅助标记"
NAME_COL = "商品名称"
CODE_COL = "商品编号"
JINGMI = "京觅"


def read_keep_cols(root):
    p = res_path(root, "列模板")
    if not os.path.exists(p):
        emit("FATAL", {"reason": "找不到 资源表/列模板.csv", "path": p})
        sys.exit(3)
    return list(pd.read_csv(p, nrows=0).columns)


def clean_frame(path, keep_cols):
    """读取并清洗一个 excel，返回 (裁剪后df, 小结dict) 或 (None, 错误dict)。"""
    df = pd.read_excel(path, sheet_name=0)
    n_in = len(df)
    for col in keep_cols + [AUX_COL]:
        if col not in df.columns:
            return None, {"文件": os.path.basename(path), "错误": f"缺少列「{col}」，请检查原始表格式"}
    for fc in FILL_COLS:
        if fc in df.columns:
            df[fc] = df[fc].ffill()
    code_blank = df[CODE_COL].isna() | (df[CODE_COL].astype(str).str.strip() == "")
    deleted_blank = df.loc[code_blank, NAME_COL].value_counts().to_dict() if code_blank.any() else {}
    df = df[~code_blank]
    aux_nonblank = df[AUX_COL].notna() & (df[AUX_COL].astype(str).str.strip() != "")
    n_aux = int(aux_nonblank.sum())
    df = df[~aux_nonblank]
    jingmi = df[NAME_COL].astype(str).str.contains(JINGMI, na=False)
    n_jingmi = int(jingmi.sum())
    df = df[~jingmi]
    out = df[keep_cols].copy()
    out[CODE_COL] = pd.to_numeric(out[CODE_COL], errors="coerce").astype("Int64")
    summary = {
        "原始行": n_in, "删_商品编号空白": int(sum(deleted_blank.values())),
        "删_商品编号空白_商品名称": deleted_blank, "删_辅助标记非空": n_aux,
        "删_京觅": n_jingmi, "输出行": len(out),
    }
    return out, summary


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", required=True, help="水站结算系统 根目录")
    ap.add_argument("--year", required=True, help="年份前缀，如 26（用于生成 daterange）")
    ap.add_argument("--input", default=None,
                    help="覆盖默认输入；默认处理 <root>/待结算/ 下所有 xlsx")
    ap.add_argument("--keep-raw", action="store_true", help="归档时拷贝而非移动原件")
    args = ap.parse_args()

    if not is_valid_root(args.root):
        emit("FATAL", {"reason": "不是有效的结算根目录（缺 资源表/ 子文件夹）", "root": args.root})
        sys.exit(3)

    keep_cols = read_keep_cols(args.root)
    src = args.input or inbox_dir(args.root)
    if os.path.isdir(src):
        files = sorted(f for f in glob.glob(os.path.join(src, "*.xlsx"))
                       if not os.path.basename(f).startswith("~$"))
    elif os.path.isfile(src):
        files = [src]
    else:
        emit("FATAL", {"reason": "输入路径不存在", "path": src}); sys.exit(3)
    if not files:
        emit("PREPROCESS", {"文件数": 0, "结果": [], "提示": f"{src} 里没有待处理的 xlsx"})
        sys.exit(0)

    # 逐个推断周期/daterange
    metas = []
    for f in files:
        period = os.path.splitext(os.path.basename(f))[0]
        dr = derive_daterange(period, args.year)
        if dr is None:
            emit("FATAL", {"reason": f"无法从文件名「{period}」推断日期范围（跨年周期请手动指定）",
                           "文件": os.path.basename(f)})
            sys.exit(3)
        metas.append({"文件": f, "周期": period, "daterange": dr, "结束日": dr.split("-")[1]})

    # 本期 = 结束日期最晚；其余为往期
    benqi = max(metas, key=lambda m: m["结束日"])
    archive = archive_dir(args.root, benqi["daterange"])
    raw_dir = os.path.join(archive, ARCH_RAW)
    clean_dir = os.path.join(archive, ARCH_CLEAN)
    os.makedirs(raw_dir, exist_ok=True)
    os.makedirs(clean_dir, exist_ok=True)

    results = []
    for meta in metas:
        out, summary = clean_frame(meta["文件"], keep_cols)
        if out is None:
            results.append(summary); continue
        clean_path = os.path.join(clean_dir, meta["周期"] + ".csv")
        out.to_csv(clean_path, index=False, encoding="utf-8-sig")
        raw_dest = os.path.join(raw_dir, os.path.basename(meta["文件"]))
        try:
            if args.keep_raw:
                if os.path.abspath(meta["文件"]) != os.path.abspath(raw_dest):
                    shutil.copy2(meta["文件"], raw_dest)
            else:
                shutil.move(meta["文件"], raw_dest)
        except Exception as e:
            summary["错误"] = f"归档原件失败: {e}"
        results.append({
            "文件": os.path.basename(meta["文件"]), "周期": meta["周期"],
            "daterange": meta["daterange"],
            "角色": "本期" if meta is benqi else "往期",
            "清洗csv": clean_path, "原件归档": raw_dest, **summary,
        })

    errs = [r for r in results if "错误" in r]
    emit("PREPROCESS", {
        "本期档案": archive,
        "本期daterange": benqi["daterange"],
        "本期周期": benqi["周期"],
        "往期周期": [m["周期"] for m in metas if m is not benqi],
        "保留列": keep_cols,
        "文件数": len(files),
        "结果": results,
    })
    sys.exit(3 if errs else 0)


if __name__ == "__main__":
    main()
