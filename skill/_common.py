# -*- coding: utf-8 -*-
"""水站结算系统 —— 共享路径规范与工具。"""
import json
import os
import re

# 目录规范（相对根目录）
RES_SUBDIR = "资源表"
INBOX_SUBDIR = "待结算"
ARCHIVE_SUBDIR = "结算档案"
FINAL_POOL_SUBDIR = "最终汇总"

# 资源表文件名
RES_FILES = {
    "门店列表": "门店列表.csv",
    "水站库房": "水站-库房索引表.csv",
    "配送费标准": "新配送费标准.csv",
    "特殊规则": "特殊配送规则.csv",
    "库房规则": "库房规则.csv",
    "列模板": "列模板.csv",
}

# 本期档案内的子层（一个档案文件夹 = 一次本期结算，含本期+往期共 4 份数据）
ARCH_RAW = "原始"        # 4 个原始 excel
ARCH_CLEAN = "清洗"      # 4 个清洗 csv
ARCH_OUT = "产出"        # 本期产出：订单统计+By结算周期+By水站+最终表
ARCH_COMPARE = "往期对比"  # 往期 3 期的 订单统计+By水站（差异核对备料）


def res_dir(root):
    return os.path.join(root, RES_SUBDIR)


def res_path(root, key):
    return os.path.join(res_dir(root), RES_FILES[key])


def inbox_dir(root):
    return os.path.join(root, INBOX_SUBDIR)


def archive_dir(root, daterange):
    return os.path.join(root, ARCHIVE_SUBDIR, daterange)


def final_pool_dir(root):
    return os.path.join(root, FINAL_POOL_SUBDIR)


LEDGER_NAME = "差异核对台账.xlsx"


def ledger_path(root):
    return os.path.join(root, LEDGER_NAME)


def is_valid_root(root):
    """靠「资源表/」子文件夹认根目录。"""
    return os.path.isdir(res_dir(root))


def emit(kind, payload):
    print(f"<<<{kind}>>>")
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    print(f"<<<END_{kind}>>>")


def derive_daterange(period, year):
    """'6.4-6.10' + '26' -> '26.06.04-26.06.10'（补零、加年份前缀）。
    跨年周期（如 12.29-1.4）无法从单一 year 推断，返回 None 由上层处理。"""
    m = re.match(r"^\s*(\d{1,2})\.(\d{1,2})\s*-\s*(\d{1,2})\.(\d{1,2})\s*$", str(period))
    if not m:
        return None
    m1, d1, m2, d2 = (int(x) for x in m.groups())
    y = str(year).strip()
    start = f"{y}.{m1:02d}.{d1:02d}"
    end = f"{y}.{m2:02d}.{d2:02d}"
    return f"{start}-{end}"
