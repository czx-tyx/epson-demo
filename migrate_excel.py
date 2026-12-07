#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel → 数据仓库 迁移脚本（最近10天爱普生渠道销售数据）

迁移链路（对应阿里云 DataWorks + MaxCompute 的真实流程）：
  源 Excel
    → ODS 贴源层：原样落地，不清洗，记录原始脏数据
    → DWD 明细层：清洗转换（日期归一、金额去符号、型号去空格、区域统一、剔除小计空行）
    → DWS 汇总层：按日/按渠道/按品类聚合，形成可分析指标
    → 一致性校验：源 vs ODS vs DWD 三层对账
    → 导出迁移报告（CSV + 控制台）

依赖：openpyxl（pip install openpyxl）
运行：python migrate_excel.py
"""

import csv
import os
import re
import sqlite3
from datetime import date, timedelta

from openpyxl import load_workbook

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE_DIR, "source_excel", "爱普生渠道销售_最近10天_20261128-20261207.xlsx")
DB = os.path.join(BASE_DIR, "migrated.db")
REPORT_DIR = os.path.join(BASE_DIR, "migration_report")
os.makedirs(REPORT_DIR, exist_ok=True)

EXCEL_EPOCH = date(1899, 12, 30)
REGION_MAP = {"华东区": "华东", "华北区": "华北", "华南区": "华南", "西南区": "西南"}


def log(stage, msg):
    print(f"[{stage:<10}] {msg}")


def parse_date(v):
    """把三种日期格式统一成 YYYY-MM-DD"""
    if isinstance(v, (int, float)):
        return (EXCEL_EPOCH + timedelta(days=int(v))).isoformat()
    s = str(v).strip().replace("/", "-")
    m = re.match(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    return None


def parse_money(v):
    """去 ¥ 和千分位，转成 float"""
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("¥", "").replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return None


def main():
    if not os.path.exists(SRC):
        log("ERROR", f"找不到源文件，请先运行 python generate_excel.py")
        return

    conn = sqlite3.connect(DB)
    cur = conn.cursor()
    for t in ["ods_order", "ods_inventory", "dwd_order", "dws_daily", "dws_channel", "check_result"]:
        cur.execute(f"DROP TABLE IF EXISTS {t}")

    # ==================================================================
    # 1. ODS 贴源层：原样落地，不清洗
    # ==================================================================
    log("ODS", "读取 Excel 并原样落地（不做任何清洗）...")
    wb = load_workbook(SRC, data_only=True)

    cur.execute("""CREATE TABLE ods_order (
        src_row INTEGER, order_id TEXT, order_date TEXT, sku TEXT, qty TEXT,
        price TEXT, amount TEXT, dealer TEXT, region TEXT, channel TEXT,
        raw_json TEXT)""")
    cur.execute("""CREATE TABLE ods_inventory (
        src_row INTEGER, snap_date TEXT, sku TEXT, dealer TEXT,
        qty_on_hand TEXT, safety_stock TEXT)""")

    ws = wb["订单明细"]
    ods_rows = []
    for r in range(3, ws.max_row + 1):
        vals = [ws.cell(row=r, column=c).value for c in range(1, 10)]
        if all(v is None for v in vals):
            continue
        import json
        cur.execute("INSERT INTO ods_order VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                    [r] + [str(v) if v is not None else None for v in vals] +
                    [json.dumps([str(v) if v is not None else None for v in vals], ensure_ascii=False)])
        ods_rows.append(vals)
    log("ODS", f"订单明细落地 {len(ods_rows)} 行（含脏数据与小计行）")

    ws2 = wb["库存快照"]
    inv_rows = []
    for r in range(3, ws2.max_row + 1):
        vals = [ws2.cell(row=r, column=c).value for c in range(1, 6)]
        if all(v is None for v in vals):
            continue
        cur.execute("INSERT INTO ods_inventory VALUES (?,?,?,?,?,?)",
                    [r] + [str(v) if v is not None else None for v in vals])
        inv_rows.append(vals)
    log("ODS", f"库存快照落地 {len(inv_rows)} 行")

    # 主数据字典
    ws3 = wb["经销商字典"]
    dealer_region = {}
    for r in range(3, ws3.max_row + 1):
        name = ws3.cell(row=r, column=2).value
        region = ws3.cell(row=r, column=3).value
        if name:
            dealer_region[str(name).strip()] = str(region).strip()
    ws4 = wb["SKU主数据"]
    sku_master = {}
    for r in range(3, ws4.max_row + 1):
        code = ws4.cell(row=r, column=1).value
        cat = ws4.cell(row=r, column=3).value
        price = ws4.cell(row=r, column=4).value
        if code:
            sku_master[str(code).strip()] = (str(cat).strip(), float(price))

    # ==================================================================
    # 2. DWD 明细层：清洗转换
    # ==================================================================
    log("DWD", "开始清洗：日期归一 / 金额去符号 / 型号去空格 / 区域统一 / 剔除小计...")
    cur.execute("""CREATE TABLE dwd_order (
        order_id TEXT PRIMARY KEY, order_date TEXT, sku_code TEXT, category TEXT,
        qty INTEGER, unit_price REAL, amount REAL, dealer TEXT, region TEXT,
        channel TEXT, src_row INTEGER)""")

    stats = {"total": 0, "subtotal_skipped": 0, "blank_skipped": 0,
             "date_fixed": 0, "money_fixed": 0, "sku_fixed": 0, "region_fixed": 0}
    dwd_rows = []
    for r in range(3, ws.max_row + 1):
        vals = [ws.cell(row=r, column=c).value for c in range(1, 10)]
        oid, odate, sku, qty, price, amount, dealer, region, channel = vals

        # 剔除空行、小计行、合计行
        if oid is None or str(oid).strip() == "":
            stats["blank_skipped"] += 1
            continue
        if "小计" in str(oid) or "合计" in str(oid):
            stats["subtotal_skipped"] += 1
            continue

        raw_oid = str(oid).strip()
        raw_date = str(odate)
        raw_sku = str(sku).strip() if sku else ""
        raw_amount = str(amount)
        raw_region = str(region).strip() if region else ""

        d = parse_date(odate)
        if d and d != raw_date:
            stats["date_fixed"] += 1
        a = parse_money(amount)
        if a is not None and raw_amount != str(a):
            stats["money_fixed"] += 1
        code = raw_sku.upper()
        if raw_sku != code:
            stats["sku_fixed"] += 1
        reg = REGION_MAP.get(raw_region, raw_region)
        if reg != raw_region:
            stats["region_fixed"] += 1

        # 用主数据补全品类和标准价
        cat, std_price = sku_master.get(code, ("未知", 0.0))
        # 用经销商字典纠正区域
        reg = dealer_region.get(str(dealer).strip() if dealer else "", reg)

        cur.execute("INSERT INTO dwd_order VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                    (raw_oid, d, code, cat, int(qty) if qty else 0,
                     parse_money(price) or std_price, a,
                     str(dealer).strip() if dealer else "", reg,
                     str(channel).strip() if channel else "", r))
        dwd_rows.append((raw_oid, d, code, cat, int(qty) if qty else 0, a, reg))
        stats["total"] += 1

    log("DWD", f"清洗后有效订单 {stats['total']} 行")
    log("DWD", f"  剔除空行 {stats['blank_skipped']} / 小计行 {stats['subtotal_skipped']}")
    log("DWD", f"  修正日期 {stats['date_fixed']} / 金额 {stats['money_fixed']} / 型号 {stats['sku_fixed']} / 区域 {stats['region_fixed']}")

    # ==================================================================
    # 3. DWS 汇总层
    # ==================================================================
    log("DWS", "构建日汇总与渠道汇总...")
    cur.execute("""CREATE TABLE dws_daily AS
        SELECT order_date, COUNT(*) AS order_cnt, SUM(qty) AS total_qty,
               ROUND(SUM(amount),2) AS total_amount
        FROM dwd_order GROUP BY order_date ORDER BY order_date""")
    cur.execute("""CREATE TABLE dws_channel AS
        SELECT channel, category, COUNT(*) AS order_cnt,
               ROUND(SUM(amount),2) AS total_amount
        FROM dwd_order GROUP BY channel, category ORDER BY total_amount DESC""")

    # ==================================================================
    # 4. 一致性校验
    # ==================================================================
    log("CHECK", "执行三层一致性校验...")
    cur.execute("CREATE TABLE check_result (layer TEXT, item TEXT, src TEXT, dst TEXT, result TEXT)")

    checks = []
    # 数据层：Excel 原始行数 vs ODS
    checks.append(("数据层", "ODS落地行数", str(len(ods_rows)),
                   str(cur.execute("SELECT COUNT(*) FROM ods_order").fetchone()[0])))
    # 数据层：有效订单数
    checks.append(("数据层", "有效订单行数", str(stats["total"]),
                   str(cur.execute("SELECT COUNT(*) FROM dwd_order").fetchone()[0])))

    # 逻辑层：源 Excel 有效金额合计（用 Python 重新算一遍）vs DWD
    src_amount = 0.0
    for vals in ods_rows:
        oid, _, _, _, _, amount, *_ = vals
        if oid is None or "小计" in str(oid):
            continue
        a = parse_money(amount)
        if a:
            src_amount += a
    dwd_amount = cur.execute("SELECT ROUND(SUM(amount),2) FROM dwd_order").fetchone()[0]
    checks.append(("逻辑层", "订单金额合计", f"{src_amount:,.2f}", f"{dwd_amount:,.2f}"))

    # 呈现层：日汇总金额 = DWD 明细金额
    daily_amount = cur.execute("SELECT ROUND(SUM(total_amount),2) FROM dws_daily").fetchone()[0]
    checks.append(("呈现层", "日汇总 vs 明细金额", f"{dwd_amount:,.2f}", f"{daily_amount:,.2f}"))

    for layer, item, src_v, dst_v in checks:
        ok = src_v == dst_v
        cur.execute("INSERT INTO check_result VALUES (?,?,?,?,?)",
                    (layer, item, src_v, dst_v, "PASS" if ok else "FAIL"))
        log("CHECK", f"  {layer} {item}: {src_v} vs {dst_v} → {'PASS' if ok else 'FAIL'}")

    conn.commit()

    # ==================================================================
    # 5. 导出迁移报告
    # ==================================================================
    with open(os.path.join(REPORT_DIR, "一致性校验报告.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["层级", "校验项", "源端值", "目标端值", "结果"])
        w.writerows(checks)

    with open(os.path.join(REPORT_DIR, "DWD清洗后明细.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["订单编号", "日期", "SKU", "品类", "数量", "金额", "区域"])
        w.writerows(dwd_rows)

    with open(os.path.join(REPORT_DIR, "数据质量修复统计.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["修复项", "数量"])
        w.writerows(stats.items())

    print("\n" + "=" * 58)
    print("  迁移完成")
    print("=" * 58)
    print(f"  目标数仓: {DB}")
    print(f"  报告目录: {REPORT_DIR}")
    all_pass = all(str(c[2]) == str(c[3]) for c in checks)
    print(f"  校验结果: {len(checks)} 项" + ("全部 PASS" if all_pass else "存在 FAIL，请检查"))
    print("=" * 58)

    conn.close()


if __name__ == "__main__":
    main()
