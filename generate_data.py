#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
爱普生渠道销售数据仓库 Demo —— 造数与建仓脚本

做什么：
  1. 用真实公开型号建立 SKU 主数据、设备-耗材兼容映射、经销商与渠道维度
  2. 生成 12 个月的销售订单、库存快照、售后工单（模拟业务系统数据）
  3. 故意注入脏数据，供后续主数据治理与一致性校验演示
  4. 建成星型模型写入 SQLite，并导出 CSV 到 data/

只依赖 Python 标准库，不需要安装 pandas / faker。
运行：python generate_data.py
"""

import csv
import os
import random
import sqlite3
from datetime import date, timedelta

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
DB_PATH = os.path.join(BASE_DIR, "epson_demo.db")

random.seed(202604)

# ---------------------------------------------------------------------------
# 1. 主数据：型号来自爱普生公开在售产品，保证业务真实感
# ---------------------------------------------------------------------------
PRINTERS = [
    ("L3119", "L3119 墨仓式打印机", "打印机", 1299.0, "台"),
    ("L3153", "L3153 墨仓式打印机", "打印机", 1499.0, "台"),
    ("L805", "L805 墨仓式照片打印机", "打印机", 2399.0, "台"),
    ("L1800", "L1800 A3 墨仓式打印机", "打印机", 3299.0, "台"),
    ("CW-C6530P", "CW-C6530P 标签打印机", "打印机", 38600.0, "台"),
    ("LQ-595K", "LQ-595K 针式打印机", "打印机", 1899.0, "台"),
    ("LQ-590K", "LQ-590K 针式打印机", "打印机", 2099.0, "台"),
    ("M2148", "M2148 墨仓式一体机", "打印机", 1799.0, "台"),
    ("P708", "P708 照片打印机", "打印机", 4599.0, "台"),
]

CONSUMABLES = [
    ("009", "009 黑色颜料墨水", "墨水", 100.0, "瓶"),
    ("674", "674 六色墨水套装", "墨水", 90.0, "套"),
    ("003", "003 黑色墨水", "墨水", 48.0, "瓶"),
    ("002", "002 彩色墨水", "墨水", 55.0, "瓶"),
    ("004", "004 颜料墨水", "墨水", 60.0, "瓶"),
    ("S015337", "S015337 原装色带架", "色带", 39.0, "盒"),
]

# 设备与兼容耗材的映射：这是爱普生"硬件+耗材"业务的关键主数据
DEVICE_CONSUMABLE = {
    "L3119": ["003", "002"],
    "L3153": ["003", "002"],
    "L805": ["674"],
    "L1800": ["674"],
    "CW-C6530P": ["009"],
    "LQ-595K": ["S015337"],
    "LQ-590K": ["S015337"],
    "M2148": ["004"],
    "P708": ["009"],
}

DEALERS = [
    ("D001", "上海晨光办公", "华东", "A"),
    ("D002", "杭州文一科技", "华东", "B"),
    ("D003", "南京苏印办公", "华东", "B"),
    ("D004", "北京云祥鼎泰", "华北", "A"),
    ("D005", "天津鼎泰商贸", "华北", "C"),
    ("D006", "深圳零达时代", "华南", "A"),
    ("D007", "广州办公家", "华南", "B"),
    ("D008", "成都讯雷科技", "西南", "B"),
]

CHANNELS = [
    ("C1", "京东", "线上电商"),
    ("C2", "天猫", "线上电商"),
    ("C3", "微店", "线上电商"),
    ("C4", "线下分销", "线下分销"),
    ("C5", "行业销售", "行业销售"),
    ("C6", "重点项目", "重点项目"),
]

ISSUE_TYPES = ["无法开机", "打印偏色", "卡纸", "墨盒识别失败", "网络断连", "其他"]


def main():
    os.makedirs(DATA_DIR, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA foreign_keys = ON")
    cur = conn.cursor()

    # 清库重建
    for t in ["fact_service_ticket", "fact_inventory", "fact_sales_order",
              "bridge_device_consumable", "dim_date", "dim_channel",
              "dim_dealer", "dim_sku"]:
        cur.execute(f"DROP TABLE IF EXISTS {t}")

    # -----------------------------------------------------------------------
    # 2. 建星型模型
    # -----------------------------------------------------------------------
    cur.executescript("""
    CREATE TABLE dim_sku (
        sku_code TEXT PRIMARY KEY, sku_name TEXT, category TEXT,
        list_price REAL, unit TEXT
    );
    CREATE TABLE dim_dealer (
        dealer_id TEXT PRIMARY KEY, dealer_name TEXT, region TEXT, level TEXT
    );
    CREATE TABLE dim_channel (
        channel_id TEXT PRIMARY KEY, channel_name TEXT, channel_type TEXT
    );
    CREATE TABLE dim_date (
        date_key TEXT PRIMARY KEY, full_date TEXT, year INTEGER,
        month INTEGER, quarter INTEGER
    );
    CREATE TABLE bridge_device_consumable (
        device_model TEXT, consumable_code TEXT,
        PRIMARY KEY (device_model, consumable_code)
    );
    CREATE TABLE fact_sales_order (
        order_id TEXT PRIMARY KEY, date_key TEXT, sku_code TEXT,
        dealer_id TEXT, channel_id TEXT, qty INTEGER, amount REAL,
        order_type TEXT
    );
    CREATE TABLE fact_inventory (
        snapshot_date TEXT, sku_code TEXT, dealer_id TEXT,
        qty_on_hand INTEGER, safety_stock INTEGER
    );
    CREATE TABLE fact_service_ticket (
        ticket_id TEXT PRIMARY KEY, date_key TEXT, device_model TEXT,
        dealer_id TEXT, issue_type TEXT, status TEXT
    );
    """)

    cur.executemany("INSERT INTO dim_sku VALUES (?,?,?,?,?)", PRINTERS + CONSUMABLES)
    cur.executemany("INSERT INTO dim_dealer VALUES (?,?,?,?)", DEALERS)
    cur.executemany("INSERT INTO dim_channel VALUES (?,?,?)", CHANNELS)
    cur.executemany("INSERT INTO bridge_device_consumable VALUES (?,?)",
                    [(dev, c) for dev, cs in DEVICE_CONSUMABLE.items() for c in cs])

    # 日期维：2026 全年
    start = date(2026, 1, 1)
    dates = [(start + timedelta(days=i)) for i in range(365)]
    cur.executemany(
        "INSERT INTO dim_date VALUES (?,?,?,?,?)",
        [(x.strftime("%Y%m%d"), x.isoformat(), x.year, x.month, (x.month - 1) // 3 + 1)
         for x in dates],
    )

    # -----------------------------------------------------------------------
    # 3. 生成业务事实数据
    # -----------------------------------------------------------------------
    price_map = {s[0]: s[3] for s in PRINTERS + CONSUMABLES}
    all_skus = list(price_map.keys())
    printer_codes = [s[0] for s in PRINTERS]
    consumable_codes = [s[0] for s in CONSUMABLES]

    orders = []
    for i in range(1, 6001):
        day = random.choice(dates)
        # 耗材订单占比约 45%，体现"硬件+耗材"模式
        sku = random.choice(consumable_codes) if random.random() < 0.45 else random.choice(printer_codes)
        dealer = random.choice(DEALERS)[0]
        channel = random.choice(CHANNELS)[0]
        qty = random.randint(1, 20) if sku in printer_codes else random.randint(1, 120)
        amount = round(qty * price_map[sku] * random.uniform(0.85, 1.0), 2)
        orders.append((f"SO{i:06d}", day.strftime("%Y%m%d"), sku, dealer, channel,
                       qty, amount, "销售"))

    # 注入脏数据：退货负数订单（口径冲突的真实来源）
    for i in range(1, 16):
        day = random.choice(dates)
        sku = random.choice(all_skus)
        orders.append((f"RT{i:06d}", day.strftime("%Y%m%d"), sku,
                       random.choice(DEALERS)[0], random.choice(CHANNELS)[0],
                       -random.randint(1, 5), -round(price_map[sku] * random.randint(1, 5), 2),
                       "退货"))
    cur.executemany("INSERT INTO fact_sales_order VALUES (?,?,?,?,?,?,?,?)", orders)

    inv = []
    for month in range(1, 13):
        for sku in all_skus:
            for dealer in DEALERS:
                safety = random.randint(20, 60)
                qty = random.randint(0, 200)
                inv.append((f"2026-{month:02d}-28", sku, dealer[0], qty, safety))
    cur.executemany("INSERT INTO fact_inventory VALUES (?,?,?,?,?)", inv)

    tickets = []
    for i in range(1, 501):
        day = random.choice(dates)
        tickets.append((f"TK{i:05d}", day.strftime("%Y%m%d"),
                        random.choice(printer_codes), random.choice(DEALERS)[0],
                        random.choice(ISSUE_TYPES), random.choice(["已关闭", "处理中"])))
    cur.executemany("INSERT INTO fact_service_ticket VALUES (?,?,?,?,?,?)", tickets)

    conn.commit()

    # -----------------------------------------------------------------------
    # 4. 导出 CSV（模拟从业务系统抽出的原始数据）
    # -----------------------------------------------------------------------
    for table in ["dim_sku", "dim_dealer", "dim_channel", "bridge_device_consumable",
                  "fact_sales_order", "fact_inventory", "fact_service_ticket"]:
        cur.execute(f"SELECT * FROM {table}")
        cols = [c[0] for c in cur.description]
        with open(os.path.join(DATA_DIR, f"{table}.csv"), "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(cols)
            w.writerows(cur.fetchall())

    # -----------------------------------------------------------------------
    # 5. 数据质量体检：把脏数据显式找出来，作为治理对象
    # -----------------------------------------------------------------------
    checks = []
    cur.execute("SELECT COUNT(*) FROM fact_sales_order")
    checks.append(("订单总行数", cur.fetchone()[0]))
    cur.execute("SELECT COUNT(*) FROM fact_sales_order WHERE amount < 0")
    checks.append(("负数退货订单", cur.fetchone()[0]))
    cur.execute("SELECT COUNT(DISTINCT region) FROM dim_dealer")
    checks.append(("区域命名种类", cur.fetchone()[0]))
    cur.execute("""SELECT COUNT(*) FROM fact_sales_order f
                   LEFT JOIN dim_sku s ON f.sku_code = s.sku_code
                   WHERE s.sku_code IS NULL""")
    checks.append(("孤儿订单（SKU 不存在）", cur.fetchone()[0]))

    print("=" * 52)
    print("  爱普生渠道数仓 Demo —— 造数完成")
    print("=" * 52)
    for k, v in checks:
        print(f"  {k:<20} {v:>8}")
    print(f"\n  数据库: {DB_PATH}")
    print(f"  CSV 目录: {DATA_DIR}")
    print("  下一步: python query_agent.py")
    print("=" * 52)

    # -----------------------------------------------------------------------
    # 6. 导出看板指标：HTML 页面直接读取，保证展示数字与数仓结果一致
    # -----------------------------------------------------------------------
    import json

    def one(sql):
        return cur.execute(sql).fetchone()

    total_amount, sales_orders = one(
        "SELECT ROUND(SUM(amount),2), COUNT(*) FROM fact_sales_order WHERE order_type='销售'")
    all_orders = one("SELECT COUNT(*) FROM fact_sales_order")[0]
    returns = one("SELECT COUNT(*) FROM fact_sales_order WHERE order_type='退货'")[0]
    consumable_orders, consumable_rate = one("""
        SELECT SUM(CASE WHEN s.category IN ('墨水','色带') THEN 1 ELSE 0 END),
               ROUND(100.0*SUM(CASE WHEN s.category IN ('墨水','色带') THEN 1 ELSE 0 END)/COUNT(*),2)
        FROM fact_sales_order f JOIN dim_sku s ON f.sku_code=s.sku_code
        WHERE f.order_type='销售'""")
    l3119 = one("""SELECT SUM(qty), ROUND(SUM(amount),2) FROM fact_sales_order
                   WHERE sku_code='L3119' AND order_type='销售'""")
    alert_count = one("SELECT COUNT(*) FROM fact_inventory WHERE qty_on_hand<safety_stock")[0]
    sku_count = one("SELECT COUNT(*) FROM dim_sku")[0]
    mapping_count = one("SELECT COUNT(*) FROM bridge_device_consumable")[0]
    dec_orders = one("SELECT COUNT(*) FROM fact_sales_order WHERE date_key LIKE '202612%'")[0]

    monthly = cur.execute("""SELECT substr(date_key,5,2) m, ROUND(SUM(amount)/10000,1)
        FROM fact_sales_order WHERE order_type='销售'
        GROUP BY substr(date_key,5,2) ORDER BY m""").fetchall()
    channels = cur.execute("""SELECT c.channel_name, ROUND(SUM(f.amount),2),
        ROUND(100.0*SUM(f.amount)/(SELECT SUM(amount) FROM fact_sales_order WHERE order_type='销售'),1)
        FROM fact_sales_order f JOIN dim_channel c ON f.channel_id=c.channel_id
        WHERE f.order_type='销售' GROUP BY c.channel_name ORDER BY 2 DESC""").fetchall()
    consumables_top = cur.execute("""SELECT s.sku_name, COUNT(*) FROM fact_sales_order f
        JOIN dim_sku s ON f.sku_code=s.sku_code
        WHERE f.order_type='销售' AND s.category IN ('墨水','色带')
        GROUP BY s.sku_name ORDER BY 2 DESC LIMIT 5""").fetchall()
    alerts = cur.execute("""SELECT i.sku_code, s.sku_name, d.dealer_name,
        i.qty_on_hand, i.safety_stock FROM fact_inventory i
        JOIN dim_sku s ON i.sku_code=s.sku_code
        JOIN dim_dealer d ON i.dealer_id=d.dealer_id
        WHERE i.qty_on_hand<i.safety_stock
        ORDER BY (i.safety_stock-i.qty_on_hand) DESC LIMIT 3""").fetchall()
    tickets = cur.execute("""SELECT issue_type, status, COUNT(*) FROM fact_service_ticket
        GROUP BY issue_type, status ORDER BY 3 DESC LIMIT 3""").fetchall()

    payload = {
        "total_amount": total_amount, "sales_orders": sales_orders,
        "all_orders": all_orders, "returns": returns,
        "consumable_orders": consumable_orders, "consumable_rate": consumable_rate,
        "l3119_qty": l3119[0], "l3119_amount": l3119[1],
        "alert_count": alert_count, "sku_count": sku_count,
        "mapping_count": mapping_count, "dec_orders": dec_orders,
        "monthly": [{"month": m, "amount": a} for m, a in monthly],
        "channels": [{"name": n, "amount": a, "pct": p} for n, a, p in channels],
        "consumables_top": [{"name": n, "orders": c} for n, c in consumables_top],
        "alerts": [{"sku": s, "name": n, "dealer": d, "qty": q, "safety": sf}
                   for s, n, d, q, sf in alerts],
        "tickets": [{"issue": t, "status": st, "cnt": c} for t, st, c in tickets],
    }
    with open(os.path.join(BASE_DIR, "demo_data.js"), "w", encoding="utf-8") as f:
        f.write("window.DEMO_DATA = " + json.dumps(payload, ensure_ascii=False, indent=2) + ";\n")
    print(f"\n  看板指标已导出: {os.path.join(BASE_DIR, 'demo_data.js')}")

    conn.close()


if __name__ == "__main__":
    main()
