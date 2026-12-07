#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
生成爱普生渠道销售「最近10天」Excel 源数据

模拟真实业务人员从各系统导出的 Excel，故意保留这些脏数据特征：
  1. 第 1 行是大标题（合并单元格），第 2 行才是表头
  2. 日期混用 2026/11/28、2026-11-28、Excel 日期序列号三种格式
  3. 金额带 ¥ 符号和千分位逗号
  4. 产品型号前后带空格、大小写不一
  5. 区域命名不统一（华东 / 华东区）
  6. 中间夹空行和小计行
  7. 多个 sheet：订单明细、库存快照、SKU主数据、经销商字典

时间范围：最近 10 天（2026-11-28 ~ 2026-12-07）
依赖：openpyxl（pip install openpyxl）
运行：python generate_excel.py
"""

import os
import random
from datetime import date, timedelta

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.join(BASE_DIR, "source_excel")
os.makedirs(OUT_DIR, exist_ok=True)
OUT_FILE = os.path.join(OUT_DIR, "爱普生渠道销售_最近10天_20261128-20261207.xlsx")

random.seed(1228)

TITLE_FILL = PatternFill("solid", fgColor="1F4E79")
HEAD_FILL = PatternFill("solid", fgColor="D9E1F2")
SUB_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

SKUS = [
    ("L3119", "L3119 墨仓式打印机", "打印机", 1299.0),
    ("L3153", "L3153 墨仓式打印机", "打印机", 1499.0),
    ("L805", "L805 墨仓式照片打印机", "打印机", 2399.0),
    ("CW-C6530P", "CW-C6530P 标签打印机", "打印机", 38600.0),
    ("LQ-595K", "LQ-595K 针式打印机", "打印机", 1899.0),
    ("003", "003 黑色墨水", "墨水", 48.0),
    ("674", "674 六色墨水套装", "墨水", 90.0),
    ("009", "009 黑色颜料墨水", "墨水", 100.0),
    ("002", "002 彩色墨水", "墨水", 55.0),
    ("S015337", "S015337 原装色带架", "色带", 39.0),
]

DEALERS = [
    ("D001", "上海晨光办公", "华东"),
    ("D002", "杭州文一科技", "华东"),
    ("D004", "北京云祥鼎泰", "华北"),
    ("D006", "深圳零达时代", "华南"),
    ("D008", "成都讯雷科技", "西南"),
]

CHANNELS = ["京东", "天猫", "线下分销", "行业销售", "重点项目"]

# 最近 10 天
DAYS = [date(2026, 11, 28) + timedelta(days=i) for i in range(10)]

# Excel 日期序列号基准（1900-01-01 = 1，含 1900 闰年 bug 偏移）
EXCEL_EPOCH = date(1899, 12, 30)


def style_title(ws, cell_range, text):
    ws.merge_cells(cell_range)
    c = ws[cell_range.split(":")[0]]
    c.value = text
    c.font = Font(bold=True, size=14, color="FFFFFF")
    c.fill = TITLE_FILL
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[c.row].height = 26


def style_header(ws, row, ncol):
    for col in range(1, ncol + 1):
        c = ws.cell(row=row, column=col)
        c.font = Font(bold=True)
        c.fill = HEAD_FILL
        c.border = BORDER
        c.alignment = Alignment(horizontal="center")


def messy_date(d, idx):
    """三种日期格式混用，模拟人工录入"""
    mode = idx % 3
    if mode == 0:
        return d.strftime("%Y/%m/%d")
    if mode == 1:
        return d.strftime("%Y-%m-%d")
    return (d - EXCEL_EPOCH).days  # Excel 日期序列号


def messy_model(code):
    """型号前后空格 / 大小写不一"""
    r = random.random()
    if r < 0.15:
        return " " + code
    if r < 0.25:
        return code + " "
    if r < 0.30:
        return code.lower()
    return code


def messy_region(region):
    """区域命名不统一"""
    return region + "区" if random.random() < 0.25 else region


def main():
    wb = Workbook()

    # ------------------------------------------------------------------
    # Sheet 1: 订单明细 —— 最脏的一张表
    # ------------------------------------------------------------------
    ws = wb.active
    ws.title = "订单明细"
    style_title(ws, "A1:I1", "爱普生中国 · 渠道销售订单明细（2026/11/28 - 2026/12/07）")
    headers = ["订单编号", "下单日期", "产品型号", "数量", "单价(元)",
               "订单金额", "经销商", "所属区域", "销售渠道"]
    for j, h in enumerate(headers, 1):
        ws.cell(row=2, column=j, value=h)
    style_header(ws, 2, len(headers))

    price_map = {s[0]: s[3] for s in SKUS}
    row = 3
    order_no = 1
    for d in DAYS:
        for _ in range(random.randint(14, 22)):
            code = random.choice(list(price_map.keys()))
            qty = random.randint(1, 8) if code in price_map and price_map[code] > 1000 else random.randint(1, 30)
            price = price_map[code]
            amount = round(qty * price * random.uniform(0.88, 1.0), 2)
            dealer = random.choice(DEALERS)

            vals = [
                f"SO2026{order_no:05d}",
                messy_date(d, order_no),
                messy_model(code),
                qty,
                price,
                f"¥{amount:,.2f}",           # 带货币符号和千分位
                dealer[1],
                messy_region(dealer[2]),
                random.choice(CHANNELS),
            ]
            for j, v in enumerate(vals, 1):
                c = ws.cell(row=row, column=j, value=v)
                c.border = BORDER
            row += 1
            order_no += 1

        # 每天结尾插入一个空行 + 小计行（真实 Excel 常见）
        ws.cell(row=row, column=1, value="")
        row += 1
        sub = ws.cell(row=row, column=1, value=f"{d.strftime('%m/%d')} 小计")
        sub.font = Font(bold=True)
        sub.fill = SUB_FILL
        ws.cell(row=row, column=6, value="=SUM(F3:F%d)" % (row - 2))
        row += 1

    # ------------------------------------------------------------------
    # Sheet 2: 库存快照
    # ------------------------------------------------------------------
    ws2 = wb.create_sheet("库存快照")
    style_title(ws2, "A1:E1", "渠道库存台账（每日快照）")
    h2 = ["快照日期", "SKU编码", "经销商", "现有库存", "安全库存"]
    for j, h in enumerate(h2, 1):
        ws2.cell(row=2, column=j, value=h)
    style_header(ws2, 2, len(h2))
    r2 = 3
    for d in DAYS[::2]:  # 隔天快照
        for code in list(price_map.keys()):
            for dealer in DEALERS:
                vals = [d.strftime("%Y-%m-%d"), messy_model(code), dealer[1],
                        random.randint(0, 120), random.randint(20, 60)]
                for j, v in enumerate(vals, 1):
                    ws2.cell(row=r2, column=j, value=v).border = BORDER
                r2 += 1

    # ------------------------------------------------------------------
    # Sheet 3: SKU 主数据（相对干净，但也有空格问题）
    # ------------------------------------------------------------------
    ws3 = wb.create_sheet("SKU主数据")
    style_title(ws3, "A1:E1", "产品主数据表")
    h3 = ["SKU编码", "产品名称", "品类", "标准价", "单位"]
    for j, h in enumerate(h3, 1):
        ws3.cell(row=2, column=j, value=h)
    style_header(ws3, 2, len(h3))
    for i, (code, name, cat, price) in enumerate(SKUS, 3):
        unit = "台" if cat == "打印机" else ("瓶" if cat == "墨水" else "盒")
        for j, v in enumerate([code.strip(), name, cat, price, unit], 1):
            ws3.cell(row=i, column=j, value=v).border = BORDER

    # ------------------------------------------------------------------
    # Sheet 4: 经销商字典（用于统一区域口径）
    # ------------------------------------------------------------------
    ws4 = wb.create_sheet("经销商字典")
    style_title(ws4, "A1:D1", "经销商主数据")
    h4 = ["经销商编码", "经销商名称", "标准区域", "等级"]
    for j, h in enumerate(h4, 1):
        ws4.cell(row=2, column=j, value=h)
    style_header(ws4, 2, len(h4))
    for i, (code, name, region) in enumerate(DEALERS, 3):
        for j, v in enumerate([code, name, region, random.choice(["A", "B", "C"])], 1):
            ws4.cell(row=i, column=j, value=v).border = BORDER

    wb.save(OUT_FILE)

    print("=" * 58)
    print("  最近10天 Excel 源数据生成完成")
    print("=" * 58)
    print(f"  文件: {OUT_FILE}")
    print(f"  时间范围: {DAYS[0]} ~ {DAYS[-1]}（{len(DAYS)} 天）")
    print(f"  订单明细: {order_no - 1} 行（含空行与小计行）")
    print(f"  库存快照: {r2 - 2} 行")
    print(f"  Sheet: 订单明细 / 库存快照 / SKU主数据 / 经销商字典")
    print("  已注入脏数据：三种日期格式、¥千分位金额、型号空格、区域不统一、空行小计")
    print("=" * 58)


if __name__ == "__main__":
    main()
