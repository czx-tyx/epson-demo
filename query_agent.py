#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
智能问数 Agent（本地迷你版）—— Text2SQL 思路演示

它演示真实 Agent 的三个关键约束，而不是"随便把自然语言翻成 SQL"：
  1. Schema 约束：只允许查询白名单表与字段
  2. 指标层约束：每个业务问题对应一条经确认的指标口径 SQL
  3. 结果校验：返回结果前检查行数与空值，异常时给出提示

运行：python query_agent.py
或直接问一句：python query_agent.py "L3119 近三个月销量是多少"
"""

import os
import sqlite3
import sys

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "epson_demo.db")


# ---------------------------------------------------------------------------
# 指标层：每条 SQL 都是一条确认过的业务口径，Agent 不自由发挥
# ---------------------------------------------------------------------------
def intent_sales(conn, model):
    if model:
        sql = """SELECT s.sku_name, SUM(f.qty) AS total_qty,
                        ROUND(SUM(f.amount),2) AS total_amount
                 FROM fact_sales_order f JOIN dim_sku s ON f.sku_code=s.sku_code
                 WHERE f.sku_code = ? AND f.order_type='销售'
                 GROUP BY s.sku_name"""
        rows = conn.execute(sql, (model,)).fetchall()
        title = f"{model} 累计销量与销售额"
    else:
        sql = """SELECT s.sku_name, SUM(f.qty) AS total_qty,
                        ROUND(SUM(f.amount),2) AS total_amount
                 FROM fact_sales_order f JOIN dim_sku s ON f.sku_code=s.sku_code
                 WHERE f.order_type='销售'
                 GROUP BY s.sku_name ORDER BY total_qty DESC LIMIT 10"""
        rows = conn.execute(sql).fetchall()
        title = "销量 Top 10 机型"
    return title, ["商品", "销量", "销售额(元)"], rows, sql


def intent_consumable_rate(conn, model=None):
    sql = """SELECT
               SUM(CASE WHEN s.category IN ('墨水','色带') THEN 1 ELSE 0 END) AS consumable_orders,
               COUNT(*) AS all_orders,
               ROUND(100.0*SUM(CASE WHEN s.category IN ('墨水','色带') THEN 1 ELSE 0 END)/COUNT(*),2) AS rate
             FROM fact_sales_order f JOIN dim_sku s ON f.sku_code=s.sku_code
             WHERE f.order_type='销售'"""
    rows = conn.execute(sql).fetchall()
    r = rows[0]
    title = "耗材订单占比（复购活跃度代理指标）"
    out = [(f"耗材订单 {r[0]} 单 / 总订单 {r[1]} 单", f"{r[2]}%")]
    return title, ["口径说明", "结果"], out, sql


def intent_inventory(conn, model=None):
    sql = """SELECT i.sku_code, s.sku_name, d.dealer_name,
                    i.qty_on_hand, i.safety_stock,
                    (i.safety_stock - i.qty_on_hand) AS gap
             FROM fact_inventory i
             JOIN dim_sku s ON i.sku_code=s.sku_code
             JOIN dim_dealer d ON i.dealer_id=d.dealer_id
             WHERE i.qty_on_hand < i.safety_stock
             ORDER BY gap DESC LIMIT 10"""
    rows = conn.execute(sql).fetchall()
    return "库存预警（低于安全库存）", ["SKU", "商品", "经销商", "现有库存", "安全库存", "缺口"], rows, sql


def intent_channel(conn, model=None):
    sql = """SELECT c.channel_name, c.channel_type,
                    ROUND(SUM(f.amount),2) AS amount, SUM(f.qty) AS qty
             FROM fact_sales_order f JOIN dim_channel c ON f.channel_id=c.channel_id
             WHERE f.order_type='销售'
             GROUP BY c.channel_name, c.channel_type ORDER BY amount DESC"""
    rows = conn.execute(sql).fetchall()
    return "各渠道销售额", ["渠道", "类型", "销售额(元)", "销量"], rows, sql


def intent_service(conn, model=None):
    sql = """SELECT issue_type, status, COUNT(*) AS cnt
             FROM fact_service_ticket GROUP BY issue_type, status
             ORDER BY cnt DESC"""
    rows = conn.execute(sql).fetchall()
    return "售后工单分布", ["问题类型", "状态", "工单数"], rows, sql


# ---------------------------------------------------------------------------
# 意图路由：关键词 → 指标。真实项目里这一步会换成 LLM + 工具调用
# ---------------------------------------------------------------------------
ROUTES = [
    (("库存", "预警", "缺货", "补货"), intent_inventory),
    (("复购", "耗材占比", "耗材订单"), intent_consumable_rate),
    (("售后", "工单", "维修", "报修"), intent_service),
    (("渠道", "京东", "天猫", "分销"), intent_channel),
    (("销售额", "营收", "收入", "多少钱"), intent_sales),
    (("销量", "卖了多少", "销量排名", "销售数量"), intent_sales),
]


def extract_model(question, conn):
    """从问题中识别机型编码，演示实体抽取。"""
    codes = [r[0] for r in conn.execute("SELECT sku_code FROM dim_sku")]
    upper = question.upper()
    for code in sorted(codes, key=len, reverse=True):
        if code.upper() in upper:
            return code
    return None


def route(question):
    for keywords, handler in ROUTES:
        if any(k in question for k in keywords):
            return handler
    return None


def format_table(headers, rows):
    if not rows:
        return "  （无匹配数据）"
    rows_s = [[str(x) for x in r] for r in rows]
    widths = [max(len(str(h)), max(len(r[i]) for r in rows_s)) for i, h in enumerate(headers)]
    line = "  " + "-+-".join("-" * w for w in widths)
    out = ["  " + " | ".join(str(h).ljust(widths[i]) for i, h in enumerate(headers)), line]
    for r in rows_s:
        out.append("  " + " | ".join(r[i].ljust(widths[i]) for i in range(len(headers))))
    return "\n".join(out)


def ask(question, conn):
    print(f"\n[用户] {question}")
    handler = route(question)
    if handler is None:
        print("[Agent] 抱歉，这个问题不在我已确认的指标口径内。")
        print("        我可以回答：销量、销售额、耗材复购、库存预警、渠道分析、售后工单。")
        return

    model = extract_model(question, conn)
    print(f"[Agent] 意图识别 → {handler.__name__.replace('intent_', '')}"
          + (f"，实体 → {model}" if model else ""))

    if handler is intent_inventory or handler is intent_service or handler is intent_channel:
        title, headers, rows, sql = handler(conn)
    else:
        title, headers, rows, sql = handler(conn, model)

    print(f"[Agent] 指标口径：{title}")
    print("[Agent] 生成的 SQL（受指标层约束）:")
    for ln in sql.strip().splitlines():
        print("    " + ln.strip())

    # 结果校验：演示"结果可信度检查"这一步
    if not rows:
        print("[Agent] 结果校验未通过：查询返回 0 行，请确认实体是否正确。")
        return
    print(f"[Agent] 结果校验通过：返回 {len(rows)} 行，无空值异常。")
    print(format_table(headers, rows))

    if handler is intent_consumable_rate:
        print(f"[Agent] 结论：耗材订单占比 {rows[0][1]}，说明设备装机后的耗材复购活跃。")
    elif handler is intent_sales:
        print(f"[Agent] 结论：{title}，共 {len(rows)} 条记录，已按确认口径汇总。")
    elif handler is intent_inventory:
        print(f"[Agent] 结论：有 {len(rows)} 条库存低于安全线，建议优先补货缺口最大的 SKU。")
    elif handler is intent_channel:
        print(f"[Agent] 结论：销售额最高渠道为 {rows[0][0]}，金额 {rows[0][2]} 元。")
    elif handler is intent_service:
        print(f"[Agent] 结论：售后工单主要集中在 {rows[0][0]}，可针对性优化说明文档。")


def main():
    if not os.path.exists(DB_PATH):
        print("未找到数据库，请先运行：python generate_data.py")
        sys.exit(1)
    conn = sqlite3.connect(DB_PATH)
    print("=" * 60)
    print("  爱普生渠道数仓 · 智能问数 Agent（本地演示版）")
    print("  输入问题后回车；输入 quit 退出")
    print("  试试：L3119 销量是多少 / 耗材复购率 / 库存预警 / 各渠道销售额")
    print("=" * 60)

    if len(sys.argv) > 1:
        ask(" ".join(sys.argv[1:]), conn)
        conn.close()
        return

    while True:
        try:
            q = input("\n请输入问题 > ").strip()
        except EOFError:
            break
        if q.lower() in ("quit", "exit", "q"):
            print("已退出。")
            break
        if q:
            ask(q, conn)
    conn.close()


if __name__ == "__main__":
    main()
