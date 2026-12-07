# -*- coding: utf-8 -*-
"""
清洗脚本（独立可运行，仅用标准库）
    python clean_orders.py            # 生成 01_数据/清洗后数据/orders_clean_v2.csv 与 清洗日志.csv
规则来源：06_过程/决策日志.md 第 1—4 条；不修改 90_原始数据，结果另存。
作者标识：学号 ________ / 姓名 ________
"""
import csv
from collections import Counter
from datetime import datetime
from pathlib import Path

BASE = Path(__file__).resolve().parent.parent          # 01_数据
RAW = BASE / "原始数据"
OUT = BASE / "清洗后数据"
OUT.mkdir(exist_ok=True)

DATE_PATTERNS = ["%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%d/%m/%Y", "%Y年%m月%d日",
                 "%Y-%m-%d %H:%M:%S"]
CHANNEL_MAP = {"线上商城": "线上", "OFFLINE": "线下"}     # 变更三：运营统一命名
STORE_STD = {"S01", "S02", "S03", "S04", "S05", "S06"}


def read(name):
    with open(RAW / name, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def parse_date(s):
    s = (s or "").strip()
    for fmt in DATE_PATTERNS:
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None


def num(s):
    try:
        return float(str(s).replace(",", "").strip())
    except (ValueError, AttributeError):
        return None


def main():
    orders = read("orders.csv")
    products = {r["product_id"]: r for r in read("products.csv")}
    log = []
    total_before = len(orders)
    amt_before = sum(num(r["pay_amount"]) or 0 for r in orders)
    orders_cnt_before = len({r["order_id"] for r in orders})

    # ① 去重：保留 (order_id,line_no) 首次出现，其余删除
    seen, kept, dropped = set(), [], []
    for r in orders:
        k = (r["order_id"], r["line_no"])
        if k in seen:
            dropped.append(r)
        else:
            seen.add(k)
            kept.append(r)
    log.append(["① 重复行剔除", f"保留 (order_id,line_no) 首次出现", len(dropped),
                f"{total_before}→{len(kept)} 行"])

    # ② 日期统一 + 渠道映射 + 标记
    fmt_fixed = ch_mapped = 0
    rows_out = []
    for r in kept:
        d = parse_date(r["order_date"])
        iso = d.strftime("%Y-%m-%d") if d else ""
        if iso and iso != r["order_date"].strip():
            fmt_fixed += 1
        ch_old, ch_new = r["channel"].strip(), CHANNEL_MAP.get(r["channel"].strip(), r["channel"].strip())
        if ch_new != ch_old:
            ch_mapped += 1
        q, up, dr, pa = num(r["quantity"]), num(r["unit_price"]), num(r["discount_rate"]), num(r["pay_amount"])
        exp = round(up * q * (1 - dr), 2) if None not in (q, up, dr) else None
        cost_ref = None
        if not r["cost_amount"].strip() and r["product_id"] in products and q is not None:
            cp = num(products[r["product_id"]]["cost_price"])
            cost_ref = round(cp * q, 2) if cp is not None else None
        rows_out.append({
            **r,
            "order_date": iso,
            "channel_clean": ch_new,
            "flag_customer_missing": "1" if not r["customer_id"].strip() else "",
            "flag_cost_missing": "1" if not r["cost_amount"].strip() else "",
            "flag_quantity_invalid": "1" if (q is not None and q <= 0) else "",
            "flag_pay_invalid": "1" if (pa is not None and pa <= 0) else "",
            "flag_amount_mismatch": "1" if (exp is not None and pa is not None
                                             and abs(exp - pa) > max(0.05, abs(exp) * 0.005)) else "",
            "flag_store_unknown": "1" if (r["store_id"].strip() and r["store_id"].strip() not in STORE_STD) else "",
            "expect_pay": exp if exp is not None else "",
            "cost_amount_ref": cost_ref if cost_ref is not None else "",
        })
    log.append(["② 日期写法统一", "5 种文本写法→YYYY-MM-DD", fmt_fixed, f"{fmt_fixed} 行改写"])
    log.append(["③ 渠道枚举映射", "线上商城→线上、OFFLINE→线下", ch_mapped, f"{ch_mapped} 行映射"])

    # ③ 空值：只标记不填补（cost 另给推算参考列）
    miss_c = sum(1 for r in rows_out if r["flag_customer_missing"])
    miss_cost = sum(1 for r in rows_out if r["flag_cost_missing"])
    log.append(["④ 空值处理", "customer_id / cost_amount 保留空值并打标记；不得按 0 处理", miss_c + miss_cost,
                f"customer_id {miss_c} 行、cost_amount {miss_cost} 行"])
    # ④ 异常值保留
    n_q = sum(1 for r in rows_out if r["flag_quantity_invalid"])
    n_p = sum(1 for r in rows_out if r["flag_pay_invalid"])
    n_m = sum(1 for r in rows_out if r["flag_amount_mismatch"])
    n_s = sum(1 for r in rows_out if r["flag_store_unknown"])
    log.append(["⑤ 异常值保留标记", "数量/金额/门店越界不删除，保留原值并标记，待财务确认",
                n_q + n_p + n_m + n_s, f"数量 {n_q}、实付 {n_p}、勾稽 {n_m}、门店 {n_s}"])

    cols = list(orders[0].keys()) + ["channel_clean", "flag_customer_missing", "flag_cost_missing",
                                     "flag_quantity_invalid", "flag_pay_invalid", "flag_amount_mismatch",
                                     "flag_store_unknown", "expect_pay", "cost_amount_ref"]
    with open(OUT / "orders_clean_v2.csv", "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        w.writerows(rows_out)

    amt_after = sum(num(r["pay_amount"]) or 0 for r in rows_out)
    orders_cnt_after = len({r["order_id"] for r in rows_out})
    log.append(["处理前后对比", "行数 / 订单数 / 实付合计",
                f"{total_before - len(rows_out)} 行删除",
                f"行数 {total_before}→{len(rows_out)}；订单数 {orders_cnt_before}→{orders_cnt_after}；"
                f"实付合计 {amt_before:,.2f}→{amt_after:,.2f}（差 {amt_after - amt_before:,.2f} 元）"])
    log.append(["渠道分布", "清洗后", "-", str(dict(Counter(r["channel_clean"] for r in rows_out)))])

    with open(OUT / "清洗日志.csv", "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["处理项", "规则/口径", "影响行数", "说明"])
        w.writerows(log)

    for x in log:
        print(" | ".join(str(i) for i in x))


if __name__ == "__main__":
    main()
