# -*- coding: utf-8 -*-
"""
数据观察（对应报告第二章"数据观察"）：粒度与候选主键、重复、缺失、枚举、日期写法、参照完整性、金额勾稽。
所有函数只读不写，不修改 90_原始数据。
作者标识：学号 ________ / 姓名 ________
"""
from collections import Counter

from . import config
from .loader import detect_date_format, is_blank, parse_date, to_num


def key_stats(table, keys):
    """候选主键的唯一性与重复统计。"""
    rows = table.rows
    kt = [tuple(r.get(k, "") for k in keys) for r in rows]
    c = Counter(kt)
    dup_keys = {k: v for k, v in c.items() if v > 1}
    dup_rows = sum(v - 1 for v in dup_keys.values())
    null_rows = sum(1 for k in kt if any(str(x).strip() == "" for x in k))
    return {"keys": keys, "rows": len(rows), "distinct": len(c),
            "dup_rows": dup_rows, "dup_keys": len(dup_keys),
            "null_rows": null_rows,
            "max_repeat": max(c.values()) if c else 0}


def duplicate_examples(table, keys, limit=5):
    """重复示例：给出重复键、重复次数与对应行号，便于回源定位。"""
    kt = [tuple(r.get(k, "") for k in keys) for r in table.rows]
    c = Counter(kt)
    out = []
    for key, n in c.items():
        if n > 1:
            idx = [i + 1 for i, k in enumerate(kt) if k == key]
            out.append({"key": "/".join(key), "repeat": n, "row_nos": idx})
        if len(out) >= limit:
            break
    return out


def null_stats(table):
    """逐字段缺失率（空字符串/纯空格均计为缺失）。"""
    n = len(table.rows)
    out = []
    for col in table.columns:
        miss = sum(1 for r in table.rows if is_blank(r.get(col)))
        out.append({"field": f"{table.name}.{col}", "missing": miss,
                    "rate": round(miss * 100 / n, 2) if n else 0.0})
    return out


def enum_values(table, col, limit=50):
    """枚举字段的全部实际取值（含空格差异用 · 标记），覆盖全量而非常见值。"""
    raw = Counter((r.get(col) or "") for r in table.rows)
    out = []
    for v, n in raw.most_common(limit):
        shown = "·空" if v == "" else (v.replace(" ", "␣") if v != v.strip() else v)
        out.append({"value": shown, "raw_len": len(v), "count": n,
                    "legal": (v in config.ENUM_STANDARD.get(f"{table.name}.{col}", []))})
    return out


def date_format_stats(table, col):
    c = Counter(detect_date_format(r.get(col))[1] for r in table.rows)
    return [{"format": k, "count": v} for k, v in c.most_common()]


def ri_stats(orders, customers, products):
    """表间参照完整性：订单 -> 客户 / 商品。"""
    cids = {r["customer_id"] for r in customers.rows}
    pids = {r["product_id"] for r in products.rows}
    orph_c = [{"row_no": i + 1, "key": r["order_id"] + "/" + r["line_no"], "value": r["customer_id"]}
              for i, r in enumerate(orders.rows) if not is_blank(r["customer_id"]) and r["customer_id"] not in cids]
    null_c = [i + 1 for i, r in enumerate(orders.rows) if is_blank(r["customer_id"])]
    orph_p = [{"row_no": i + 1, "key": r["order_id"] + "/" + r["line_no"], "value": r["product_id"]}
              for i, r in enumerate(orders.rows) if not is_blank(r["product_id"]) and r["product_id"] not in pids]
    return {"customer_orphan": len(orph_c), "customer_null": len(null_c),
            "product_orphan": len(orph_p),
            "customer_orphan_values": dict(Counter(x["value"] for x in orph_c).most_common(5)),
            "product_orphan_examples": orph_p[:5]}


def amount_check(orders, products, abs_tol=None, rel_tol=None):
    """金额勾稽：pay_amount ?= unit_price × quantity × (1 - discount_rate)。"""
    abs_tol = config.AMOUNT_ABS_TOL if abs_tol is None else abs_tol
    rel_tol = config.AMOUNT_REL_TOL if rel_tol is None else rel_tol
    bad = []
    checked = 0
    for i, r in enumerate(orders.rows):
        q, up, dr, pa = (to_num(r["quantity"]), to_num(r["unit_price"]),
                         to_num(r["discount_rate"]), to_num(r["pay_amount"]))
        if None in (q, up, dr, pa):
            continue
        checked += 1
        exp = up * q * (1 - dr)
        if abs(exp - pa) > max(abs_tol, abs(exp) * rel_tol):
            bad.append({"row_no": i + 1, "key": r["order_id"] + "/" + r["line_no"],
                        "expected": round(exp, 2), "actual": pa, "diff": round(pa - exp, 2)})
    return {"checked": checked, "mismatch": len(bad), "examples": bad[:8]}


def cost_check(orders, products):
    """成本勾稽：cost_amount ?= products.cost_price × quantity（标准成本结转）。"""
    pmap = {r["product_id"]: r for r in products.rows}
    bad, checked = [], 0
    for i, r in enumerate(orders.rows):
        q, ca = to_num(r["quantity"]), to_num(r["cost_amount"])
        cp = to_num(pmap.get(r["product_id"], {}).get("cost_price"))
        if None in (q, ca, cp):
            continue
        checked += 1
        if abs(cp * q - ca) > max(0.05, abs(cp * q) * 0.005):
            bad.append({"row_no": i + 1, "expected": round(cp * q, 2), "actual": ca})
    return {"checked": checked, "mismatch": len(bad), "examples": bad[:5]}


def table_overview(tables, v2=None):
    """三张表 + 退款/客户v2 的规模、粒度、候选主键一览。"""
    out = []
    spec = [
        ("products", "一行一个 SKU（商品）", ["product_id"], "商品中心导出"),
        ("customers", "一行一个客户", ["customer_id"], "CRM 导出"),
        ("orders", "一行一个订单行（同一 order_id 可多行）", ["order_id", "line_no"], "交易系统导出"),
    ]
    for name, grain, keys, src in spec:
        t = tables[name]
        ks = key_stats(t, keys)
        out.append({"table": name, "rows": len(t), "cols": len(t.columns), "grain": grain,
                    "candidate_keys": "+".join(keys), "distinct": ks["distinct"],
                    "dup_rows": ks["dup_rows"], "max_repeat": ks["max_repeat"],
                    "source": src})
    if v2 and "refunds" in v2:
        ks = key_stats(v2["refunds"], ["refund_id"])
        out.append({"table": "refunds", "rows": len(v2["refunds"]), "cols": len(v2["refunds"].columns),
                    "grain": "一行一笔退款", "candidate_keys": "refund_id",
                    "distinct": ks["distinct"], "dup_rows": ks["dup_rows"],
                    "max_repeat": ks["max_repeat"], "source": "交易系统(v2)"})
    return out


def date_ranges(tables, v2=None):
    """各日期字段的实际区间，用于及时性阈值与报告口径。"""
    res = {}
    pairs = [("orders", tables["orders"], "order_date"), ("orders", tables["orders"], "created_at"),
             ("customers", tables["customers"], "register_date"),
             ("customers", tables["customers"], "birthday"),
             ("products", tables["products"], "created_at")]
    if v2 and "refunds" in v2:
        pairs.append(("refunds", v2["refunds"], "refund_date"))
    for tname, t, col in pairs:
        ds = [parse_date(r.get(col)) for r in t.rows]
        ds = [d for d in ds if d]
        res[f"{tname}.{col}"] = {"min": min(ds).strftime("%Y-%m-%d") if ds else "",
                                 "max": max(ds).strftime("%Y-%m-%d") if ds else "",
                                 "unparsed": sum(1 for r in t.rows if parse_date(r.get(col)) is None)}
    return res
