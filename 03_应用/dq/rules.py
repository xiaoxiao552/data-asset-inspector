# -*- coding: utf-8 -*-
"""
质量规则引擎（v1：18 条；v2：24 条）。
每条规则包含：维度、判定条件、适用表、严重级别、优先级（用于跨规则去重归属）。
命中集合允许重叠：报告中的"行级缺陷清单"按优先级去重归属；质量分按规则通过率串联计算，
因此规则之间不会重复扣分。口径见 scoring.py 与报告 3.3。
作者标识：学号 ________ / 姓名 ________
"""
import re
from collections import Counter, defaultdict

from . import config
from .loader import is_blank, parse_date, to_num

ISO_DATE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


class Rule:
    def __init__(self, rid, dim, name, table, condition, severity, priority, fn, version="v1"):
        self.id = rid
        self.dim = dim
        self.name = name
        self.table = table
        self.condition = condition
        self.severity = severity
        self.priority = priority
        self.fn = fn
        self.version = version      # v1 = 第二步即存在；v2 = 变更单新增

    def run(self, ctx):
        return self.fn(ctx) or []


def _scan(table, col, pred, expect):
    """逐行判定单字段，产出证据（行号 + 主键 + 实际值 + 期望值）。"""
    out = []
    for i, r in enumerate(table.rows):
        v = r.get(col, "")
        if not pred(v, r, i):
            continue
        if "refund_id" in r:
            key = r["refund_id"]
        elif "order_id" in r and "line_no" in r:
            key = "/".join([r["order_id"], r["line_no"]])
        else:
            key = r.get("product_id") or r.get("customer_id") or ""
        out.append({"row_no": i + 1, "key": key, "field": col, "value": v, "expect": expect})
    return out


def T(ctx, name):
    return ctx.tables[name]


# ---------------------------------------------------------------- 完整性
def r_missing_customer(ctx):
    return _scan(T(ctx, "orders"), "customer_id", lambda v, r, i: is_blank(v),
                 "必填：客户编号不可为空，否则订单无法归属客户")


def r_missing_cost(ctx):
    return _scan(T(ctx, "orders"), "cost_amount", lambda v, r, i: is_blank(v),
                 "必填：成本未回写则毛利率不可算，且不得按 0 处理")


def r_missing_phone(ctx):
    return _scan(T(ctx, "customers"), "phone", lambda v, r, i: is_blank(v),
                 "客服触达需手机号，空值影响售后与营销触达")


def r_missing_prefer(ctx):
    return _scan(T(ctx, "customers"), "prefer_channel", lambda v, r, i: is_blank(v),
                 "v2 新增字段，缺失标待确认，不做填补")


# ---------------------------------------------------------------- 唯一性
def r_dup_order_line(ctx):
    """同一 (order_id, line_no) 出现多次：保留首行，其余计为重复（与'多行订单'区分）。"""
    t = T(ctx, "orders")
    kt = [(r["order_id"], r["line_no"]) for r in t.rows]
    c = Counter(kt)
    out = []
    seen = defaultdict(int)
    for i, k in enumerate(kt):
        seen[k] += 1
        if c[k] > 1 and seen[k] > 1:      # 首个保留，第 2 个起计为重复
            out.append({"row_no": i + 1, "key": "/".join(k), "field": "order_id+line_no",
                        "value": "/".join(k), "expect": f"该键共 {c[k]} 行，保留首个，其余为重复"})
    return out


def r_dup_pk_master(ctx):
    """跨表守护规则：主数据主键唯一（当前 0 命中，用于持续性监控）。"""
    out = []
    for name, key in (("products", "product_id"), ("customers", "customer_id")):
        t = T(ctx, name)
        c = Counter(r[key] for r in t.rows)
        for i, r in enumerate(t.rows):
            if c[r[key]] > 1:
                out.append({"row_no": i + 1, "key": r[key], "field": key,
                            "value": r[key], "expect": "主数据主键唯一"})
    return out


# ---------------------------------------------------------------- 有效性
def r_quantity(ctx):
    return _scan(T(ctx, "orders"), "quantity",
                 lambda v, r, i: (to_num(v) is None) or to_num(v) <= 0,
                 "正整数；0 与负数属退货冲销或录入错误，不可计入销量")


def r_discount(ctx):
    return _scan(T(ctx, "orders"), "discount_rate",
                 lambda v, r, i: (to_num(v) is None) or not (0 <= to_num(v) < 1),
                 "0 ≤ 折扣率 < 1（0.2 表示优惠 20%）")


def r_channel(ctx):
    std = set(config.ENUM_STANDARD["orders.channel"])
    return _scan(T(ctx, "orders"), "channel", lambda v, r, i: v not in std,
                 "标准枚举：线上/线下/小程序/电商")


def r_category(ctx):
    std = set(config.ENUM_STANDARD["products.category"])
    return _scan(T(ctx, "products"), "category", lambda v, r, i: v not in std,
                 "8 个标准中文品类")


def r_store(ctx):
    std = set(config.ENUM_STANDARD["orders.store_id"])
    return _scan(T(ctx, "orders"), "store_id",
                 lambda v, r, i: (not is_blank(v)) and v not in std, "S01—S06 或空")


def r_pay_nonpositive(ctx):
    return _scan(T(ctx, "orders"), "pay_amount",
                 lambda v, r, i: (to_num(v) is None) or to_num(v) <= 0,
                 "实付金额应 > 0；负数/0 属金额异常，需财务确认")


def r_refund_positive(ctx):
    t = ctx.tables.get("refunds")
    if not t:
        return []
    return _scan(t, "refund_amount", lambda v, r, i: (to_num(v) is None) or to_num(v) <= 0,
                 "退款金额应 > 0；负数属冲销，需单列")


def r_blacklist_enum(ctx):
    t = T(ctx, "customers")
    if "is_blacklist" not in t.columns:
        return []
    return _scan(t, "is_blacklist",
                 lambda v, r, i: v not in config.ENUM_STANDARD["customers.is_blacklist"], "是/否")


# ---------------------------------------------------------------- 一致性
def r_amount_consistency(ctx):
    out = []
    for i, r in enumerate(T(ctx, "orders").rows):
        q, up, dr, pa = (to_num(r["quantity"]), to_num(r["unit_price"]),
                         to_num(r["discount_rate"]), to_num(r["pay_amount"]))
        if None in (q, up, dr, pa):
            continue
        exp = up * q * (1 - dr)
        if abs(exp - pa) > max(config.AMOUNT_ABS_TOL, abs(exp) * config.AMOUNT_REL_TOL):
            out.append({"row_no": i + 1, "key": r["order_id"] + "/" + r["line_no"],
                        "field": "pay_amount", "value": f"{pa:.2f}",
                        "expect": f"应≈{exp:.2f}（单价×数量×(1-折扣率)）"})
    return out


def r_store_by_channel(ctx):
    online = {"线上", "小程序", "电商"}
    return _scan(T(ctx, "orders"), "store_id",
                 lambda v, r, i: r["channel"] in online and not is_blank(v),
                 "线上/小程序/电商订单 store_id 应为空（线下必有门店）")


def r_refund_over_pay(ctx):
    t = ctx.tables.get("refunds")
    if not t:
        return []
    idx = {(r["order_id"], r["line_no"]): r for r in T(ctx, "orders").rows}
    out = []
    for i, r in enumerate(t.rows):
        o = idx.get((r["order_id"], r["line_no"]))
        ra, pa = to_num(r["refund_amount"]), (to_num(o["pay_amount"]) if o else None)
        if o is not None and ra is not None and pa is not None and ra > pa + 0.01:
            out.append({"row_no": i + 1, "key": r["refund_id"], "field": "refund_amount",
                        "value": f"{ra:.2f}", "expect": f"≤ 订单行实付 {pa:.2f}"})
    return out


def r_refund_status(ctx):
    """v2 一致性：订单状态=已退款 的行应存在退款记录。"""
    t = ctx.tables.get("refunds")
    if not t:
        return []
    keys = {(r["order_id"], r["line_no"]) for r in t.rows}
    out = []
    for i, r in enumerate(T(ctx, "orders").rows):
        if r["order_status"] == "已退款" and (r["order_id"], r["line_no"]) not in keys:
            out.append({"row_no": i + 1, "key": r["order_id"] + "/" + r["line_no"],
                        "field": "order_status", "value": "已退款",
                        "expect": "已退款订单行应有对应退款记录"})
    return out


# ---------------------------------------------------------------- 参照完整性
def r_orphan_customer(ctx):
    cids = {r["customer_id"] for r in T(ctx, "customers").rows}
    return _scan(T(ctx, "orders"), "customer_id",
                 lambda v, r, i: (not is_blank(v)) and v not in cids,
                 "customer_id 须存在于 customers 表")


def r_orphan_product(ctx):
    pids = {r["product_id"] for r in T(ctx, "products").rows}
    return _scan(T(ctx, "orders"), "product_id",
                 lambda v, r, i: (not is_blank(v)) and v not in pids,
                 "product_id 须存在于 products 表")


def r_refund_orphan(ctx):
    t = ctx.tables.get("refunds")
    if not t:
        return []
    keys = {(r["order_id"], r["line_no"]) for r in T(ctx, "orders").rows}
    return _scan(t, "order_id",
                 lambda v, r, i: (r["order_id"], r["line_no"]) not in keys,
                 "退款须能关联到订单行（order_id + line_no）")


# ---------------------------------------------------------------- 及时性
def r_time_reverse(ctx):
    out = []
    for i, r in enumerate(T(ctx, "orders").rows):
        od, ca = parse_date(r["order_date"]), parse_date(r["created_at"])
        if od and ca and ca.date() < od.date():
            out.append({"row_no": i + 1, "key": r["order_id"] + "/" + r["line_no"],
                        "field": "created_at", "value": ca.strftime("%Y-%m-%d"),
                        "expect": f"不得早于下单日期 {od.strftime('%Y-%m-%d')}"})
    return out


def r_future_date(ctx):
    out = []
    for i, r in enumerate(T(ctx, "orders").rows):
        od = parse_date(r["order_date"])
        if od and od.strftime("%Y-%m-%d") > config.DATA_CUTOFF:
            out.append({"row_no": i + 1, "key": r["order_id"] + "/" + r["line_no"],
                        "field": "order_date", "value": od.strftime("%Y-%m-%d"),
                        "expect": f"不得晚于数据截止日 {config.DATA_CUTOFF}"})
    return out


def r_date_format(ctx):
    """一致性：下单日期写法不统一（5 种文本写法混排），直接导致排序/同比出错。"""
    out = []
    for i, r in enumerate(T(ctx, "orders").rows):
        if not ISO_DATE.fullmatch(r["order_date"].strip()):
            out.append({"row_no": i + 1, "key": r["order_id"] + "/" + r["line_no"],
                        "field": "order_date", "value": r["order_date"],
                        "expect": "统一为 YYYY-MM-DD"})
    return out


def r_refund_before_order(ctx):
    t = ctx.tables.get("refunds")
    if not t:
        return []
    idx = {(r["order_id"], r["line_no"]): r for r in T(ctx, "orders").rows}
    out = []
    for i, r in enumerate(t.rows):
        o = idx.get((r["order_id"], r["line_no"]))
        rd, od = parse_date(r["refund_date"]), (parse_date(o["order_date"]) if o else None)
        if rd and od and rd.date() < od.date():
            out.append({"row_no": i + 1, "key": r["refund_id"], "field": "refund_date",
                        "value": rd.strftime("%Y-%m-%d"),
                        "expect": f"不得早于下单日期 {od.strftime('%Y-%m-%d')}"})
    return out


def r_refund_future(ctx):
    t = ctx.tables.get("refunds")
    if not t:
        return []
    out = []
    for i, r in enumerate(t.rows):
        rd = parse_date(r["refund_date"])
        if rd and rd.strftime("%Y-%m-%d") > config.DATA_CUTOFF:
            out.append({"row_no": i + 1, "key": r["refund_id"], "field": "refund_date",
                        "value": rd.strftime("%Y-%m-%d"),
                        "expect": f"不得晚于数据截止日 {config.DATA_CUTOFF}"})
    return out


def build_rules():
    return [
        # ---------------- v1：17 条 ----------------
        Rule("R01", "完整性", "订单客户编号缺失", "orders", "customer_id 为空", "高", 5, r_missing_customer),
        Rule("R02", "完整性", "订单成本金额缺失", "orders", "cost_amount 为空", "高", 6, r_missing_cost),
        Rule("R03", "完整性", "客户手机号缺失", "customers", "phone 为空", "中", 9, r_missing_phone),
        Rule("R04", "唯一性", "订单行重复", "orders", "(order_id,line_no) 重复（保留首行）", "高", 1, r_dup_order_line),
        Rule("R05", "唯一性", "主数据主键唯一性", "跨表", "product_id / customer_id 重复", "高", 2, r_dup_pk_master),
        Rule("R06", "有效性", "购买数量非正整数", "orders", "quantity ≤ 0 或非数值", "高", 3, r_quantity),
        Rule("R07", "有效性", "折扣率越界", "orders", "discount_rate ∉ [0,1)", "高", 7, r_discount),
        Rule("R08", "有效性", "渠道取值不规范", "orders", "channel 不在 4 类标准枚举", "中", 8, r_channel),
        Rule("R09", "有效性", "商品品类写法不规范", "products", "category 不在 8 个标准品类", "中", 10, r_category),
        Rule("R10", "有效性", "门店编号越界", "orders", "store_id ∉ {S01..S06} 且非空", "中", 11, r_store),
        Rule("R11", "有效性", "实付金额非正", "orders", "pay_amount ≤ 0 或非数值", "高", 3, r_pay_nonpositive),
        Rule("R12", "一致性", "金额勾稽失衡", "orders", "|pay − 单价×数量×(1−折扣)| > max(0.05, 0.5%)", "高", 4, r_amount_consistency),
        Rule("R13", "一致性", "渠道与门店矛盾", "orders", "线上渠道却填写了 store_id", "中", 12, r_store_by_channel),
        Rule("R14", "参照完整性", "客户编号孤儿", "orders", "customer_id 不存在于 customers", "高", 2, r_orphan_customer),
        Rule("R15", "参照完整性", "商品编号孤儿", "orders", "product_id 不存在于 products", "高", 2, r_orphan_product),
        Rule("R16", "及时性", "记录创建早于下单（时间倒挂）", "orders", "created_at 日期 < order_date", "中", 13, r_time_reverse),
        Rule("R17", "及时性", "下单日期晚于数据截止日", "orders", f"order_date > {config.DATA_CUTOFF}", "中", 14, r_future_date),
        Rule("R26", "一致性", "下单日期写法不统一", "orders", "order_date 非 ISO(YYYY-MM-DD) 写法", "中", 12, r_date_format),
        # ---------------- v2 变更单新增：6 条 ----------------
        Rule("R18", "参照完整性", "退款无法关联订单行", "refunds", "(order_id,line_no) 不在 orders", "高", 2, r_refund_orphan, "v2"),
        Rule("R19", "一致性", "退款金额超过实付", "refunds", "refund_amount > 对应订单行 pay_amount", "高", 4, r_refund_over_pay, "v2"),
        Rule("R20", "有效性", "退款金额非正", "refunds", "refund_amount ≤ 0", "高", 3, r_refund_positive, "v2"),
        Rule("R21", "及时性", "退款早于下单", "refunds", "refund_date < 原订单 order_date", "中", 13, r_refund_before_order, "v2"),
        Rule("R22", "及时性", "退款晚于数据截止日", "refunds", f"refund_date > {config.DATA_CUTOFF}", "中", 14, r_refund_future, "v2"),
        Rule("R25", "有效性", "黑名单枚举非法", "customers", "is_blacklist ∉ {是,否}", "低", 11, r_blacklist_enum, "v2"),
    ]


def rules_for(version):
    return [r for r in build_rules() if version == "v2" or r.version == "v1"]
