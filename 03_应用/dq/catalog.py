# -*- coding: utf-8 -*-
"""
数据资产目录与血缘：主题域 → 表 → 字段三级，附关联基数与关联字段。
血缘的"是否成立"由巡检结果反证（孤儿行数），不是按字段名猜测。
作者标识：学号 ________ / 姓名 ________
"""
from . import dictionary

DOMAINS = [
    {"name": "交易域", "desc": "订单与退款，行级交易明细，金额与渠道分析的唯一事实来源",
     "tables": ["orders", "refunds"]},
    {"name": "客户域", "desc": "客户主数据，CRM 维护，会员与触达口径的权威来源", "tables": ["customers"]},
    {"name": "商品域", "desc": "商品主数据，商品中心维护，品类与成本口径的权威来源", "tables": ["products"]},
]

TABLE_META = {
    "orders": {"cn": "订单明细", "system": "交易系统", "owner": "交易系统/运营部",
               "grain": "一行一个订单行", "keys": "order_id + line_no"},
    "refunds": {"cn": "退款明细", "system": "交易系统", "owner": "交易系统/财务部",
                "grain": "一行一笔退款", "keys": "refund_id"},
    "customers": {"cn": "客户主数据", "system": "CRM", "owner": "CRM/客服部",
                  "grain": "一行一个客户", "keys": "customer_id"},
    "products": {"cn": "商品主数据", "system": "商品中心", "owner": "商品中心/商品部",
                 "grain": "一行一个 SKU", "keys": "product_id"},
}


def lineage(tables, version):
    """血缘关系：基数、关联键、实测验证结论。"""
    def orphans(child, ckey, parent, pkey, pair=None):
        if parent not in tables:
            return None
        pset = {tuple((r[pkey],) if pair is None else (r[pair[0]], r[pair[1]])) for r in tables[parent].rows}
        n = 0
        for r in tables[child].rows:
            k = tuple((r[ckey],) if pair is None else (r[pair[0]], r[pair[1]]))
            if any(str(x).strip() == "" for x in k):
                continue
            if k not in pset:
                n += 1
        return n

    edges = [
        {"id": "L1", "from": "orders.customer_id", "to": "customers.customer_id",
         "cardinality": "N : 1", "join": "orders.customer_id = customers.customer_id",
         "purpose": "客户维度下钻（城市/会员等级）", "version": "v1",
         "orphan": orphans("orders", "customer_id", "customers", "customer_id"),
         "note": "客户编号为空的行不进关联；C99999 为孤儿值"},
        {"id": "L2", "from": "orders.product_id", "to": "products.product_id",
         "cardinality": "N : 1", "join": "orders.product_id = products.product_id",
         "purpose": "品类汇总与成本结转校验", "version": "v1",
         "orphan": orphans("orders", "product_id", "products", "product_id"),
         "note": "孤儿商品编号导致品类汇总缺口"},
        {"id": "L3", "from": "orders.store_id", "to": "门店主数据(未提供)",
         "cardinality": "N : 1", "join": "orders.store_id = 门店编号",
         "purpose": "线下门店经营分析", "version": "v1", "orphan": None,
         "note": "门店主数据未在本材料包内，S99 无法验证，标待确认"},
    ]
    if "refunds" in tables:
        edges += [
            {"id": "L4", "from": "refunds.(order_id,line_no)", "to": "orders.(order_id,line_no)",
             "cardinality": "N : 1", "join": "refunds.order_id = orders.order_id AND refunds.line_no = orders.line_no",
             "purpose": "退款归因到订单行，计算净销售额", "version": "v2",
             "orphan": orphans("refunds", "order_id", "orders", "order_id", pair=("order_id", "line_no")),
             "note": "变更单新增；存在无法关联的退款，须单列"},
            {"id": "L5", "from": "refunds.refund_amount", "to": "orders.pay_amount",
             "cardinality": "派生约束", "join": "refund_amount ≤ Σ pay_amount(同订单行)",
             "purpose": "退款不得超额，财务对账依据", "version": "v2", "orphan": None,
             "note": "由 R18 实现为可执行规则"},
        ]
    if version == "v1":
        edges = [e for e in edges if e["version"] == "v1"]

    table_nodes = []
    for d in DOMAINS:
        for t in d["tables"]:
            if t not in tables:
                continue
            meta = TABLE_META[t]
            nf = len([r for r in dictionary.records_for(version) if r["表名"] == t])
            table_nodes.append({"table": t, "domain": d["name"], "cn": meta["cn"],
                                "system": meta["system"], "owner": meta["owner"],
                                "grain": meta["grain"], "keys": meta["keys"],
                                "rows": len(tables[t].rows), "fields": nf,
                                "file": f"{t}.csv" if t != "customers" or version == "v1" else "customers_v2.csv"})
    return {"domains": [{"name": d["name"], "desc": d["desc"],
                         "tables": [t for t in d["tables"] if t in tables]} for d in DOMAINS],
            "tables": table_nodes, "edges": edges}


def search(q, tables, version):
    """按主题域 / 表名 / 字段名 / 字段中文名检索。q 为空时返回全部。"""
    q = (q or "").strip().lower()
    hits = {"tables": [], "fields": []}
    lin = lineage(tables, version)
    for t in lin["tables"]:
        blob = f"{t['table']} {t['cn']} {t['domain']} {t['grain']} {t['system']}".lower()
        if not q or q in blob:
            hits["tables"].append(t)
    for r in dictionary.records_for(version):
        if r["表名"] not in tables:
            continue
        blob = f"{r['表名']} {r['字段名']} {r['中文名称']} {r['业务含义']}".lower()
        if not q or q in blob:
            hits["fields"].append(r)
    return hits


def summary(tables, version):
    lin = lineage(tables, version)
    return {"domains": len(lin["domains"]), "tables": len(lin["tables"]),
            "fields": sum(len([r for r in dictionary.records_for(version) if r["表名"] == t["table"]])
                          for t in lin["tables"]),
            "edges": len(lin["edges"]), "rows": sum(t["rows"] for t in lin["tables"])}
