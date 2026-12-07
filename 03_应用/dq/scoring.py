# -*- coding: utf-8 -*-
"""
质量分模型 + 权重敏感性分析 + 跨规则去重归属。

模型（可手工复算，报告 3.3 给出公式与算例）：
  规则通过率  p_r = 1 − 命中行数_r / 适用行数_r
  维度得分    S_d = 100 × Π_{r∈d} p_r        （同维度检查项串联：任一项不通过即扣分）
  表得分      S_t = 100 × Π_{r∈t} p_r        （只含该表上的规则）
  综合得分    S   = Σ_d w_d × S_d            （Σ w_d = 1）
敏感性：单一维度权重 ±10 个百分点，其余维度按原比例缩放，重算 S。
作者标识：学号 ________ / 姓名 ________
"""
from . import config

TABLES = ("orders", "customers", "products", "refunds")


def _base_rows(rule, ctx):
    if rule.id == "R05":                      # 跨表守护规则：两张主数据表合计
        return len(ctx.tables["products"].rows) + len(ctx.tables["customers"].rows)
    t = ctx.tables.get(rule.table) or ctx.tables["orders"]
    return len(t.rows)


def evaluate(ctx, version):
    out = []
    for r in ctx.rules:
        hits = r.run(ctx)
        base = _base_rows(r, ctx)
        p = 1 - min(1.0, len(hits) / base) if base else 1.0
        out.append({
            "id": r.id, "dimension": r.dim, "name": r.name, "table": r.table,
            "condition": r.condition, "severity": r.severity,
            "priority": r.priority, "version": r.version,
            "hits": len(hits), "base": base,
            "rate": round(len(hits) * 100 / base, 3) if base else 0.0,
            "pass": round(p, 4), "score": round(100 * p, 2),
            "evidence": hits[:20],
            "_row_refs": [(r.table, h["row_no"]) for h in hits],
        })
    return out


def attribute(results):
    """行级去重归属：同一行被多条规则命中时，归入优先级最高（priority 最小）的规则。"""
    claimed = {}
    for r in sorted(results, key=lambda x: x["priority"]):
        own = []
        for ref in r["_row_refs"]:
            if ref not in claimed:
                claimed[ref] = r["id"]
                own.append(ref)
        r["own_rows"] = len(own)
    return claimed


def score_all(results, version):
    dims = [d[0] for d in config.DIMENSIONS]
    weights = {d[0]: d[1] for d in config.DIMENSIONS}

    dim_score, dim_rules = {}, {}
    for d in dims:
        rs = [x for x in results if x["dimension"] == d]
        if not rs:
            dim_score[d] = None
            continue
        p = 1.0
        for x in rs:
            p *= x["pass"]
        dim_score[d] = round(100 * p, 2)
        dim_rules[d] = len(rs)

    avail = {d: weights[d] for d in dims if dim_score.get(d) is not None}
    tw = sum(avail.values())
    overall = round(sum(dim_score[d] * avail[d] for d in avail) / tw, 2) if tw else 0.0

    by_table, cross = {}, []
    for t in TABLES:
        rs = [x for x in results if x["table"] == t]
        if not rs:
            continue
        p = 1.0
        for x in rs:
            p *= x["pass"]
        by_table[t] = {"score": round(100 * p, 2), "rules": len(rs),
                       "hits": sum(x["hits"] for x in rs),
                       "base": rs[0]["base"] if len({x["base"] for x in rs}) == 1 else None,
                       "table_hit_rows": None}
    for x in results:
        if x["table"] not in TABLES:
            cross.append({"id": x["id"], "name": x["name"], "score": x["score"],
                          "hits": x["hits"], "base": x["base"]})

    return {"dim_score": dim_score, "dim_rules": dim_rules, "weights": weights,
            "overall": overall, "by_table": by_table, "cross_table": cross,
            "dimensions": [{"dim": d[0], "weight": d[1], "reason": d[2]} for d in config.DIMENSIONS],
            "formula": "S_d = 100×Π(1−命中/适用)；S = Σ(w_d×S_d)"}


def sensitivity(results, base_score):
    """单一维度权重 ±10pp，其余维度按原比例缩放后重算总分（结果可复算）。"""
    dims = [d[0] for d in config.DIMENSIONS]
    weights = {d[0]: d[1] for d in config.DIMENSIONS}
    dim_score = {}
    for d in dims:
        rs = [x for x in results if x["dimension"] == d]
        if rs:
            p = 1.0
            for x in rs:
                p *= x["pass"]
            dim_score[d] = 100 * p

    def total(w):
        avail = {d: w[d] for d in dims if d in dim_score}
        tw = sum(avail.values())
        return round(sum(dim_score[d] * avail[d] for d in avail) / tw, 2) if tw else 0.0

    rows = []
    for d in dims:
        for delta in (0.10, -0.10):
            target = round(weights[d] + delta, 4)
            if target < 0 or target > 1:
                continue
            rest = [x for x in dims if x != d]
            rest_sum = sum(weights[x] for x in rest)
            scale = (1 - target) / rest_sum if rest_sum else 0
            w2 = {d: target}
            for x in rest:
                w2[x] = round(weights[x] * scale, 4)
            s = total(w2)
            rows.append({"dim": d, "delta": "+10pp" if delta > 0 else "-10pp",
                         "new_weight": round(target * 100, 1), "score": s,
                         "change": round(s - base_score, 2),
                         "weights_after": {k: round(v * 100, 1) for k, v in w2.items()}})
    return rows
