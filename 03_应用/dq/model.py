# -*- coding: utf-8 -*-
"""
巡检模型：把读入、规则、打分、血缘、字典组装成一份可直接给界面/报告/命令行的结果。
v1 与 v2 共用同一套代码，差别只在"是否应用变更单"。
作者标识：学号 ________ / 姓名 ________
"""
import copy
from collections import Counter, defaultdict

from . import catalog, config, dictionary, profile, rules as rules_mod, scoring
from .loader import (Table, build_channel_map, date_pattern_stats, is_blank,
                     load_all, parse_date, to_num)

CACHE = {}


class Ctx:
    """一次巡检的上下文：表集合 + 规则集合 + 版本。"""

    def __init__(self, tables, version="v1", channel_map=None, map_stats=None):
        self.tables = tables
        self.version = version
        self.channel_map = channel_map or {}
        self.map_stats = map_stats or {}
        self.rules = rules_mod.rules_for(version)


def _apply_channel_map(orders, cmap):
    """v2：历史渠道旧值按 channel_map 统一为标准值，并统计映射前后计数。"""
    before = Counter(r["channel"] for r in orders.rows)
    t = Table(name=orders.name, columns=list(orders.columns),
              rows=[dict(r) for r in orders.rows], file=orders.file)
    moved = Counter()
    for r in t.rows:
        old = r["channel"]
        new = cmap.get(old, old)
        if new != old:
            moved[f"{old}->{new}"] += 1
        r["channel"] = new
    after = Counter(r["channel"] for r in t.rows)
    return t, {"before": dict(before), "after": dict(after), "moved": dict(moved),
               "moved_total": sum(moved.values())}


def build_ctx(version="v1"):
    base, v2data = load_all()
    tables = {"products": base["products"], "customers": base["customers"], "orders": base["orders"]}
    cmap, mstats = {}, {}
    if version == "v2":
        if "customers_v2" in v2data:
            tables["customers"] = v2data["customers_v2"]      # v2 客户表（新增 2 字段）
        if "refunds" in v2data:
            tables["refunds"] = v2data["refunds"]
        cmap = build_channel_map(v2data.get("channel_map"))
        tables["orders"], mstats = _apply_channel_map(tables["orders"], cmap)
    return Ctx(tables, version=version, channel_map=cmap, map_stats=mstats)


def _lineage(tables, version):
    return catalog.lineage(tables, version)


def _dim_attribution(results, ctx):
    """按优先级归属后的缺陷行数（同一行只计一次），用于缺陷率描述。"""
    claimed = scoring.attribute(results)
    per_dim = defaultdict(int)
    id2dim = {r["id"]: r["dimension"] for r in results}
    for (_, _), rid in claimed.items():
        per_dim[id2dim[rid]] += 1
    total_rows = sum(len(ctx.tables[t].rows) for t in ("products", "customers", "orders"))
    if "refunds" in ctx.tables:
        total_rows += len(ctx.tables["refunds"].rows)
    return dict(per_dim), len(claimed), total_rows


def run(version="v1"):
    key = f"run:{version}"
    if key in CACHE:
        return CACHE[key]
    ctx = build_ctx(version)

    results = scoring.evaluate(ctx, version)
    sc = scoring.score_all(results, version)
    sens = scoring.sensitivity(results, sc["overall"])
    per_dim, union_rows, total_rows = _dim_attribution(results, ctx)

    # 表规模与粒度
    overview = profile.table_overview(
        {"products": ctx.tables["products"], "customers": ctx.tables["customers"],
         "orders": ctx.tables["orders"]},
        ctx.tables if "refunds" in ctx.tables else None)

    nulls = {name: profile.null_stats(ctx.tables[name])
             for name in ("products", "customers", "orders") if name in ctx.tables}
    if "refunds" in ctx.tables:
        nulls["refunds"] = profile.null_stats(ctx.tables["refunds"])

    enums = {}
    for tname, col in (("orders", "channel"), ("orders", "order_status"), ("orders", "store_id"),
                       ("products", "status"), ("products", "category"),
                       ("customers", "gender"), ("customers", "member_level")):
        if col in ctx.tables[tname].columns:
            enums[f"{tname}.{col}"] = profile.enum_values(ctx.tables[tname], col)
    if "refunds" in ctx.tables:
        enums["refunds.refund_reason"] = profile.enum_values(ctx.tables["refunds"], "refund_reason")
    if "is_blacklist" in ctx.tables["customers"].columns:
        enums["customers.is_blacklist"] = profile.enum_values(ctx.tables["customers"], "is_blacklist")
        enums["customers.prefer_channel"] = profile.enum_values(ctx.tables["customers"], "prefer_channel")

    datefmt = {f"{t}.{c}": profile.date_format_stats(ctx.tables[t], c)
               for t, c in (("orders", "order_date"), ("customers", "register_date"),
                            ("customers", "birthday"), ("products", "created_at"))}

    ri = profile.ri_stats(ctx.tables["orders"], ctx.tables["customers"], ctx.tables["products"])
    amt = profile.amount_check(ctx.tables["orders"], ctx.tables["products"])
    cost = profile.cost_check(ctx.tables["orders"], ctx.tables["products"])

    out = {
        "meta": {"version": version, "seed": config.SEED, "cutoff": config.DATA_CUTOFF,
                 "rule_count": len(results)},
        "overview": overview,
        "dates": profile.date_ranges(ctx.tables),
        "nulls": nulls, "enums": enums, "date_formats": datefmt,
        "referential": ri, "amount": amt, "cost": cost,
        "channel_map": {"map": ctx.channel_map, **ctx.map_stats} if version == "v2" else None,
        "rules": results,
        "scores": sc, "sensitivity": sens,
        "defects": {"by_dim": per_dim, "union_rows": union_rows, "total_rows": total_rows,
                    "rate": round(union_rows * 100 / total_rows, 2) if total_rows else 0},
        "lineage": _lineage(ctx.tables, version),
        "dictionary": dictionary.to_csv_rows(version),
        "dictionary_evidence": dictionary.evidence_rows(),
    }
    CACHE[key] = out
    return out


def diff_v1_v2():
    """v1 与 v2 的差异：规则命中、得分、渠道分布、字典。"""
    a, b = run("v1"), run("v2")
    ra = {r["id"]: r for r in a["rules"]}
    rb = {r["id"]: r for r in b["rules"]}
    rule_diff = []
    for rid in sorted(set(ra) | set(rb)):
        x, y = ra.get(rid), rb.get(rid)
        rule_diff.append({"id": rid, "name": (y or x)["name"], "dim": (y or x)["dimension"],
                          "v1_hits": x["hits"] if x else None,
                          "v2_hits": y["hits"] if y else None,
                          "delta": (y["hits"] - x["hits"]) if (x and y) else None,
                          "new_in_v2": bool(y and y["version"] == "v2")})
    table_diff = []
    for t in sorted(set(a["scores"]["by_table"]) | set(b["scores"]["by_table"])):
        ta, tb = a["scores"]["by_table"].get(t), b["scores"]["by_table"].get(t)
        table_diff.append({"table": t,
                           "v1_score": ta["score"] if ta else None,
                           "v2_score": tb["score"] if tb else None,
                           "v1_hits": ta["hits"] if ta else None,
                           "v2_hits": tb["hits"] if tb else None})
    dim_diff = [{"dim": d, "v1": a["scores"]["dim_score"].get(d), "v2": b["scores"]["dim_score"].get(d)}
                for d in [x[0] for x in config.DIMENSIONS]]
    return {"rule_diff": rule_diff, "table_diff": table_diff, "dim_diff": dim_diff,
            "overall": {"v1": a["scores"]["overall"], "v2": b["scores"]["overall"]},
            "channel": b["channel_map"]}


if __name__ == "__main__":
    r = run("v1")
    print("规则数", r["meta"]["rule_count"], "综合分", r["scores"]["overall"])
    for x in r["rules"]:
        print(x["id"], x["dimension"], x["name"], x["hits"], x["score"])
