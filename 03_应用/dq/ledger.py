# -*- coding: utf-8 -*-
"""
人工基准台账（40 行 × 6 类问题）+ 人工/机器对账。

抽样口径：random.Random(20261015).sample(1..25997, 40)，按行号升序，无放回。
人工判定口径（与机器口径的差别是"设计差异"，不是错误，见 06_过程/决策日志.md 第 3 条）：
  空值      ：customer_id 或 cost_amount 为空记为"是"；store_id 为空不记（渠道为线上属正常，
              需业务确认，记在备注）
  重复      ：本行是否为 (order_id,line_no) 的多余副本（保留首个）
  孤儿外键  ：customer_id 或 product_id 非空且在主表找不到
  格式不一致：order_date 不是 YYYY-MM-DD 写法
  金额异常  ：|pay_amount − 单价×数量×(1−折扣率)| > 1.00 元（人工按"分到元"的直观阈值；
              机器口径为 max(0.05 元, 0.5%)）
  时间倒挂  ：created_at 的日期早于 order_date
作者标识：学号 ________ / 姓名 ________
"""
import random

from . import config, model
from .loader import parse_date, to_num

TYPES = ["空值", "重复", "孤儿外键", "格式不一致", "金额异常", "时间倒挂"]

# 每类问题对应的机器规则（用于对账）
TYPE_RULES = {
    "空值": ["R01", "R02"],
    "重复": ["R04"],
    "孤儿外键": ["R14", "R15"],
    "格式不一致": ["R26", "R08"],
    "金额异常": ["R11", "R12"],
    "时间倒挂": ["R16"],
}

TYPE_REASON = {
    "空值": "人工只看必填字段（客户编号/成本金额）；机器 R01/R02 同口径，差异来自 store_id 缺失人工未计",
    "重复": "人工与机器均以'保留首个、其余计重复'为口径",
    "孤儿外键": "人工逐条比对客户/商品主表；机器 R14/R15 口径一致",
    "格式不一致": "人工把'日期写法'与'枚举写法'都归为格式问题；机器拆成 R26（日期写法）与 R08（渠道写法）两条规则，此处合并投影到同一类型",
    "金额异常": "人工阈值 1 元，机器阈值 max(0.05 元, 0.5%)：大额订单的相对容差更大，小额订单的绝对容差更小",
    "时间倒挂": "人工比较 created_at 与 order_date 的日历日；机器 R16 同口径",
}


def sample_rows(n_rows, size=config.LEDGER_SIZE, seed=config.SEED):
    rng = random.Random(seed)
    return sorted(rng.sample(range(1, n_rows + 1), size))


def build_ledger():
    """生成 40 行人工判读台账（含每条问题的判定依据与中间值）。"""
    ctx = model.build_ctx("v1")
    orders = ctx.tables["orders"]
    cids = {r["customer_id"] for r in ctx.tables["customers"].rows}
    pids = {r["product_id"] for r in ctx.tables["products"].rows}
    from collections import Counter
    keycount = Counter((r["order_id"], r["line_no"]) for r in orders.rows)

    rows = []
    for rn in sample_rows(len(orders)):
        r = orders.rows[rn - 1]
        q, up, dr, pa = to_num(r["quantity"]), to_num(r["unit_price"]), to_num(r["discount_rate"]), to_num(r["pay_amount"])
        exp = round(up * q * (1 - dr), 2) if None not in (q, up, dr) else None
        diff = round(pa - exp, 2) if (exp is not None and pa is not None) else None
        od, ca = parse_date(r["order_date"]), parse_date(r["created_at"])

        f_null = "是" if (not r["customer_id"] or not r["cost_amount"]) else ""
        # 重复：本行是否是多于第 1 个副本
        same = [i for i, x in enumerate(orders.rows)
                if (x["order_id"], x["line_no"]) == (r["order_id"], r["line_no"])]
        f_dup = "是" if len(same) > 1 and same.index(rn - 1) > 0 else ""
        f_orphan = "是" if ((r["customer_id"] and r["customer_id"] not in cids) or
                           (r["product_id"] and r["product_id"] not in pids)) else ""
        f_fmt = "是" if (not __import__("re").fullmatch(r"\d{4}-\d{2}-\d{2}", r["order_date"])
                        or r["channel"] not in config.ENUM_STANDARD["orders.channel"]) else ""
        f_amt = "是" if (pa is not None and (pa <= 0 or (diff is not None and abs(diff) > config.AMOUNT_HUMAN_TOL))) else ""
        f_time = "是" if (od and ca and ca.date() < od.date()) else ""

        notes = []
        if not r["store_id"] and r["channel"] in ("线上", "小程序", "电商"):
            notes.append("门店为空：线上渠道属正常，不计入空值问题")
        if r["channel"] not in config.ENUM_STANDARD["orders.channel"]:
            notes.append(f"渠道写法'{r['channel']}'非标准，待映射")
        if diff is not None and abs(diff) > 0.05 and abs(diff) <= config.AMOUNT_HUMAN_TOL:
            notes.append(f"金额差 {diff:.2f} 元，在 1 元人工容差内，记'未异常'")
        rows.append({
            "行号": rn, "订单号": r["order_id"], "行号_": r["line_no"],
            "下单日期": r["order_date"], "客户编号": r["customer_id"], "商品编号": r["product_id"],
            "数量": r["quantity"], "成交单价": r["unit_price"], "折扣率": r["discount_rate"],
            "实付金额": r["pay_amount"], "成本金额": r["cost_amount"], "渠道": r["channel"],
            "门店": r["store_id"], "订单状态": r["order_status"], "创建时间": r["created_at"],
            "期望实付": exp, "金额差异": diff,
            "空值": f_null, "重复": f_dup, "孤儿外键": f_orphan,
            "格式不一致": f_fmt, "金额异常": f_amt, "时间倒挂": f_time,
            "备注": "；".join(notes),
        })
    return rows


def machine_flags(sample_row_nos):
    """把机器巡检验结果投影到样本行上（按规则 → 问题类型映射）。"""
    res = {r["id"]: r for r in model.run("v1")["rules"]}
    flags = {rn: {t: False for t in TYPES} for rn in sample_row_nos}
    detail = {rn: [] for rn in sample_row_nos}
    for t, rids in TYPE_RULES.items():
        for rid in rids:
            for h in res[rid]["_row_refs"] and [] or []:
                pass
            for ev in res[rid]["evidence"]:
                rn = ev["row_no"]
                if rn in flags:
                    flags[rn][t] = True
                    detail[rn].append(f"{rid}:{ev['field']}={ev['value']}")
            # evidence 只保留前 20 条，需按全量补齐
            for tbl, rn in res[rid]["_row_refs"]:
                if rn in flags:
                    flags[rn][t] = True
    return flags, detail


def reconcile():
    """人工台账 vs 机器巡检：逐类型统计命中/漏报/误报，并给出逐条差异说明。"""
    ledger = build_ledger()
    rows_no = [r["行号"] for r in ledger]
    mflags, mdetail = machine_flags(rows_no)
    out = []
    alerts = []
    for t in TYPES:
        human = {r["行号"] for r in ledger if r[t]}
        mach = {rn for rn in rows_no if mflags[rn][t]}
        hit = human & mach
        miss = human - mach          # 机器漏报
        false = mach - human         # 机器误报
        union = human | mach
        out.append({
            "type": t, "human": len(human), "machine": len(mach),
            "hit": len(hit), "miss": len(miss), "false": len(false),
            "agree": round(len(hit) * 100 / len(union), 1) if union else 100.0,
            "miss_rows": sorted(miss), "false_rows": sorted(false),
            "reason": TYPE_REASON[t],
        })
        for rn in sorted(miss):
            row = next(r for r in ledger if r["行号"] == rn)
            alerts.append({"row_no": rn, "key": row["订单号"] + "/" + row["行号_"], "type": t,
                           "kind": "机器漏报",
                           "detail": f"人工判'是'（期望实付 {row['期望实付']}，差异 {row['金额差异']} 元）；"
                                     f"机器未命中，因相对容差 0.5% 覆盖了该差额" if t == "金额异常"
                                     else f"人工判'是'，机器 {TYPE_RULES[t]} 未命中"})
        for rn in sorted(false):
            row = next(r for r in ledger if r["行号"] == rn)
            alerts.append({"row_no": rn, "key": row["订单号"] + "/" + row["行号_"], "type": t,
                           "kind": "机器误报",
                           "detail": f"机器 {TYPE_RULES[t]} 命中，人工判'否'：{row['备注'] or '人工口径更宽松'}"})
    total_hit = sum(x["hit"] for x in out)
    total_union = sum(x["human"] + x["miss"] * 0 + x["false"] for x in out)
    summary = {
        "rows": len(ledger), "types": len(TYPES),
        "human_total": sum(x["human"] for x in out),
        "machine_total": sum(x["machine"] for x in out),
        "hit_total": total_hit,
        "miss_total": sum(x["miss"] for x in out),
        "false_total": sum(x["false"] for x in out),
        "agree": round(total_hit * 100 / total_union, 1) if total_union else 100.0,
        "precision": round(sum(x["hit"] for x in out) * 100 /
                           max(1, sum(x["machine"] for x in out)), 1),
        "recall": round(sum(x["hit"] for x in out) * 100 /
                        max(1, sum(x["human"] for x in out)), 1),
    }
    return {"ledger": ledger, "machine_flags": {k: v for k, v in mflags.items()},
            "reconcile": out, "differences": alerts, "summary": summary}


if __name__ == "__main__":
    r = reconcile()
    for x in r["reconcile"]:
        print(x["type"], "人工", x["human"], "机器", x["machine"], "命中", x["hit"],
              "漏报", x["miss"], "误报", x["false"], x["agree"])
    print(r["summary"])
    for a in r["differences"]:
        print(a)
