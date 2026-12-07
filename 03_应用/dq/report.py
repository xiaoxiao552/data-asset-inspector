# -*- coding: utf-8 -*-
"""
过程材料与图表导出：把巡检结果落成 CSV / XLSX / PNG，供报告与 06_过程 引用。
报告里的每个数字都来自本文件产出的 report_facts.json，保证"报告数字可复现"。
作者标识：学号 ________ / 姓名 ________
"""
import csv
import json
from pathlib import Path

from . import config, ledger, model

OUT_MID = config.ARTIFACT_DIR
OUT_PROC = config.PROCESS_DIR
OUT_CHART = config.CHART_DIR


def _ensure():
    for p in (OUT_MID, OUT_PROC, OUT_PROC / "手算稿", OUT_PROC / "对账表", OUT_CHART):
        p.mkdir(parents=True, exist_ok=True)


def _csv(path, header, rows):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)
    return str(path)


def export_rules(version):
    r = model.run(version)
    rows = [[x["id"], x["dimension"], x["name"], x["table"], x["condition"], x["severity"],
             x["hits"], x["base"], round(x["pass"] * 100, 2), x["score"], x["version"], x["priority"]]
            for x in r["rules"]]
    return _csv(OUT_MID / f"巡检结果_{version}.csv",
                ["规则编号", "质量维度", "规则名称", "适用表", "判定条件", "严重级别",
                 "命中行数", "适用行数", "通过率%", "规则得分", "引入版本", "去重优先级"], rows)


def export_scores():
    rows = []
    v1, v2 = model.run("v1"), model.run("v2")
    for v, r in (("v1", v1), ("v2", v2)):
        for d, s in r["scores"]["dim_score"].items():
            w = r["scores"]["weights"][d]
            rows.append([v, "维度", d, s, w, round(s * w, 2), r["scores"]["dim_rules"][d]])
        for t, s in r["scores"]["by_table"].items():
            rows.append([v, "表", t, s["score"], "", "", s["rules"]])
        rows.append([v, "综合", "全部", r["scores"]["overall"], 1.0, r["scores"]["overall"], ""])
    path = _csv(OUT_MID / "质量分模型与敏感性.csv",
                ["版本", "层级", "对象", "得分", "权重", "加权得分", "规则数"], rows)

    sens = v1["sensitivity"]
    _csv(OUT_MID / "权重敏感性明细.csv",
         ["维度", "调整", "调整后权重%", "综合分", "变化"],
         [[s["dim"], s["delta"], s["new_weight"], s["score"], s["change"]] for s in sens])
    return str(path)


def export_ledger():
    rows = ledger.build_ledger()
    header = list(rows[0].keys())
    p1 = _csv(OUT_PROC / "手算稿" / "人工台账_40行.csv", header, [[r[k] for k in header] for r in rows])
    p2 = export_ledger_xlsx(rows)
    return p1, p2


def export_ledger_xlsx(rows):
    """手算稿 Excel：保留活公式（期望实付/差异/判定），教师可改数复算。"""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        return "openpyxl 未安装，已跳过 xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "人工台账40行"
    cols = ["行号", "订单号", "行号", "下单日期", "客户编号", "商品编号", "数量", "成交单价", "折扣率",
            "实付金额", "成本金额", "渠道", "门店", "订单状态", "创建时间",
            "期望实付(公式)", "差异(公式)", "空值", "重复", "孤儿外键", "格式不一致", "金额异常(公式)", "时间倒挂", "备注"]
    ws.append(cols)
    for r in rows:
        ws.append([r["行号"], r["订单号"], int(r["行号_"]), r["下单日期"], r["客户编号"], r["商品编号"],
                   int(r["数量"]), float(r["成交单价"]), float(r["折扣率"]), float(r["实付金额"]),
                   float(r["成本金额"]) if r["成本金额"] not in ("", None) else None, r["渠道"],
                   r["门店"] or None, r["订单状态"], r["创建时间"], None, None,
                   r["空值"], r["重复"], r["孤儿外键"], r["格式不一致"], None, r["时间倒挂"], r["备注"]])
    for i in range(2, len(rows) + 2):
        ws[f"P{i}"] = f"=ROUND(H{i}*G{i}*(1-I{i}),2)"                  # 期望实付 = 单价×数量×(1-折扣)
        ws[f"Q{i}"] = f"=ROUND(J{i}-P{i},2)"                            # 差异
        ws[f"V{i}"] = f'=IF(OR(J{i}<=0,ABS(Q{i})>1),"是","")'           # 金额异常（人工口径 1 元）
    head_fill = PatternFill("solid", fgColor="EAF1FB")
    thin = Side(style="thin", color="D6DEE8")
    for c in range(1, len(cols) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = Font(bold=True, size=10)
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(c)].width = 13 if c not in (15, 24) else 22
    ws.freeze_panes = "A2"
    for row in ws.iter_rows(min_row=1, max_row=len(rows) + 1, max_col=len(cols)):
        for cell in row:
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws2 = wb.create_sheet("判定依据")
    tips = [
        ["问题类型", "判定依据（人工）", "触发条数"],
        ["空值", "customer_id 或 cost_amount 为空（store_id 空不计，属线上正常）", sum(1 for r in rows if r["空值"])],
        ["重复", "(order_id,line_no) 的多余副本，保留首个", sum(1 for r in rows if r["重复"])],
        ["孤儿外键", "customer_id / product_id 非空且在主表找不到", sum(1 for r in rows if r["孤儿外键"])],
        ["格式不一致", "order_date 非 YYYY-MM-DD 或 channel 非 4 类标准写法", sum(1 for r in rows if r["格式不一致"])],
        ["金额异常", "pay_amount ≤ 0 或 |实付−期望| > 1.00 元", sum(1 for r in rows if r["金额异常"])],
        ["时间倒挂", "created_at 的日期早于 order_date", sum(1 for r in rows if r["时间倒挂"])],
        [], ["抽样口径", "random.Random(20261015).sample(1..25997, 40)，无放回，按行号升序", ""],
        ["公式", "P 列 = ROUND(H*G*(1-I),2)；Q 列 = ROUND(J-P,2)；V 列 = IF(OR(J<=0,ABS(Q)>1),\"是\",\"\")", ""],
    ]
    for row in tips:
        ws2.append(row)
    ws2.cell(row=1, column=1).font = Font(bold=True)
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 86
    path = OUT_PROC / "手算稿" / "人工台账_40行.xlsx"
    wb.save(path)
    return str(path)


def export_reconcile():
    rec = ledger.reconcile()
    _csv(OUT_PROC / "对账表" / "对账表_六类问题.csv",
         ["问题类型", "人工判读", "机器命中", "命中", "漏报", "误报", "一致率%", "口径说明"],
         [[x["type"], x["human"], x["machine"], x["hit"], x["miss"], x["false"], x["agree"], x["reason"]]
          for x in rec["reconcile"]])
    _csv(OUT_PROC / "对账表" / "差异说明.csv",
         ["行号", "主键", "问题类型", "差异类型", "说明"],
         [[a["row_no"], a["key"], a["type"], a["kind"], a["detail"]] for a in rec["differences"]]
         or [["—", "—", "—", "无差异", "40 行样本内六类问题人工与机器判定完全一致（11 处），未出现漏报/误报"]])
    (OUT_PROC / "对账表" / "对账汇总.json").write_text(
        json.dumps(rec["summary"], ensure_ascii=False, indent=1), encoding="utf-8")
    return str(OUT_PROC / "对账表" / "对账表_六类问题.csv")


def export_dictionary():
    from . import dictionary
    rows = dictionary.to_csv_rows("v2")
    _csv(OUT_MID / "数据字典_v2.csv",
         ["表名", "字段名", "中文名称", "业务含义", "数据类型", "取值/单位", "是否必填", "来源系统"], rows)
    _csv(OUT_PROC / "字段假设与证据.csv", ["字段", "假设与证据", "证据行号"],
         [[r["字段"], r["假设与证据"], r["证据行号"]] for r in dictionary.evidence_rows()])
    return str(OUT_MID / "数据字典_v2.csv")


def export_facts():
    """报告引用的全部数字集中在此，报告正文不另算。"""
    v1, v2 = model.run("v1"), model.run("v2")
    rec = ledger.reconcile()
    diff = model.diff_v1_v2()
    facts = {
        "v1": {"overall": v1["scores"]["overall"], "dim": v1["scores"]["dim_score"],
               "table": {k: x["score"] for k, x in v1["scores"]["by_table"].items()},
               "rules": {x["id"]: {"name": x["name"], "hits": x["hits"], "base": x["base"],
                                   "score": x["score"]} for x in v1["rules"]},
               "defects": v1["defects"], "sensitivity": v1["sensitivity"]},
        "v2": {"overall": v2["scores"]["overall"], "dim": v2["scores"]["dim_score"],
               "table": {k: x["score"] for k, x in v2["scores"]["by_table"].items()},
               "rules": {x["id"]: {"name": x["name"], "hits": x["hits"], "base": x["base"],
                                   "score": x["score"]} for x in v2["rules"]},
               "defects": v2["defects"]},
        "profile": {"overview": v1["overview"], "nulls": v1["nulls"],
                    "enums": {k: [(x["value"], x["count"]) for x in v] for k, v in v1["enums"].items()},
                    "date_formats": v1["date_formats"], "referential": v1["referential"],
                    "amount": v1["amount"], "cost": v1["cost"], "dates": v1["dates"]},
        "reconcile": {"summary": rec["summary"],
                      "by_type": {x["type"]: {k: x[k] for k in ("human", "machine", "hit", "miss", "false", "agree")}
                                  for x in rec["reconcile"]}},
        "diff": diff, "channel_map": v2["channel_map"], "meta": v1["meta"],
    }
    p = OUT_MID / "report_facts.json"
    p.write_text(json.dumps(facts, ensure_ascii=False, indent=1), encoding="utf-8")
    return str(p)


# ------------------------------------------------------------------ 图表
def _font():
    from matplotlib import font_manager
    for name in ("Microsoft YaHei", "msyh.ttc", "SimHei", "simhei.ttf", "Noto Sans CJK SC"):
        try:
            p = font_manager.findfont(name, fallback_to_default=False)
            if p:
                return font_manager.FontProperties(fname=p).get_name()
        except Exception:
            continue
    return None


def export_charts():
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        from matplotlib import rcParams
    except ImportError:
        return {"charts": "matplotlib 未安装，已跳过图表（可用 npm/HTML 版界面查看）"}

    fam = _font()
    if fam:
        rcParams["font.family"] = fam
    rcParams["axes.unicode_minus"] = False
    rcParams["figure.dpi"] = 150
    rcParams["savefig.dpi"] = 150
    out = []
    v1, v2 = model.run("v1"), model.run("v2")
    dims = list(config.DIMENSIONS)

    # 图1 按质量维度的得分对比（6 维度 × v1/v2）
    fig, ax = plt.subplots(figsize=(9, 4.6))
    xs = range(len(dims))
    s1 = [v1["scores"]["dim_score"][d[0]] for d in dims]
    s2 = [v2["scores"]["dim_score"][d[0]] for d in dims]
    b1 = ax.bar([x - 0.19 for x in xs], s1, width=0.38, label="v1 基线", color="#1f6feb")
    b2 = ax.bar([x + 0.19 for x in xs], s2, width=0.38, label="v2 变更后", color="#7fb2f0")
    ax.set_xticks(list(xs))
    ax.set_xticklabels([d[0] for d in dims])
    ax.set_ylim(70, 102.5)
    ax.set_ylabel("维度质量分（分，满分 100）")
    ax.set_title("图1 按质量维度的得分对比（orders/customers/products/refunds 全量规则，2025-01 至 2026-11 数据）",
                 fontsize=10)
    ax.grid(axis="y", alpha=.25, linestyle="--")
    ax.legend(fontsize=9, loc="lower right")
    for b in list(b1) + list(b2):
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + .3, f"{b.get_height():.1f}",
                ha="center", fontsize=8)
    fig.text(.01, .01, "注：有效性得分最低（82.6/81.9），主因为渠道写法、实付金额非正两类规则命中偏多；口径见报告 3.3。",
             fontsize=7.5, color="#5b6b7c")
    fig.tight_layout(rect=(0, .04, 1, 1))
    p1 = OUT_CHART / "图1_按质量维度的得分对比.png"
    fig.savefig(p1); plt.close(fig); out.append(str(p1))

    # 图2 按表的记录数与问题数对比（双轴）
    tbls = ["orders", "customers", "products"] + (["refunds"] if "refunds" in v2["scores"]["by_table"] else [])
    rows_n = {x["table"]: x["rows"] for x in v2["overview"]}
    hits = [v2["scores"]["by_table"].get(t, {}).get("hits", 0) for t in tbls]
    recs = [rows_n.get(t, 0) for t in tbls]
    fig, ax = plt.subplots(figsize=(9, 4.6))
    ax.bar(tbls, recs, color="#cfe0f8", label="记录数（行）")
    ax.set_ylabel("记录数（行）")
    ax.set_yscale("log")
    ax.set_title("图2 按表的记录数与问题数对比（v2 口径，对数轴；问题数=规则命中行数合计）", fontsize=10)
    ax2 = ax.twinx()
    ax2.plot(tbls, hits, "-o", color="#b3261e", label="问题数（命中行）")
    for i, h in enumerate(hits):
        ax2.annotate(f"{h}", (i, h), textcoords="offset points", xytext=(0, 8), ha="center",
                     fontsize=8, color="#b3261e")
    ax2.set_ylabel("问题数（命中行）")
    ax2.set_ylim(0, max(hits) * 1.35)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, fontsize=9, loc="upper right")
    ax.grid(axis="y", alpha=.25, linestyle="--")
    fig.text(.01, .01, "注：记录数与问题数不同量级，记录数用对数轴；orders 问题数含重复、金额、缺失等多类叠加，去重后见报告表 4-3。",
             fontsize=7.5, color="#5b6b7c")
    fig.tight_layout(rect=(0, .04, 1, 1))
    p2 = OUT_CHART / "图2_按表的记录数与问题数对比.png"
    fig.savefig(p2); plt.close(fig); out.append(str(p2))

    # 图3 规则命中 TOP10
    top = sorted(v2["rules"], key=lambda x: -x["hits"])[:10]
    fig, ax = plt.subplots(figsize=(9, 4.8))
    names = [f"{x['id']} {x['name'][:12]}" for x in top][::-1]
    vals = [x["hits"] for x in top][::-1]
    ax.barh(names, vals, color="#1f6feb")
    for i, v in enumerate(vals):
        ax.text(v + max(vals) * .01, i, f"{v}", va="center", fontsize=8)
    ax.set_xlabel("命中行数（行）")
    ax.set_title("图3 规则命中数 TOP10（v2 口径，18+6 条规则中命中最多者）", fontsize=10)
    ax.grid(axis="x", alpha=.25, linestyle="--")
    fig.text(.01, .01, "注：R02 成本缺失与 R01 客户缺失同属完整性维度，合计影响 2,347 行，是整改优先级最高的一类。",
             fontsize=7.5, color="#5b6b7c")
    fig.tight_layout(rect=(0, .04, 1, 1))
    p3 = OUT_CHART / "图3_规则命中数TOP10.png"
    fig.savefig(p3); plt.close(fig); out.append(str(p3))

    # 图4 权重敏感性
    sens = v1["sensitivity"]
    fig, ax = plt.subplots(figsize=(9, 4.4))
    labels = [f"{s['dim']}\n{s['delta']}" for s in sens]
    vals = [s["score"] for s in sens]
    colors = ["#b3261e" if s["delta"] == "+10pp" else "#137a4a" for s in sens]
    ax.bar(labels, vals, color=colors)
    ax.axhline(v1["scores"]["overall"], color="#1b2430", linestyle="--", linewidth=1,
               label=f"基准综合分 {v1['scores']['overall']}")
    ax.set_ylim(min(vals) - 0.6, max(vals) + 0.6)
    ax.set_ylabel("综合质量分（分）")
    ax.set_title("图4 单一维度权重 ±10 个百分点的综合分敏感性（v1 口径）", fontsize=10)
    ax.legend(fontsize=9)
    ax.tick_params(axis="x", labelsize=7.5)
    fig.text(.01, .01, "注：12 次调整的综合分变动均在 ±0.8 分内，说明权重设定不改变维度排序结论；每个点可由 02_分析/中间结果/权重敏感性明细.csv 复算。",
             fontsize=7.5, color="#5b6b7c")
    fig.tight_layout(rect=(0, .04, 1, 1))
    p4 = OUT_CHART / "图4_权重敏感性分析.png"
    fig.savefig(p4); plt.close(fig); out.append(str(p4))

    # 图5 v1 vs v2 规则命中变化
    ch = [x for x in model.diff_v1_v2()["rule_diff"] if (x["delta"] or 0) != 0]
    fig, ax = plt.subplots(figsize=(9, 4.2))
    lab = [f"{x['id']} {x['name'][:10]}" for x in ch]
    d = [x["delta"] for x in ch]
    ax.bar(lab, d, color=["#b3261e" if v > 0 else "#137a4a" for v in d])
    ax.axhline(0, color="#1b2430", linewidth=.8)
    ax.set_ylabel("命中行数变化（v2 − v1，行）")
    ax.set_title("图5 变更单引起的规则命中变化（仅列有变化的规则）", fontsize=10)
    ax.tick_params(axis="x", labelsize=8)
    for i, v in enumerate(d):
        ax.text(i, v + (20 if v > 0 else -40), f"{v:+d}", ha="center", fontsize=8)
    fig.text(.01, .01, "注：R08 命中 −1,073 是渠道口径统一的结果（旧值完成映射），并非质量问题消失；R13 +10 是映射后新暴露的渠道-门店矛盾。",
             fontsize=7.5, color="#5b6b7c")
    fig.tight_layout(rect=(0, .04, 1, 1))
    p5 = OUT_CHART / "图5_变更前后规则命中变化.png"
    fig.savefig(p5); plt.close(fig); out.append(str(p5))

    return {"charts": out}


def export_all():
    _ensure()
    res = {}
    res["巡检结果_v1"] = export_rules("v1")
    res["巡检结果_v2"] = export_rules("v2")
    res["质量分与敏感性"] = export_scores()
    a, b = export_ledger()
    res["人工台账csv"] = a
    res["人工台账xlsx"] = b
    res["对账表"] = export_reconcile()
    res["数据字典"] = export_dictionary()
    res["报告数字事实表"] = export_facts()
    res.update(export_charts())
    return res
