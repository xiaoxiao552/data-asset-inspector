# -*- coding: utf-8 -*-
"""
统一入口（无需安装任何依赖即可运行；matplotlib 可选，仅用于导出图表）。

用法：
    python run.py serve            启动本地服务并自动打开浏览器（默认 127.0.0.1:8765）
    python run.py serve --port 9000
    python run.py inspect          命令行跑一遍巡检，打印结果摘要
    python run.py export           导出全部过程材料（CSV/JSON/XLSX/图表）
作者标识：学号 ________ / 姓名 ________
"""
import argparse
import csv
import json
import os
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from dq import config, ledger, model, report  # noqa: E402


def cmd_inspect(args):
    v = args.version
    r = model.run(v)
    print("=" * 68)
    print(f"数据资产目录与质量巡检 · {v}  规则 {r['meta']['rule_count']} 条  综合分 {r['scores']['overall']}")
    print("=" * 68)
    print(f"{'编号':<5}{'维度':<8}{'规则':<26}{'命中':>8}{'适用':>9}{'得分':>8}")
    for x in r["rules"]:
        print(f"{x['id']:<5}{x['dimension']:<8}{x['name'][:24]:<26}{x['hits']:>8}{x['base']:>9}{x['score']:>8}")
    print("-" * 68)
    print("维度得分：", "  ".join(f"{k}={v2}" for k, v2 in r["scores"]["dim_score"].items()))
    print("表得分  ：", "  ".join(f"{k}={v2['score']}" for k, v2 in r["scores"]["by_table"].items()))
    print(f"缺陷行（去重）：{r['defects']['union_rows']} / {r['defects']['total_rows']} = {r['defects']['rate']}%")
    print("权重敏感性（前 4 条）：")
    for s in r["sensitivity"][:4]:
        print(f"  {s['dim']:<8}{s['delta']:<7} 权重={s['new_weight']}% → 总分 {s['score']}（{s['change']:+.2f}）")


def cmd_export(args):
    out = report.export_all()
    for k, v in out.items():
        print(f"  ✓ {k}: {v}")
    print("\n全部过程材料已写入 02_分析/中间结果、06_过程 与 04_报告/图")


def cmd_serve(args):
    from dq.server import serve
    serve(host=args.host, port=args.port, open_browser=not args.no_browser)


def main():
    p = argparse.ArgumentParser(description="企业数据资产目录与质量巡检助手")
    sub = p.add_subparsers(dest="cmd")
    s1 = sub.add_parser("serve", help="启动本地服务")
    s1.add_argument("--host", default="127.0.0.1")
    s1.add_argument("--port", type=int, default=8765)
    s1.add_argument("--no-browser", action="store_true")
    s2 = sub.add_parser("inspect", help="命令行巡检")
    s2.add_argument("--version", default="v1", choices=["v1", "v2"])
    s3 = sub.add_parser("export", help="导出过程材料与图表")
    args = p.parse_args()
    if args.cmd == "serve" or args.cmd is None:
        cmd_serve(args if args.cmd else argparse.Namespace(host="127.0.0.1", port=8765, no_browser=False))
    elif args.cmd == "inspect":
        cmd_inspect(args)
    elif args.cmd == "export":
        cmd_export(args)


if __name__ == "__main__":
    main()
