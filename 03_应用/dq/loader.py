# -*- coding: utf-8 -*-
"""
数据读取与标准化。
要点：
1) 一律以 utf-8-sig 打开，避免 BOM 造成首列列名出现 \\ufeff（列名乱码）；
2) 全部字段先按字符串读入，日期/数值再按显式规则转换 —— 不做隐式推断，保证重跑一致；
3) 日期解析覆盖 5 种实际写法（ISO / 斜杠 / 点号 / 日月年 / 中文年月日），解析失败不抛异常而是登记。
作者标识：学号 ________ / 姓名 ________
"""
import csv
import re
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from . import config

DATE_PATTERNS = [
    ("%Y-%m-%d %H:%M:%S", "YYYY-MM-DD HH:MM:SS"),
    ("%Y-%m-%d", "YYYY-MM-DD"),
    ("%Y/%m/%d", "YYYY/MM/DD"),
    ("%Y.%m.%d", "YYYY.MM.DD"),
    ("%Y年%m月%d日", "YYYY年MM月DD日"),
    ("%d/%m/%Y", "DD/MM/YYYY"),
    ("%m/%d/%Y", "MM/DD/YYYY"),
    ("%Y%m%d", "YYYYMMDD"),
]


@dataclass
class Table:
    """一张业务表的容器：列名、行数据、行号映射。"""
    name: str
    columns: list
    rows: list                      # list[dict[str, str]]，保持原始字符串
    file: Path = None
    notes: list = field(default_factory=list)

    def __len__(self):
        return len(self.rows)

    def col(self, name, default=""):
        return [r.get(name, default) for r in self.rows]

    def row_no(self, idx):
        """CSV 数据行号（不含表头，从 1 开始），报告中的'行号'均指此口径。"""
        return idx + 1


def read_csv(path: Path) -> Table:
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        cols = [c.strip() for c in reader.fieldnames]
        rows = []
        for raw in reader:
            rows.append({c: (raw.get(c) or "").strip() for c in cols})
    return Table(name=path.stem, columns=cols, rows=rows, file=path)


def is_blank(v) -> bool:
    return v is None or str(v).strip() == ""


def to_num(v):
    """数值解析：允许千分位逗号与首尾空格；空值/非法返回 None（不当作 0）。"""
    if is_blank(v):
        return None
    s = str(v).replace(",", "").replace("，", "").strip()
    try:
        return float(s)
    except ValueError:
        return None


def detect_date_format(v):
    """返回 (解析结果 datetime | None, 格式标签)。"""
    if is_blank(v):
        return None, "空"
    s = str(v).strip()
    for fmt, label in DATE_PATTERNS:
        try:
            return datetime.strptime(s, fmt), label
        except ValueError:
            continue
    return None, "无法解析:" + s[:24]


def parse_date(v):
    return detect_date_format(v)[0]


def date_pattern_stats(values):
    """统计一列日期的写法分布，用于'格式不一致'判定。"""
    from collections import Counter
    c = Counter(detect_date_format(v)[1] for v in values)
    return dict(c.most_common())


def load_all():
    """一次性读入三张原始表 + v2 增量数据（不修改原始文件）。"""
    tables = {
        "products": read_csv(config.RAW_DIR / "products.csv"),
        "customers": read_csv(config.RAW_DIR / "customers.csv"),
        "orders": read_csv(config.RAW_DIR / "orders.csv"),
    }
    v2 = {}
    if config.V2_DIR.is_dir():
        for name, fn in (("refunds", "refunds.csv"),
                         ("customers_v2", "customers_v2.csv"),
                         ("channel_map", "channel_map.csv")):
            p = config.V2_DIR / fn
            if p.exists():
                v2[name] = read_csv(p)
    return tables, v2


def build_channel_map(channel_map_table):
    """channel_map.csv -> {旧值: 新值}，用于 v2 渠道口径统一。"""
    if not channel_map_table:
        return {}
    m = {}
    for r in channel_map_table.rows:
        old = (r.get("旧值") or "").strip()
        new = (r.get("新值") or "").strip()
        if old:
            m[old] = new
    return m
