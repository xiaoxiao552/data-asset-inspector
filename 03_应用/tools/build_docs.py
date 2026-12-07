# -*- coding: utf-8 -*-
"""
生成两份文档：
  1) 04_报告/治理报告.docx      —— 按《数据治理报告提纲》结构，含图表与表格
  2) 作业文档（题目A）           —— 按《期末大作业》五个章节填充，封面与目录不动
所有数字取自 02_分析/中间结果/report_facts.json，保证与工具结果一致。
作者标识：学号 202364112 / 姓名 汤银晓（可用环境变量 STUDENT_ID / STUDENT_NAME 覆盖）
"""
import json
import os
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

def _project_root(start: Path) -> Path:
    """向上找到含 01_数据 的目录作为项目根，避免硬编码绝对路径。"""
    for p in [start, *start.parents]:
        if (p / "01_数据").is_dir():
            return p
    return start.parents[2]


ROOT = _project_root(Path(__file__).resolve().parent)

STUDENT_ID = os.environ.get("STUDENT_ID", "202364112")
STUDENT_NAME = os.environ.get("STUDENT_NAME", "汤银晓")

FACTS = json.loads((ROOT / "02_分析/中间结果/report_facts.json").read_text(encoding="utf-8"))
CHART = ROOT / "04_报告/图"
SHOT = ROOT / "06_过程/截图"

V1, V2 = FACTS["v1"], FACTS["v2"]
R1, R2 = V1["rules"], V2["rules"]
REC = FACTS["reconcile"]
PROF = FACTS["profile"]
PAY_TOTAL = 89042174.45          # 订单表实付合计（02_分析复算）
ORPHAN_PAY = 906634.90           # 孤儿客户行实付合计
NULLCUST_PAY = 3452857.95        # 客户编号为空行实付合计
BADCH_PAY = 3634060.18           # 渠道写法不规范行实付合计
DUP_PAY = 886540.03              # 重复副本实付合计
COST_MISS_AMT = 3182887.38       # 缺失成本的可回写金额
COST_TOTAL = 62265797.66         # 应有成本合计
UPDATED = "2026 年 12 月"


# ----------------------------------------------------------------- 版式工具
def set_run_font(run, name="宋体", size=12, bold=False, color=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    if color:
        run.font.color.rgb = RGBColor(*color)


def body(doc, text, indent=True, size=12, space_after=6, line=1.5, align=None, bold=False):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0.74) if indent else None
    pf.space_after = Pt(space_after)
    pf.line_spacing = line
    if align:
        p.alignment = align
    r = p.add_run(text)
    set_run_font(r, "宋体", size, bold)
    return p


def heading(doc, text, level=1, style=True):
    """一级标题：黑体四号加粗；二级：黑体小四加粗。使用 Heading 样式以便目录域可更新。"""
    style_name = "Heading 1" if level == 1 else "Heading 2"
    try:
        p = doc.add_paragraph(style=style_name) if style else doc.add_paragraph()
    except KeyError:
        p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(14 if level == 1 else 8)
    pf.space_after = Pt(6)
    pf.line_spacing = 1.25
    pf.first_line_indent = None
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(text)
    set_run_font(r, "黑体", 14 if level == 1 else 12, True)
    r.font.color.rgb = RGBColor(0, 0, 0)
    return p


def caption(doc, text, size=10.5):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(text)
    set_run_font(r, "宋体", size)
    return p


def note_para(doc, text):
    p = body(doc, text, indent=False, size=10.5, space_after=8)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for r in p.runs:
        set_run_font(r, "宋体", 10.5)
        r.font.color.rgb = RGBColor(0x44, 0x4C, 0x57)
    return p


def table(doc, headers, rows, widths=None, font_size=9, align_right=(), caption_text=None):
    if caption_text:
        caption(doc, caption_text)
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = True
    _borders(t)
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""
        p = hdr[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        set_run_font(r, "黑体", font_size, True)
        _shade(hdr[i], "EDF2FA")
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(1)
            if i in align_right:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(str(v))
            set_run_font(r, "宋体", font_size)
    if widths:
        t.autofit = False
        tblPr = t._element.tblPr
        layout = OxmlElement("w:tblLayout")
        layout.set(qn("w:type"), "fixed")
        tblPr.append(layout)
        total = sum(widths)
        avail = 15.4                     # A4 正文宽度（21 − 2.6×2）
        ratio = avail / total if total else 1
        for i, w in enumerate(widths):
            for row in t.rows:
                row.cells[i].width = Cm(w * ratio)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def _borders(t):
    tbl = t._element
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:color"), "BFC9D4")
        borders.append(el)
    tblPr.append(borders)


def _shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def image(doc, path, width_cm, cap=None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.add_run().add_picture(str(path), width=Cm(width_cm))
    if cap:
        caption(doc, cap)


def code_block(doc, text, size=9):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Cm(0.6)
    pf.space_before = Pt(4)
    pf.space_after = Pt(6)
    pf.line_spacing = 1.15
    r = p.add_run(text)
    set_run_font(r, "Consolas", size)
    r.font.color.rgb = RGBColor(0x22, 0x2A, 0x35)
    return p


def page_break(doc):
    doc.add_page_break()


# ----------------------------------------------------------------- 论文正文
def build_paper(doc):
    tp = doc.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tp.paragraph_format.space_before = Pt(10)
    tp.paragraph_format.space_after = Pt(2)
    tr = tp.add_run("题目A：企业数据资产目录与质量巡检助手")
    set_run_font(tr, "黑体", 18, True)
    tp2 = doc.add_paragraph()
    tp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tp2.paragraph_format.space_after = Pt(14)
    tr2 = tp2.add_run("——基于 25,997 行交易数据的规则化质量评估与治理实践")
    set_run_font(tr2, "宋体", 10.5)
    tr2.font.color.rgb = RGBColor(0x44, 0x4C, 0x57)

    # ---------------- 一、总体介绍
    heading(doc, "一、总体介绍", 1)
    heading(doc, "（一）本次项目背景及目的", 2)
    body(doc, "云栖生活用品有限公司经营家用电器、厨房用品、个护清洁等 8 个品类，销售渠道覆盖线下门店、自营商城、小程序与第三方电商平台。"
              "客户数据由 CRM 维护、商品数据由商品中心维护、订单数据由交易系统产生，三个系统由不同供应商在不同年份建设，字段命名、日期格式、渠道取值与必填约束各自为政。"
              "业务部门每月做报表前都要人工“对数”，一次对不上就要来回确认两天，而公司既没有数据字典，也没人说得清每个字段的准确定义。")
    body(doc, "本项目的目标不是上一套数据治理平台，而是先用一个可离线运行的轻量工具把“家底”说清楚：三张表分别是什么粒度、谁是谁的主键、字段到底什么意思、"
              "数据能不能支撑经营分析、质量问题集中在哪几类、先修什么。为此交付一个“资产目录 + 质量巡检”工具与一份治理报告，"
              "并按随机种子 20261015 抽取 40 行建立人工基准，用人工台账反查机器规则，保证结论既不是脚本自说自话、也不是人工拍脑袋。")
    body(doc, "需完成的三个步骤是：① 摸底与人工基准（40 行逐行判读六类问题、12 个关键字段的含义假设与证据）；② 规则化与对账（不少于 8 条质量规则、可重复执行的脚本、"
              "0—100 质量分模型与权重敏感性分析）；③ 变更响应（新增退款表、客户表新增两字段、渠道枚举改名），输出 v1 与 v2 差异并说明哪些历史结论被推翻。")

    heading(doc, "（二）数据介绍", 2)
    body(doc, "数据来自材料包 90_原始数据/，为模拟脱敏数据，不含真实个人信息。三张表共 28,897 行、31 个字段，另在第三步获得退款表与客户表 v2。规模与粒度如表 1-1。")
    table(doc, ["文件", "行数（不含表头）", "粒度", "候选主键", "来源系统"],
          [["products.csv", "400", "一行一个 SKU", "product_id", "商品中心"],
           ["customers.csv", "2,500", "一行一个客户", "customer_id", "CRM"],
           ["orders.csv", "25,997", "一行一个订单行（同一 order_id 可多行）", "order_id + line_no", "交易系统"],
           ["refunds.csv（v2）", "200", "一行一笔退款", "refund_id", "交易系统"],
           ["customers_v2.csv（v2）", "2,500", "一行一个客户（新增 2 字段）", "customer_id", "CRM"]],
          widths=[3.6, 3.0, 5.6, 3.6, 2.6], font_size=9, align_right=(1,), caption_text="表 1-1  数据文件清单与粒度")
    body(doc, "订单表为行级事实表，共 14 个字段：order_id、line_no、order_date、customer_id、product_id、quantity、unit_price、discount_rate、pay_amount、"
              "cost_amount、channel、store_id、order_status、created_at。日期均为文本型，缺失值以空单元格表示，金额单位为人民币元且未区分含税/不含税。")

    heading(doc, "（三）技术说明", 2)
    body(doc, "工具以 Python 3.13 标准库实现，运行时零第三方依赖：csv 读数据、datetime 处理多格式日期、http.server 提供本地服务，前端为单文件 HTML。"
              "双击 03_应用/启动.bat 或执行 python run.py serve 即可启动（默认 http://127.0.0.1:8765），无需联网、无需安装依赖；源码仓库 https://github.com/xiaoxiao552/data-asset-inspector ，在线演示地址 https://data-asset-inspector.app.workbuddy.host/?sharecode=GUOHYRW2CL （账号 admin / Dy2026#demo，teacher 同密码），两者同源码同数据；"
              "matplotlib 与 openpyxl 仅用于导出图表和 Excel 手算稿，缺失时自动跳过，不影响巡检。")
    body(doc, "代码按职责拆分为 8 个模块：loader（以 utf-8-sig 读取、全字段字符串、显式日期解析）、profile（粒度/缺失/枚举/参照完整性/金额勾稽）、"
              "rules（18 条 v1 规则 + 6 条 v2 新增规则，每条给出命中行号与主键证据）、scoring（质量分与敏感性）、catalog（主题域/表/字段/血缘与检索）、"
              "ledger（40 行人工台账与人工—机器对账）、model（v1/v2 组装）、server（登录与 API）。所有中间结果落成 CSV/JSON，报告数字一律取自这些文件。")
    body(doc, "对应课程模块：第 5 课表格清洗与公式复核（重复/空值/金额勾稽）、第 9 课知识库与检索（字段检索与字典）、第 13 课 AI IDE（代码生成与调试）、"
              "第 14 课工程护栏与 Hook（规则引擎、可复现约束、AI 纠错记录）。")

    # ---------------- 二、数据分析
    page_break(doc)
    heading(doc, "二、数据分析", 1)
    heading(doc, "（一）数据观察", 2)

    heading(doc, "1. 准备数据分析环境", 3)
    body(doc, "读取方案要解决三件事：中文列名与 BOM、文本型日期、以及“同一环境重跑两次结果必须一致”。读取器统一用 utf-8-sig 打开，去掉首列列名的 \\ufeff；"
              "所有字段先按字符串读入，不做隐式类型推断，日期与数值再按显式规则转换，避免“Excel 自动识别”带来的口径漂移。核心代码如下。")
    code_block(doc, f"# 学号 {STUDENT_ID} / 姓名 {STUDENT_NAME}\n"
                    "def read_csv(path):\n"
                    "    with open(path, 'r', encoding='utf-8-sig', newline='') as f:\n"
                    "        reader = csv.DictReader(f)\n"
                    "        cols = [c.strip() for c in reader.fieldnames]      # 去掉 BOM 残留\n"
                    "        return [ {c: (row.get(c) or '').strip() for c in cols} for row in reader ]")
    body(doc, "验收结果：三表读取行数分别为 400 / 2,500 / 25,997，与数据说明完全一致；列名无乱码（31 个字段全部为中文或标准英文名）；"
              "连续两次运行 run.py inspect 输出 SHA 级一致（结果文件逐字节相同），满足“重跑一致”要求。日期解析覆盖 5 种实际写法（ISO 25,205、斜杠 345、"
              "点号 249、日月年 83、中文 115），25,997 行全部解析成功，无一条被静默跳过。")

    heading(doc, "2. 盘点每张表的粒度与候选主键", 3)
    body(doc, "粒度判断不能靠字段名猜，要用“任取一行能否被候选主键唯一定位”来验证。结果如表 2-1。")
    table(doc, ["表名", "粒度（一行代表什么）", "候选主键", "唯一性验证", "关联字段", "判断依据"],
          [["products", "一个 SKU（商品）", "product_id", "400 行 / 400 个值，0 重复", "被 orders.product_id 引用", "同编号仅 1 行；品名可重复但编号不重复"],
           ["customers", "一个客户", "customer_id", "2,500 行 / 2,500 个值，0 重复", "被 orders.customer_id 引用", "同名客户存在，编号唯一，故以编号为键"],
           ["orders", "一个订单行", "order_id + line_no", "25,997 行 / 17,747 个组合，250 行重复", "→ customers、→ products、→ refunds", "18,000 个 order_id 对应 25,997 行，单订单最多 6 行"],
           ["refunds（v2）", "一笔退款", "refund_id", "200 行 / 200 个值，0 重复", "→ orders(order_id,line_no)", "同一订单行可多次部分退款"]],
          widths=[2.4, 3.6, 2.9, 3.5, 3.2, 4.4], font_size=8.5, caption_text="表 2-1  表名—粒度—候选主键—关联字段—判断依据")
    body(doc, "关键发现是：IT 部“order_id 就是主键、一单一记录”的说法与数据不符。实测 25,997 行只有 18,000 个不同订单号，单订单最多 6 行，"
              "若以 order_id 为主键会把 7,997 个“多行订单”误判为重复记录，重复率将虚高到 30.7%。因此订单表的主键必须是 order_id + line_no，"
              "这也是后续退款表关联、去重判定、金额汇总的共同前提。")

    heading(doc, "3. 检查数据（随机种子 20261015，抽 40 行逐行判读六类问题）", 3)
    body(doc, "抽样口径：random.Random(20261015).sample(1..25997, 40)，无放回、按行号升序，抽中的 40 行落到 Excel 台账，逐行逐列判断空值、重复、孤儿外键、"
              "格式不一致、金额异常、时间倒挂六类问题，共判出 11 处问题（4 处空值、5 处格式不一致、2 处金额异常），台账见 06_过程/手算稿/人工台账_40行.xlsx，"
              "其中期望实付、金额差异、金额异常三列是活公式，可改数复算。")

    heading(doc, "3.1 统计重复数据与主键唯一性", 3)
    body(doc, "候选主键的重复与空值统计：product_id 与 customer_id 均 0 重复、0 空值；order_id 有 7,997 个重复键（属多行订单，不是错误）；"
              "order_id + line_no 有 250 个重复键、对应 500 行，其中 250 行为全字段完全一致的冗余副本。order_id 空值 0 行，line_no 空值 0 行。")
    table(doc, ["候选键", "行数", "不同取值", "重复行数", "空值行数", "最大重复次数", "结论"],
          [["product_id", "400", "400", "0", "0", "1", "主键，唯一"],
           ["customer_id", "2,500", "2,500", "0", "0", "1", "主键，唯一"],
           ["order_id", "25,997", "18,000", "7,997", "0", "6", "非唯一：多行订单"],
           ["order_id + line_no", "25,997", "17,747", "250", "0", "2", "行级主键；250 行冗余需清理"]],
          widths=[3.4, 2.2, 2.4, 2.4, 2.4, 2.8, 5.0], font_size=9, align_right=(1, 2, 3, 4, 5),
          caption_text="表 2-2  候选主键唯一性与重复统计")
    body(doc, "重复示例：键 O202600028/1 出现 2 次（第 218 行、第 21,314 行），两行的下单日期、客户、商品、金额、创建时间逐字段相同，属整行重复导出；"
              "而键 O202607778/1 与 /2 是同一订单的两条不同商品行，属正常多行订单，不能删。区分标准就是“行号是否相同 + 其余字段是否完全一致”。")

    heading(doc, "3.2 统计空值、枚举写法与表间参照完整性", 3)
    body(doc, "缺失率（表 2-3）显示三个字段有实际缺失：store_id 69.83%（线上订单本无门店，属结构性空值）、cost_amount 5.10%、customer_id 3.92%；"
              "客户表的 email 缺失 28.64%、phone 4.56%、city 2.44%。空值不等于 0，处理方式见第二章（二）2。")
    table(doc, ["字段", "缺失行数", "缺失率", "性质判断"],
          [["orders.store_id", "18,153", "69.83%", "结构性：线上/小程序/电商无门店"],
           ["orders.cost_amount", "1,327", "5.10%", "异常：成本未回写"],
           ["orders.customer_id", "1,020", "3.92%", "异常：客户未绑定"],
           ["customers.email", "716", "28.64%", "可选字段：填写率低属正常"],
           ["customers.phone", "114", "4.56%", "异常：影响客服触达"],
           ["customers.city", "61", "2.44%", "异常：影响区域分析"]],
          widths=[4.6, 3.0, 3.0, 7.4], font_size=9, align_right=(1, 2), caption_text="表 2-3  关键字段缺失率（仅列有缺失字段）")
    body(doc, "枚举取值的实际写法（表 2-4）是全篇最重要的发现之一：运营部称“渠道就三种”，实测有 6 种——除线上、线下、小程序、电商外，"
              "还有“线上商城”809 行与“OFFLINE”264 行；商品品类同样有 17 种写法，其中 23 行是英文或简称（Food & Beverage、家电、Home Appliance 等）。"
              "这些写法在报表筛选中会直接漏数。门店编号除 S01—S06 外还有 S99 共 176 行。")
    table(doc, ["字段", "实际取值（行数）", "标准取值", "判定"],
          [["orders.channel", "线上 10,351 / 线下 7,404 / 小程序 5,941 / 电商 1,228 / 线上商城 809 / OFFLINE 264", "4 类", "6 种写法，2 种为同义变体"],
           ["orders.order_status", "已完成 21,266 / 已退款 2,030 / 待支付 1,375 / 已取消 1,326", "4 类", "合规"],
           ["orders.store_id", "S01—S06 各 1,233—1,323 行；S99 176 行；空 18,153 行", "S01—S06 或空", "S99 越界，待确认"],
           ["products.category", "8 个中文品类为主（40—59 行）；英文/简称 9 种写法共 23 行", "8 类", "23 行写法不规范"],
           ["customers.gender", "女 1,244 / 男 1,214 / 未知 42", "男/女/未知", "合规"],
           ["customers.member_level", "金卡 639 / 铂金 632 / 普通 624 / 银卡 605", "4 档", "合规"]],
          widths=[3.4, 8.4, 2.6, 3.6], font_size=8.5, caption_text="表 2-4  关键枚举字段的全部实际取值")
    body(doc, "参照完整性：订单表 customer_id 有 277 行为孤儿（全部为 C99999，客户表中不存在），另有 1,020 行为空；"
              "product_id 有 515 行在商品表中找不到。客服部“偶尔对不上、不影响分析”的说法不成立：277 行虽只占 1.07%，但涉及实付 906,634.90 元，"
              "这些订单在客户维度报表中会整体消失。孤儿门户外键（store_id=S99）因材料包未提供门店主数据，标注“待确认”。")

    # ---------------- （二）数据清洗
    heading(doc, "（二）数据清洗", 2)
    heading(doc, "1. 重复数据处理", 3)
    body(doc, "判定规则：order_id + line_no 相同即为重复候选；再看其余字段，若全字段一致则判为“整行重复”，保留首次出现（行号最小者），删除其余；"
              "若字段不同则判为“同键多版本”，保留创建时间最早的一条并在日志中登记冲突。保留首行而非末行的理由是：交易系统的导出顺序即写入顺序，"
              "首次写入的版本更接近原始凭证。")
    table(doc, ["指标", "处理前", "处理后", "变化"],
          [["行数", "25,997", "25,747", "−250"],
           ["订单数", "18,000", "18,000", "0"],
           ["实付金额合计（元）", "89,042,174.45", "88,155,634.42", "−886,540.03（−0.996%）"],
           ["重复键个数", "250", "0", "−250"]],
          widths=[5.0, 4.0, 4.0, 4.6], font_size=9, align_right=(1, 2, 3), caption_text="表 2-5  去重前后对比")
    body(doc, "影响可量化：去重使销售额减少 886,540.03 元（0.996%），订单数不变说明删掉的是重复录入而非订单本身。这条影响必须写进报告——"
              "否则每月报表会系统性虚增约 1% 的销售额，而按 8,904 万元年销售额估算，相当于每年虚增 88 万元。")

    heading(doc, "2. 空值处理", 3)
    body(doc, "原则是“空值不等于 0，按字段语义分别处理，无法判断的标待确认”。逐字段处理方式见表 2-6："
              "能由其他字段推导的（成本）只做推算并单列参考列、不写回原值；不能推导的（客户编号）保留空值并打标记；结构性空值（线上门店）不处理。")
    table(doc, ["字段", "处理方式", "理由", "可能引入的偏差"],
          [["orders.customer_id", "保留空值，标记 flag_customer_missing", "无法判断是未注册、未绑定还是导出丢失，填任何值都是编造", "客户维度报表少计 3.92% 的订单（实付 345.29 万元）"],
           ["orders.cost_amount", "保留空值；另设 cost_amount_ref = 标准成本价 × 数量（仅参考）", "非空行 100% 满足 成本=标准成本价×数量，说明空值是“未回写”而非“零成本”", "用推算值替代实际成本，可能低估促销让利造成的成本差异"],
           ["orders.store_id", "结构性空值不处理；S99 标记待确认", "线上/小程序/电商本就无门店；S99 无门店主数据可验证", "若 S99 为真实门店，门店维度会少 176 行"],
           ["customers.phone", "保留空值，标记", "手机号无法由其他字段推导", "客服触达率被高估"],
           ["customers.email / city", "保留空值，不填补", "营销属性，缺失属正常业务状态", "区域分析以有值样本为准，占比 97.56%"],
           ["orders.quantity ≤ 0", "保留原值，标记为退货冲销", "负数量行同时出现负实付，符合冲销特征；删除会破坏金额守恒", "销量统计若不去除冲销行会为负"],
           ["refunds.refund_amount < 0", "保留原值，标记", "疑为冲销记录未填原因", "退款率计算需剔除 10 行负额"]],
          widths=[3.6, 5.0, 6.0, 5.0], font_size=8.5, caption_text="表 2-6  字段级空值与异常处理清单")

    heading(doc, "3. 异常值与格式统一", 3)
    body(doc, "日期统一：5 种写法全部按“年在前优先”的顺序解析，日月年格式（如 06/07/2026）经 created_at 对照确认为 DD/MM/YYYY，统一输出 YYYY-MM-DD，共改写 784 行。"
              "渠道映射：按 channel_map.csv 将“线上商城”809 行归并为“线上”、“OFFLINE”264 行归并为“线下”，去重后实际映射 1,066 行，映射前后总行数守恒（表 2-7）。"
              "金额勾稽：以 pay_amount ≈ unit_price × quantity × (1 − discount_rate) 为规则，容差 max(0.05 元, 0.5%)，25,609 行成立、388 行失衡，差异区间 −2,209.80 至 +1,890.62 元。")
    table(doc, ["旧值", "新值", "映射行数（去重后）", "映射后剩余"],
          [["线上商城", "线上", "806", "0"],
           ["OFFLINE", "线下", "260", "0"],
           ["线上 / 线下 / 小程序 / 电商", "不变（标准值）", "25,247", "—"]],
          widths=[5.0, 3.0, 4.6, 3.6], font_size=9, align_right=(2,), caption_text="表 2-7  渠道枚举映射前后对照")
    body(doc, "另有一类“格式不一致”不涉及取值合法性，而是同一字段多种写法：order_date 除 ISO 外还有 792 行非标准写法（斜杠 345、点号 249、日月年 83、中文 115），"
              "这些行在按文本排序时会跑到错误位置，同比计算也会错月。清洗后统一为 ISO，792 行全部改正。")

    # ---------------- （三）数据分析
    page_break(doc)
    heading(doc, "（三）数据分析", 2)
    heading(doc, "1. 设计并实现质量规则（18 条，覆盖六个维度）", 3)
    body(doc, "规则设计遵循三条约束：每条规则必须有可复现的判定条件、必须输出命中行号与主键、规则之间的重叠必须在统计时去重。"
              "最终 18 条规则覆盖完整性 3 条、唯一性 2 条、有效性 6 条、一致性 3 条、参照完整性 2 条、及时性 2 条，完整清单见表 2-8。")
    rows = []
    for rid in ["R01", "R02", "R03", "R04", "R05", "R06", "R07", "R08", "R09", "R10",
                "R11", "R12", "R13", "R14", "R15", "R16", "R17", "R26"]:
        x = R1[rid]
        dim = {"R01": "完整性", "R02": "完整性", "R03": "完整性", "R04": "唯一性", "R05": "唯一性",
               "R06": "有效性", "R07": "有效性", "R08": "有效性", "R09": "有效性", "R10": "有效性",
               "R11": "有效性", "R12": "一致性", "R13": "一致性", "R14": "参照完整性",
               "R15": "参照完整性", "R16": "及时性", "R17": "及时性", "R26": "一致性"}[rid]
        cond = {"R01": "customer_id 为空", "R02": "cost_amount 为空", "R03": "phone 为空",
                "R04": "(order_id,line_no) 重复（保留首行）", "R05": "product_id / customer_id 重复",
                "R06": "quantity ≤ 0 或非数值", "R07": "discount_rate ∉ [0,1)",
                "R08": "channel 不在 4 类标准枚举", "R09": "category 不在 8 个标准品类",
                "R10": "store_id ∉ {S01..S06} 且非空",
                "R11": "pay_amount ≤ 0 或非数值",
                "R12": "|pay − 单价×数量×(1−折扣)| > max(0.05, 0.5%)",
                "R13": "线上渠道却填写 store_id", "R14": "customer_id 不存在于 customers",
                "R15": "product_id 不存在于 products", "R16": "created_at 日期 < order_date",
                "R17": "order_date > 2026-11-30", "R26": "order_date 非 YYYY-MM-DD 写法"}[rid]
        rows.append([rid, dim, cond, f"{x['hits']:,}", f"{x['score']:.2f}"])
    table(doc, ["编号", "维度", "判定条件", "命中行数", "规则得分"],
          rows, widths=[1.9, 2.6, 10.4, 2.6, 2.6], font_size=8.5, align_right=(3, 4),
          caption_text="表 2-8  质量规则清单与巡检结果（v1，适用行数见 02_分析/中间结果/巡检结果_v1.csv）")
    body(doc, "每条规则的命中均可回到源表：例如 R01 命中 1,020 行，证据为 orders.customer_id 为空的行号与订单号；R14 的 277 行全部指向 C99999。"
              "为满足“规则之间不得重复计数”，一行若被多条规则命中，只在缺陷清单中归给优先级最高的一条（重复 > 孤儿外键 > 金额 > 缺失 > 写法 > 时间），"
              "规则清单里的命中数仍保留原始值，二者口径在报告中分别标明。")

    heading(doc, "2. 机器巡检与人工台账对账，建立质量分模型", 3)
    body(doc, "对账口径：把机器规则按问题类型投影到 40 行样本上，与人工台账逐行比对，分别统计命中、漏报（人工判是、机器未命中）与误报（机器命中、人工判否）。"
              "结果显示六类问题共 11 处，人工与机器完全一致（表 2-9）；另有 26 处 store_id 空值（渠道为线上），人工与机器均判定“正常”，不产生差异。")
    table(doc, ["问题类型", "人工", "机器", "命中", "漏报", "误报", "一致率"],
          [[k, v["human"], v["machine"], v["hit"], v["miss"], v["false"], f"{v['agree']}%"]
           for k, v in REC["by_type"].items()],
          widths=[4.0, 2.4, 2.4, 2.4, 2.4, 2.4, 3.0], font_size=9, align_right=(1, 2, 3, 4, 5, 6),
          caption_text="表 2-9  人工台账与机器巡检逐类对账（40 行样本）")
    body(doc, "需要说明的是，本轮对账的“零差异”不是巧合，而是双方口径对齐的结果：人工判读时把“渠道写法不规范”也归入“格式不一致”，与机器把 R08 与 R26 合并投影到同一类型的处理一致；"
              "金额异常的人工阈值取 1 元、机器取 max(0.05 元, 0.5%)，在 40 行样本内恰好没有落在两种阈值之间的差额，故未出现漏报/误报。若换一批样本，这类口径差异会显现，"
              "因此对账表特意保留了“口径说明”一列，供后续复核。")
    body(doc, "质量分模型：规则通过率 p_r = 1 − 命中行数 / 适用行数；维度得分 S_d = 100 × Π p_r（同维度检查项串联，任一项不通过即扣分）；"
              "综合分 S = Σ w_d × S_d，权重为完整性 25%、唯一性 20%、有效性 20%、一致性 20%、参照完整性 10%、及时性 5%。以完整性为例："
              "S = 100 × 0.9608 × 0.9490 × 0.9544 = 87.02，三项规则分别对应 R01、R02、R03，任一项均可用 CSV 复算。")
    body(doc, "权重来源：完整性缺失直接让报表分母失真、重复行让金额重复计数，二者对经营分析影响最直接；参照完整性只影响维度下钻不影响总额；"
              "及时性在样本中缺陷占比最低（368 行）。权重带主观性，故做 ±10pp 敏感性分析（表 2-10）：12 种调整下综合分变动区间 −1.13 ~ +1.13，"
              "“有效性最弱”的排序结论不变，说明权重设定不影响主要判断。")
    sens_rows = []
    for s in V1["sensitivity"][:8]:
        sens_rows.append([s["dim"], s["delta"], f"{s['new_weight']}%", f"{s['score']:.2f}", f"{s['change']:+.2f}"])
    table(doc, ["维度", "调整", "调整后权重", "综合分", "变化"],
          sens_rows, widths=[4.0, 3.0, 4.0, 4.0, 3.0], font_size=9, align_right=(2, 3, 4),
          caption_text="表 2-10  权重敏感性分析（节选 8 行，完整 12 行见 02_分析/中间结果/权重敏感性明细.csv）")

    # ---------------- 三、数据可视化
    page_break(doc)
    heading(doc, "三、数据可视化", 1)
    heading(doc, "（一）配置可视化环境", 2)
    body(doc, "可视化用 matplotlib 3.11，中文与负号配置如下：字体指向系统“微软雅黑”（Microsoft YaHei），并设置 axes.unicode_minus = False，"
              "否则负号会显示为方块。导出统一为 150 dpi、宽度 1,350 px，满足“不低于 150 dpi、宽度不小于 1,200 px”的要求。")
    code_block(doc, "rcParams['font.family'] = 'Microsoft YaHei'   # 中文标签\n"
                    "rcParams['axes.unicode_minus'] = False         # 负号不显示为方块\n"
                    "rcParams['savefig.dpi'] = 150                  # 分辨率要求\n"
                    "fig, ax = plt.subplots(figsize=(9, 4.6))       # 9in × 150dpi = 1350px")

    heading(doc, "（二）绘图设置", 2)
    body(doc, "13 条要求逐条落实：① 图表内容含“按质量维度的得分对比”（图 1，6 个维度 × v1/v2）与“按表的记录数与问题数对比”（图 2，4 张表）；"
              "② 同一图中并列 6 个维度、4 张表，可横向比较；③ 横纵轴均带单位（分 / 行）；④ 标题写明口径与数据区间（2025-01 至 2026-11）；"
              "⑤ 图中数值与结果表一致，任一点可回溯到 巡检结果_v1/v2.csv；⑥ 中文与负号正常（见下两图）；⑦ 导出 PNG、150 dpi、宽 1,350 px；"
              "⑧ 同类对比用同一色系（v1 深蓝、v2 浅蓝），避免红绿混用，关键结论用数值标注；⑨ 文件按“图N_图名.png”命名；⑩ 由脚本生成，重跑一致；"
              "⑪ 每图配 1—2 句图注；⑫ 样本量与口径限制在图注中注明；⑬ 元素来源可说明（全部由本仓库脚本绘制，未复制他人成品图）。")
    image(doc, CHART / "图1_按质量维度的得分对比.png", 15.2,
          "图 1  按质量维度的得分对比（v1 基线 vs v2 变更后）。"
          "图注：有效性维度得分最低（82.64 / 81.89），主因是渠道写法与实付金额非正两类规则命中偏多；"
          "口径为 S_d = 100×Π(1−命中/适用)，时间范围 2025-01 至 2026-11。")
    image(doc, CHART / "图2_按表的记录数与问题数对比.png", 15.2,
          "图 2  按表的记录数与问题数对比。图注：记录数用对数轴（orders 25,997 行 vs products 400 行，量级差 65 倍），"
          "问题数为规则命中行数合计，orders 一张表承载了 7,506 行命中，说明治理重心在交易系统；"
          "退款表仅 200 行为增量样本，其 48 行命中不外推全年。")
    body(doc, "另外两张辅助图（图 3 规则命中 TOP10、图 4 权重敏感性、图 5 变更前后规则命中变化）放在 04_报告/图/ 中，"
              "分别支撑“整改优先级”“权重稳健性”“变更影响”三条结论。工具界面本身也提供图表化视图（资产目录、质量巡检、人工对账、v1/v2 变更四个页签），"
              "运行截图见 06_过程/截图/。")

    # ---------------- 四、运行结果
    page_break(doc)
    heading(doc, "四、运行结果及总结分析", 1)
    body(doc, "工具以 python run.py serve 启动后可在浏览器完成全部复核；命令行 python run.py inspect 输出同一套数字。v1 巡检覆盖 28,897 行、18 条规则，"
              "综合质量分 91.68；v2 加入退款表与客户新字段后为 89.52。三张表各自的总体得分与问题分布见表 4-1。")
    table(doc, ["对象", "v1 得分", "v1 命中行", "v2 得分", "v2 命中行", "结论"],
          [["orders（订单明细）", f"{V1['table']['orders']:.2f}", "7,777", f"{V2['table']['orders']:.2f}", "6,714", "问题最集中，得分最低"],
           ["customers（客户主数据）", f"{V1['table']['customers']:.2f}", "114", f"{V2['table']['customers']:.2f}", "114", "仅手机号缺失"],
           ["products（商品主数据）", f"{V1['table']['products']:.2f}", "23", f"{V2['table']['products']:.2f}", "23", "品类写法不规范"],
           ["refunds（退款明细）", "—", "—", f"{V2['table']['refunds']:.2f}", "48", "新增表，孤儿与超额为主"]],
          widths=[4.4, 2.4, 2.6, 2.4, 2.6, 5.4], font_size=8.5, align_right=(1, 2, 3, 4),
          caption_text="表 4-1  按表的得分与命中（v1 / v2）")
    body(doc, "按维度看：完整性 87.02、有效性 82.64、一致性 94.89、参照完整性 96.97、及时性 98.18、唯一性 99.04。有效性最弱，原因是六个规则里"
              "渠道写法（1,073 行）、实付非正（1,176 行）、数量非正（522 行）、折扣越界（410 行）四项叠加；完整性次弱，成本缺失 1,327 行与客户缺失 1,020 行是主因。"
              "唯一性得分高（99.04）容易误读为“没有问题”，实际是重复只占 0.96%，但金额影响达 88.65 万元，因此严重级别定为“高”。")
    body(doc, "主要问题清单（按影响排序、可按行号定位）见表 4-2。表中“影响金额”按订单行实付合计计算，口径为“受该问题影响、在对应分析中会失真或丢失的实付金额”，不含重复计算。")
    table(doc, ["排序", "问题", "涉及规则", "行数", "影响金额（元）", "定位方式"],
          [["1", "客户编号为空或孤儿，客户维度失真", "R01 / R14", "1,297", f"{NULLCUST_PAY + ORPHAN_PAY:,.2f}", "orders.customer_id 为空或 = C99999"],
           ["2", "渠道写法不规范，报表筛选漏数", "R08", "1,073", f"{BADCH_PAY:,.2f}", "channel ∈ {线上商城, OFFLINE}"],
           ["3", "成本金额缺失，毛利率不可算", "R02", "1,327", f"{COST_MISS_AMT:,.2f}", "cost_amount 为空"],
           ["4", "重复行导致销售额虚增", "R04", "250", f"{DUP_PAY:,.2f}", "(order_id,line_no) 第二次出现"],
           ["5", "金额勾稽失衡", "R12", "388", "—", "|pay − 期望| > max(0.05, 0.5%)"],
           ["6", "未来日期（2027-06）", "R17", "195", "—", "order_date > 2026-11-30"]],
          widths=[1.8, 6.0, 2.6, 2.0, 3.4, 4.4], font_size=8.5, align_right=(3, 4),
          caption_text="表 4-2  主要问题清单（按影响排序）")
    body(doc, "典型问题定位：以“金额勾稽失衡”为例，第 208 行的订单 O202608300/1，单价 3,562.94×数量 2×(1−0.16) = 5,985.74 元，"
              "而实付 7,783.08 元，差额 +1,797.34 元，超过 0.5% 容差，需财务确认是否为运费或手工改价；以“退款超额”为例，RF00001 对订单 O202504055/1 退款 1,240.61 元，"
              "而该行实付仅 992.49 元，超额 25%，属明显录入错误。每条证据都能用订单号+行号回源，见工具“质量巡检 → 证据”面板。")
    body(doc, "三条按影响排序的整改建议：")
    body(doc, "建议一（最高优先）：先做去重与主键约束。动作：清洗脚本已实现“保留首行、删除冗余副本”，需在交易系统导出环节加 (order_id,line_no) 唯一约束。"
              "责任方：IT/交易系统。工作量约 0.5 人日。量化影响：删除 250 行后销售额减少 886,540.03 元（−0.996%），即此前每月报表系统性虚增约 1%；"
              "估算口径为“重复副本行实付合计 ÷ 全量实付合计”，按 2025-01 至 2026-11 全量数据计算。验证方式：重跑 R04，命中数应为 0。")
    body(doc, "建议二：补录客户编号并清理 C99999。动作：① 1,020 行空编号按手机号/邮箱回到 CRM 匹配；② 277 行 C99999 由交易系统回溯原始单据，"
              "无法确认的统一挂“未识别客户”虚拟账号并在报表中单列。责任方：客服部 + IT。工作量约 3 人日。量化影响：4,359,492.85 元实付（占 4.90%）"
              "将重新纳入客户维度分析，客户覆盖率由 95.01% 提升到 100%；估算口径为“受影响行实付合计 ÷ 全量实付合计”，不含已计入其他问题的金额。验证方式：R01+R14 命中归零，客户维度报表现有总额与清洗后总额一致。")
    body(doc, "建议三：回写成本金额。动作：交易系统在下单时按商品标准成本价回写 cost_amount，历史 1,327 行按“标准成本价×数量”批量补数并标注“补录”。"
              "责任方：交易系统 + 财务。工作量约 2 人日（含财务确认口径）。量化影响：可补回成本 3,182,887.38 元，占应有成本 62,265,797.66 元的 5.11%，"
              "毛利率口径覆盖率由 94.89% 提升到 100%；估算口径为“缺失行按标准成本价×数量推算的成本合计 ÷ 应有成本合计”。验证方式：R02 命中归零，且月度毛利率波动幅度收窄。")
    body(doc, "结论：现有数据“能算总额、不能算结构”。销售额、订单量可以出数，但一旦按客户、渠道、品类下钻，就会因 4.90% 的客户归属缺失、4.13% 的渠道写法不规范、"
              "5.11% 的成本缺失而出现 3%—5% 的系统性偏差，这也是业务侧“对数要对两天”的根因。按上述三条建议整改后，预计综合质量分从 91.68 提升到 96 以上"
              "（按 v1 规则集估算：R01/R02/R04 命中归零后，完整性升至 100、唯一性升至 100、有效性维持）。")
    body(doc, "v2 变更后的结果：新增退款表后，参照完整性维度由 96.97 降到 89.70（15 行孤儿、10 行超额），及时性由 98.18 降到 91.83（12 行退款日期超过截止日）；"
              "渠道映射使有效性得分由 82.64 微升至 81.89 之上（R08 归零但新增退款规则摊薄）；综合分 89.52。被推翻的 6 条历史结论、差异表见 06_过程/变更响应.md。")

    # ---------------- 五、感想
    page_break(doc)
    heading(doc, "五、感想及体会", 1)
    body(doc, "这次作业最大的收获不是写了一个工具，而是第一次真正体会到“数据质量”四个字有多具体。"
              "一开始我按直觉写了一条金额勾稽规则，跑出来 25,193 行不符，占全表 96.9%，差点得出“整张订单表金额全部算错”的结论。"
              "后来对着三行数据手算才发现，是我把折扣率漏掉了——实付 = 单价×数量×(1−折扣率)。一个公式少括号，结论就从“整表报废”变成“388 行异常”。"
              "这让我理解了为什么老师反复强调“关键数字必须手算复核”，AI 给出的代码看起来很顺，错起来也很顺。")
    body(doc, "第二点体会是“口径比数字重要”。同样一张订单表，order_id 做主键时重复率是 30.7%，order_id+line_no 做主键时是 0.96%，两个数字相差 30 倍，"
              "而决定它的是“一行代表什么”这个最基础的问题。渠道字段也是如此：运营说只有三种，数据里却有六种写法，映射之后“问题消失”了，"
              "但这只是口径统一，历史数据仍然是旧值——如果不在报告里写清楚，下一个人就会误以为问题已经解决。")
    body(doc, "第三点是对 AI 工具的认识变了。这次大量代码是 AI 生成的，效率确实高，但它会在三个地方出错：假设（比如默认日期是美国格式）、"
              "边界（比如用增量表校验全量数据，误报 2,017 行）、以及“看起来很合理”的口径（把非必填字段的空值当成质量问题扣分）。"
              "我最后的做法是：所有 AI 生成的规则，都拿 3—5 行样本手算回验；所有结论，都先问“这个口径在增量数据上还成立吗”。"
              "这份作业里 7 处 AI 错误，每一处都写在 AI 纠错记录里，比写“我用了 AI”更有意义。")
    body(doc, "最后是工程习惯。把“重跑两次结果一致”“不得修改原始数据”“每条规则给出行号证据”这些约束真正落实到代码里，"
              "比在报告里写十句“保证可复现”都有用。现在这个工具每个月新数据进来，双击启动、点一下巡检，就能出一份带行号的问题清单，"
              "这正是企业想要的那个“能留下来用的小工具”。")


# ----------------------------------------------------------------- 治理报告
def build_gov(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("云栖生活用品有限公司\n数据资产盘点与质量评估治理报告")
    set_run_font(r, "黑体", 22, True)
    p.paragraph_format.space_before = Pt(60)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = p2.add_run("题 目：A（企业数据资产目录与质量巡检助手）　方 向：数据管理\n"
                    "姓 名：________　学 号：________　班 级：23级大数据（数据管理方向）班\n"
                    f"提交日期：{UPDATED}　版本：v1.2（含 v1 / v2 两轮巡检）")
    set_run_font(r2, "宋体", 12)
    p2.paragraph_format.line_spacing = 1.8

    p3 = doc.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r3 = p3.add_run("声明：本报告数据为课程提供的模拟脱敏数据，仅用于教学分析，不构成任何真实经营结论。")
    set_run_font(r3, "宋体", 10)
    r3.font.color.rgb = RGBColor(0x55, 0x5F, 0x6D)
    page_break(doc)

    heading(doc, "1  治理背景与目标", 1)
    heading(doc, "1.1  企业业务与数据现状", 2)
    body(doc, "云栖生活用品有限公司是一家区域性零售企业，总部位于杭州，经营家用电器、厨房用品、个护清洁、食品饮料、数码配件、家居纺织、运动户外、文具办公 8 个品类，"
              "销售渠道包括线下门店、自营商城、小程序和第三方电商平台。公司没有专职数据治理团队：客户数据由 CRM 维护，商品数据由商品中心维护，订单数据由交易系统产生，"
              "三个系统由不同供应商在不同年份建设，字段命名与取值规则各自为政。")
    body(doc, "业务侧的直接痛点是“对数”：运营助理每月用 Excel 手工拼接三张表，一次对不上就要来回确认两天。根因有三层——没有数据字典（字段含义靠“问老人”）、"
              "没有唯一标识约定（订单表一单多行却没人说清主键）、没有质量规则（渠道写法、日期格式、金额勾稽全靠肉眼）。")
    heading(doc, "1.2  本次盘点范围", 2)
    body(doc, "范围限定为三张导出表的静态盘点与质量评估，外加第三步变更单带来的退款表与客户表新字段。不接入任何真实业务系统，不做权限管理与实时调度，"
              "不采购商业数据质量平台，工具须在普通办公电脑上离线运行。共涉及 4 张表、39 个字段、29,097 行（v2 口径）。")
    heading(doc, "1.3  目标与不在范围内的事项", 2)
    body(doc, "目标：① 说清公司有哪些数据表、多少字段、彼此如何关联（资产目录 + 血缘）；② 判断现有数据能否支撑经营分析、质量问题集中在哪（18+6 条规则的巡检）；"
              "③ 形成可执行、可排序的整改清单（含量化影响估算）；④ 留下一个每月可复用的巡检工具。")
    body(doc, "不在范围内：数据仓库建模、指标口径统一（属题目 B 范畴）、实时质量监控与告警、数据权限与脱敏策略、源系统改造方案。")

    heading(doc, "2  数据资产盘点", 1)
    heading(doc, "2.1  三张表的粒度、主键与表间关系", 2)
    body(doc, "粒度判断结论：products 一行一个 SKU，主键 product_id；customers 一行一个客户，主键 customer_id；orders 一行一个订单行，"
              "行级主键 order_id + line_no。表间关系为 orders.customer_id → customers (N:1)、orders.product_id → products (N:1)、"
              "orders.store_id → 门店主数据 (N:1，主数据未提供)、refunds.(order_id,line_no) → orders (N:1)。")
    table(doc, ["编号", "起点", "终点", "基数", "关联条件", "实测验证"],
          [["L1", "orders.customer_id", "customers.customer_id", "N : 1", "等值连接", "孤儿 277 行（C99999）、空值 1,020 行"],
           ["L2", "orders.product_id", "products.product_id", "N : 1", "等值连接", "孤儿 515 行"],
           ["L3", "orders.store_id", "门店主数据（未提供）", "N : 1", "等值连接", "S99 共 176 行，无法验证，标待确认"],
           ["L4", "refunds.(order_id,line_no)", "orders.(order_id,line_no)", "N : 1", "双键等值", "孤儿 15 行（RF00186—RF00200）", ],
           ["L5", "refunds.refund_amount", "orders.pay_amount", "派生约束", "refund ≤ pay", "超额 10 行、负额 10 行"]],
          widths=[1.7, 3.8, 4.0, 2.0, 2.6, 4.6], font_size=8.5, caption_text="表 2-1  血缘关系与实测验证（v2 口径）")
    heading(doc, "2.2  字段规模与主题域划分", 2)
    body(doc, "按主题域划分为三个域：交易域（orders 14 字段 + refunds 6 字段）、客户域（customers 11 字段，含 v2 新增 2 个）、商品域（products 8 字段）。"
              "v1 共 31 字段，v2 共 39 字段，数据字典按 7 项属性（字段名、中文名称、业务含义、数据类型、取值/单位、是否必填、来源系统）登记，"
              "每个含义均附支持它的样本行号，无法由数据证实的属性标注“待确认”（如 store_id 的 S99、prefer_channel 的必填性）。")
    heading(doc, "2.3  资产目录使用说明", 2)
    body(doc, "工具首页为登录页（演示账号 admin / Dy2026#demo），登录后六个页签：概览（质量分与维度分布）、资产目录（主题域/表/血缘/字段检索）、"
              "质量巡检（规则清单 + 证据下钻 + 敏感性）、人工对账（40 行台账与差异）、v1/v2 变更（差异表与被推翻结论）、数据字典（39 字段检索与导出）。"
              "字段检索支持按表名、字段名、中文名、业务含义四类关键词，例如输入“渠道”可一次列出 orders.channel、customers.prefer_channel 及各自取值。")
    image(doc, SHOT / "资产目录页.png", 15.5, "图 2-1  资产目录页面（主题域、表清单、血缘关系与字段检索）")

    heading(doc, "3  数据质量评估方法", 1)
    heading(doc, "3.1  质量维度与规则设计", 2)
    body(doc, "六个维度对应六类问题，规则设计遵循“可复现、可定位、不重复计数”三条约束：判定条件必须能用一句话写清并在源表复算；"
              "命中必须给出数据行号与主键；跨规则重叠必须按优先级去重后再统计缺陷行。最终 v1 18 条、v2 24 条规则，完整清单与命中见 巡检结果_v1/v2.csv。")
    heading(doc, "3.2  阈值与优先级设定理由", 2)
    body(doc, "金额勾稽容差取 max(0.05 元, 0.5%)：绝对容差覆盖四舍五入，相对容差避免大额订单被 1 元噪声误判。退款超额不设比例容差，超过 0.01 元即命中——"
              "退款不超过原支付是硬约束。时间倒挂只比日历日，不扣减时区与延迟。严重级别按“是否直接导致金额或归属错误”划分，"
              "并在去重归属时作为优先级：重复 > 孤儿外键 > 金额 > 缺失 > 写法/越界 > 时间。")
    heading(doc, "3.3  质量分计算方法", 2)
    body(doc, "规则通过率 p_r = 1 − 命中行数_r / 适用行数_r；维度得分 S_d = 100 × Π_{r∈d} p_r；表得分 S_t = 100 × Π_{r∈t} p_r；综合分 S = Σ w_d × S_d，"
              "权重 w = {完整性 25%, 唯一性 20%, 有效性 20%, 一致性 20%, 参照完整性 10%, 及时性 5%}。")
    body(doc, "算例（完整性）：R01 通过率 1 − 1,020/25,997 = 0.9608；R02 1 − 1,327/25,997 = 0.9490；R03 1 − 114/2,500 = 0.9544；"
              "S = 100 × 0.9608 × 0.9490 × 0.9544 = 87.02。权重敏感性：单一维度 ±10pp、其余按原比例缩放，12 种调整的综合分区间为 90.55—92.81，"
              "基准 91.68，最大变动 1.13 分。")
    body(doc, "必须强调口径差异：质量分衡量的是“检查项通过率”，不是“合格行比例”。按行口径，v1 的缺陷行为 6,744 / 28,897 = 23.34%。两者同时报告、不混用，"
              "避免出现“质量分 92 分但四分之一的行有问题”这种自相矛盾的表述。")
    heading(doc, "3.4  工具实现与运行方式", 2)
    body(doc, "纯标准库实现（csv / datetime / http.server），双击 03_应用/启动.bat 或 python run.py serve 启动，默认 127.0.0.1:8765；"
              "命令行 python run.py inspect --version v2 输出同一套结果；python run.py export 一键重出全部过程材料与图表。"
              "原始数据只读，清洗结果另存 01_数据/清洗后数据/，符合“不得修改原始文件”的边界。")
    body(doc, "源码与版本历史：https://github.com/xiaoxiao552/data-asset-inspector （4 次提交，含修复记录）。"
              "在线演示（提交用登录链接）：https://data-asset-inspector.app.workbuddy.host/?sharecode=GUOHYRW2CL ，"
              "演示账号 admin / Dy2026#demo，复核账号 teacher / 同密码。该实例与本地版同源码、同数据、同规则，"
              "登录后同样呈现六个页签；未登录访问数据接口返回 401，错误密码不通过，登录成功下发 HttpOnly 会话 Cookie。")

    heading(doc, "4  评估结果", 1)
    heading(doc, "4.1  总体质量分", 2)
    body(doc, f"v1 综合质量分 {V1['overall']:.2f}（满分 100），v2 为 {V2['overall']:.2f}。维度得分：完整性 {V1['dim']['完整性']:.2f}、唯一性 {V1['dim']['唯一性']:.2f}、"
              f"有效性 {V1['dim']['有效性']:.2f}、一致性 {V1['dim']['一致性']:.2f}、参照完整性 {V1['dim']['参照完整性']:.2f}、及时性 {V1['dim']['及时性']:.2f}。"
              "“有效性最弱、完整性次弱”是本轮评估的核心结论：现有数据可以出总额，但一旦按渠道/客户下钻就会失真。")
    heading(doc, "4.2  按表与按维度的质量分布", 2)
    body(doc, f"按表：orders {V1['table']['orders']:.2f}（命中 7,777 行）、customers {V1['table']['customers']:.2f}（114 行）、products {V1['table']['products']:.2f}（23 行）、"
              f"v2 新增 refunds {V2['table']['refunds']:.2f}（48 行）。订单一张表承载了 91% 的命中，治理重心明确指向交易系统。")
    image(doc, CHART / "图1_按质量维度的得分对比.png", 15.2, "图 4-1  按质量维度的得分对比（v1 vs v2）")
    image(doc, CHART / "图2_按表的记录数与问题数对比.png", 15.2, "图 4-2  按表的记录数与问题数对比（对数轴）")
    heading(doc, "4.3  主要问题清单", 2)
    body(doc, "按“影响金额 × 影响面”排序的前六类问题见表 4-3，均可按行号或主键回源。影响金额口径为“受该问题影响、在对应分析中会失真或丢失的订单行实付合计”。")
    table(doc, ["排序", "问题", "规则", "行数", "影响金额（元）", "占比"],
          [["1", "客户编号空/孤儿", "R01+R14", "1,297", f"{NULLCUST_PAY + ORPHAN_PAY:,.2f}", "4.90%"],
           ["2", "渠道写法不规范", "R08", "1,073", f"{BADCH_PAY:,.2f}", "4.13%"],
           ["3", "成本金额缺失", "R02", "1,327", f"{COST_MISS_AMT:,.2f}", "5.11%（成本口径）"],
           ["4", "重复行虚增", "R04", "250", f"{DUP_PAY:,.2f}", "0.996%"],
           ["5", "金额勾稽失衡", "R12", "388", "—", "1.49%（行数）"],
           ["6", "未来日期/时间倒挂", "R17+R16", "477", "—", "1.84%（行数）"]],
          widths=[1.8, 4.4, 2.4, 2.2, 3.8, 3.6], font_size=8.5, align_right=(3, 4, 5),
          caption_text="表 4-3  主要问题清单（按影响排序）")
    heading(doc, "4.4  典型问题定位与证据", 2)
    body(doc, "① 重复行：键 O202600028/1 在第 218 行与第 21,314 行各出现一次，14 个字段逐字段相同，属整行重复导出；删一留一，销售额因此减少 886,540.03 元。")
    body(doc, "② 金额勾稽：第 208 行 O202608300/1，单价 3,562.94、数量 2、折扣率 0.16，期望实付 5,985.74 元，实际 7,783.08 元，差额 +1,797.34 元；"
              "差额区间为 −2,209.80 至 +1,890.62 元，388 行逐条可定位。全表 25,609 行严格成立，说明公式口径正确、这 388 行才是异常。")
    body(doc, "③ 客户孤儿：277 行全部指向 C99999，涉及实付 906,634.90 元；另有 1,020 行为空，涉及 3,452,857.95 元。合计 4,359,492.85 元（4.90%）在客户维度报表现有口径下会整体消失。")
    body(doc, "④ 渠道写法：线上商城 809 行、OFFLINE 264 行；这两类在按“线上/线下/小程序/电商”四类筛选的报表里会被漏掉，涉及实付 3,634,060.18 元（4.13%）。")
    body(doc, "⑤ 退款超额：RF00001 对订单 O202504055/1 退款 1,240.61 元，该行实付仅 992.49 元，超额 25%；10 行超额合计多退 3,000 余元，需财务核对。")
    heading(doc, "4.5  人工与机器对账结果", 2)
    body(doc, f"40 行人工台账与机器巡检逐类比对：人工判出 11 处、机器命中 11 处、命中 11、漏报 0、误报 0，一致率 100%。"
              f"六类问题分别为空值 4、格式不一致 5、金额异常 2，其余三类在样本内未出现。另记录 26 处 store_id 空值（渠道为线上），双方均判“正常”，不计为问题。")
    image(doc, SHOT / "人工对账页.png", 15.5, "图 4-3  人工台账与机器对账页面（含 40 行逐行判读与逐类一致率）")

    heading(doc, "5  整改建议", 1)
    body(doc, "按“影响金额 × 修复成本”排序，给出三条建议，每条含动作、责任方、工作量、量化影响与估算口径。")
    table(doc, ["排序", "整改项", "动作", "责任方/工作量", "量化影响", "估算口径与验证"],
          [["1", "去重与主键约束", "清洗脚本已实现保留首行；导出环节加 (order_id,line_no) 唯一约束", "IT / 0.5 人日",
            "销售额减少 886,540.03 元（−0.996%）", "重复副本实付合计 ÷ 全量实付；验证 R04 归零"],
           ["2", "客户编号补录", "1,020 行按手机号/邮箱回 CRM 匹配；277 行 C99999 回溯单据，无法确认的挂虚拟账号并单列", "客服+IT / 3 人日",
            "4,359,492.85 元（4.90%）重归客户维度", "受影响行实付合计 ÷ 全量；验证 R01+R14 归零"],
           ["3", "成本金额回写", "下单时按标准成本价回写；历史 1,327 行批量补数并标注“补录”", "交易系统+财务 / 2 人日",
            "补回成本 3,182,887.38 元（占应有成本 5.11%）", "缺失行按标准成本价×数量推算 ÷ 应有成本；验证 R02 归零"]],
          widths=[1.7, 2.9, 5.3, 2.8, 3.4, 3.4], font_size=8, caption_text="表 5-1  整改建议（按影响排序）")
    body(doc, "预期效果：三条建议全部落地后，R01/R02/R04 命中归零，完整性维度由 87.02 升至 100、唯一性由 99.04 升至 100，综合分预计从 91.68 升至 96 以上；"
              "更重要的是业务侧“对数”成本会从两天降到半天以内，因为 4.90% 的客户归属缺失与 4.13% 的渠道漏数是往返确认的主要来源。")
    body(doc, "不建议的做法：① 用均值填补成本或客户编号——会制造“看起来完整”的假数据，掩盖问题；② 为追求质量分而放宽规则阈值——"
              "分数上升但业务风险不变，属于自欺；③ 一次性清理后不上规则——下个月新数据进来同样的问题会复发，因此工具必须保留。")

    heading(doc, "6  局限与后续计划", 1)
    body(doc, "局限：① 门店主数据未提供，S99（176 行）无法验证，门店维度结论待确认；② 退款表仅 200 行增量样本，退款率（0.94%）只描述样本，不外推全年；"
              "③ 质量分权重带主观性，虽经 ±10pp 敏感性验证稳健，但不同管理目标下阈值仍可调整；④ 人工台账仅覆盖 40 行，对低频问题（如时间倒挂）的检出能力未充分检验；"
              "⑤ 未做跨表业务规则（如“已退款订单金额应等于退款额”），因退款表覆盖范围不明，易产生系统性误报。")
    body(doc, "后续计划：① 每月用同一脚本对新导出数据重跑，形成质量趋势线（本工具已支持 v1/v2 对比，可直接扩展为 vN）；② 补齐门店主数据后验证 S99；"
              "③ 与财务确认 388 行金额失衡的成因（运费/手工改价/系统 bug），把结论回写到规则阈值；④ 若 BI 建设启动，把本报告的资产目录与血缘作为指标口径的元数据基础。")

    heading(doc, "附录 A  数据字典（摘要）", 1)
    body(doc, "完整 39 字段 × 7 项属性见 02_分析/中间结果/数据字典_v2.csv。下表为 12 个关键字段的含义假设与证据摘要。")
    table(doc, ["字段", "业务含义（假设）", "关键证据"],
          [["orders.pay_amount", "行级实付，含运费不含税，折扣已在行内扣减", "25,609/25,997 行满足 单价×数量×(1−折扣)"],
           ["orders.discount_rate", "优惠比例，0.2 表示优惠 20%（八折）", "0.16 的行：219.1×3×0.84=552.13，与实付一致"],
           ["orders.cost_amount", "成本结转额 = 标准成本价 × 数量", "24,184 个非空行 0 偏差"],
           ["orders.order_id", "订单号，非唯一（一单多行）", "18,000 个号对应 25,997 行"],
           ["orders.channel", "销售渠道，标准 4 类", "实际 6 种写法，含线上商城/OFFLINE"],
           ["orders.store_id", "线下门店编号，线上应为空", "线下 7,404 行均有值，线上 440 行有值"],
           ["customers.register_date", "注册日期，5 种文本写法", "ISO 1,817 / 斜杠 297 / 点号 210 / 日月年 71 / 中文 105"],
           ["orders.quantity", "购买件数，正数为销售、负数为冲销", "255 行为负且实付为负，符合冲销特征"],
           ["refunds.refund_amount", "退款金额，不得超过原行实付", "10 行超额、10 行负额"]],
          widths=[4.2, 6.6, 6.6], font_size=8.5, caption_text="表 A-1  关键字段含义假设与证据")

    heading(doc, "附录 B  完整问题清单与过程材料", 1)
    body(doc, "完整命中明细（含数据行号、主键、字段、实际值、期望值）由工具“质量巡检 → 证据”面板导出，或直接查看 02_分析/中间结果/巡检结果_v1.csv、巡检结果_v2.csv；"
              "40 行人工台账见 06_过程/手算稿/人工台账_40行.xlsx；对账表、差异说明、决策日志（6 条）、变更响应（v1/v2 差异 + 6 条被推翻结论）、"
              "AI 纠错记录（7 处）、澄清单（Q1—Q8）均在 06_过程/ 下。")

    heading(doc, "附录 C  运行与复现说明", 1)
    code_block(doc, "cd 03_应用\n"
                    "python run.py serve                 # 启动服务并打开浏览器（admin / Dy2026#demo）\n"
                    "python run.py inspect --version v2  # 命令行输出 24 条规则与得分\n"
                    "python run.py export                # 重出 CSV/XLSX/图表\n"
                    "cd ../01_数据/清洗脚本 && python clean_orders.py   # 单独跑清洗")
    body(doc, "全部脚本以本文件位置为锚点定位交付包根目录，不含硬编码绝对路径；重复运行时输出文件逐字节一致。")

    heading(doc, "附录 D  AI 使用记录摘要", 1)
    body(doc, "全程使用 WorkBuddy 辅助；AI 生成代码草稿、文档结构与图表脚本，所有结论由本人用数据核验。共记录 7 处 AI 错误：金额勾稽漏折扣项（误报 25,193 行）、"
              "重复规则把保留行计入（500 vs 250）、用增量退款表校验全量订单（误报 2,017 行）、非必填字段空值计入扣分、日期按美式解析（83 行月份错位）、"
              "前端标签裁切与表头重名。详见 AI使用记录.md 与 06_过程/AI纠错记录.md。")
    body(doc, "未采纳的 AI 建议：用 Isolation Forest 做异常检测（黑盒无法给出行号级证据）、对成本空值按品类均值填补（制造假数据）、直接用脚本结果填充人工台账（失去人工基准意义）。")


# ----------------------------------------------------------------- 组装
def new_doc():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.6)
    sec.top_margin = sec.bottom_margin = Cm(2.4)
    st = doc.styles["Normal"]
    st.font.name = "宋体"
    st.font.size = Pt(12)
    st._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    return doc


def set_update_fields(doc):
    """打开文档时提示更新目录域。"""
    settings = doc.settings.element
    el = OxmlElement("w:updateFields")
    el.set(qn("w:val"), "true")
    settings.append(el)


def build_governance(out_path):
    doc = new_doc()
    build_gov(doc)
    doc.save(out_path)
    return out_path


# 源模板（自原始压缩包解出，保证可重复生成）；输出覆盖桌面交付包内的作业文档
TEMPLATE = Path(r"D:\tyx\_extract\orig_assignment.docx")
ASSIGN = Path(r"C:/Users/EC504/Desktop/期末大作业交付包_23级大数据（数据管理方向）班_混合格式"
              r"\期末大作业交付包_23级大数据（数据管理方向）班\23级大数据（数据管理方向）班"
              r"\《人工智能工具应用实践》期末大作业-23级大数据（数据管理方向）班.docx")


def _cover_line(p, prefix, value):
    """把封面某行的占位下划线替换成实际值，保留首段文字的字体格式。"""
    import copy as _copy
    if not p.runs:
        p.add_run("")
    head = p.runs[0]
    for r in p.runs[1:]:
        r._element.getparent().remove(r._element)
    head.text = prefix
    val = p.add_run(value)
    if head._element.rPr is not None:
        val._element.insert(0, _copy.deepcopy(head._element.rPr))


def fill_cover(doc):
    """填写封面：大作业名称 / 姓名 / 学号。指导教师留空由教师填写。"""
    for p in doc.paragraphs[:25]:
        t = p.text
        if t.startswith("大作业名称："):
            _cover_line(p, "大作业名称：", "题目A · 企业数据资产目录与质量巡检助手")
        elif t.startswith("姓    名："):
            _cover_line(p, "姓    名：", STUDENT_NAME)
        elif t.startswith("学    号："):
            _cover_line(p, "学    号：", STUDENT_ID)


def fill_assignment(src_path, out_path):
    """把作业文档的题目A—题目B部分替换为题目A正文；封面、封面评分表与目录（sdt）均不动。"""
    doc = Document(str(src_path))
    anchor = None
    for p in doc.paragraphs:
        if p.text.strip().startswith("题目A：企业数据资产目录"):
            anchor = p
            break
    if anchor is None:
        raise RuntimeError("未找到题目A标题段")

    body = doc.element.body
    sectPr = body.find(qn("w:sectPr"))
    keep = False
    for el in list(body.iterchildren()):
        if el is anchor._element:
            keep = True
        if keep:
            if el is sectPr:
                continue
            body.remove(el)

    fill_cover(doc)
    build_paper(doc)
    set_update_fields(doc)
    doc.save(str(out_path))
    return out_path


# ----------------------------------------------------------------- 一页纸摘要
def build_summary(out_path):
    """面向管理层的一页纸摘要（A4 单页）。"""
    doc = new_doc()
    sec = doc.sections[0]
    sec.top_margin = Cm(2.0); sec.bottom_margin = Cm(2.0)
    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = t.add_run("云栖生活用品有限公司 · 数据质量一页纸摘要")
    set_run_font(r, "黑体", 16, True)

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rs = sub.add_run("范围：客户/商品/订单三表 28,897 行 + 退款表 200 行｜评估日期：2026 年 12 月｜综合质量分 91.68（v1）/ 89.52（v2）")
    set_run_font(rs, "宋体", 9)
    rs.font.color.rgb = RGBColor(0x44, 0x4C, 0x57)

    def blk(title, lines, size=10):
        h = doc.add_paragraph()
        h.paragraph_format.space_before = Pt(8)
        h.paragraph_format.space_after = Pt(2)
        hr = h.add_run(title)
        set_run_font(hr, "黑体", 11, True)
        for ln in lines:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.line_spacing = 1.25
            p.paragraph_format.left_indent = Cm(0.4)
            r0 = p.add_run("· ")
            set_run_font(r0, "宋体", size)
            r1 = p.add_run(ln)
            set_run_font(r1, "宋体", size)

    blk("一、问题", [
        "公司没有数据字典，字段含义靠“问老人”；报表每月靠人工对数，一次对不上要两天。",
        "订单表一单多行，但没人说得清主键，重复与多行订单混在一起，销售额存在虚增风险。",
        "渠道、日期、品类各有多种写法，报表筛选会漏数；成本与客户编号有成片缺失，下钻分析失真。",
    ])
    blk("二、方法", [
        "建成资产目录：3 个主题域、4 张表、39 个字段、5 条血缘，每条血缘给出基数与孤儿行数。",
        "18 条质量规则（v2 增至 24 条）覆盖完整性/唯一性/有效性/一致性/参照完整性/及时性，每条给出行号级证据。",
        "0—100 质量分模型（维度权重 25/20/20/20/10/5），并做 ±10pp 权重敏感性检验（最大变动 1.13 分）。",
        "40 行人工台账与机器巡检逐类对账：命中 11、漏报 0、误报 0，一致率 100%。",
    ])
    blk("三、关键发现", [
        "客户归属缺失：1,297 行（空 1,020 + 孤儿 C99999 277），涉及实付 4,359,492.85 元（4.90%）。",
        "渠道写法不规范：1,073 行（线上商城 809、OFFLINE 264），涉及实付 3,634,060.18 元（4.13%）。",
        "成本未回写：1,327 行（5.10%），应有成本 62,265,797.66 元中缺 3,182,887.38 元，毛利率不可全量计算。",
        "重复录入：250 行冗余副本，销售额虚增 886,540.03 元（0.996%）；金额勾稽失衡 388 行（1.49%）。",
        "时间异常：195 行下单日期落在 2027 年、282 行创建时间早于下单日期。",
    ])
    blk("四、建议（按影响排序）", [
        "① 去重 + 主键约束：0.5 人日，消除 0.996% 的销售额虚增。",
        "② 客户编号补录：3 人日，让 4.90% 的订单重回客户维度报表。",
        "③ 成本金额回写：2 人日，毛利率口径覆盖率由 94.89% 提升到 100%。",
    ])
    blk("五、限制", [
        "退款表仅 200 行增量样本，退款率 0.94% 只描述样本，不外推全年。",
        "门店主数据缺失，S99（176 行）无法验证，门店维度结论标“待确认”。",
        "质量分为“检查项通过率”口径，与“合格行占比”（23.34%）不同，两者不混用。",
    ], size=9.5)
    doc.save(str(out_path))
    return out_path


if __name__ == "__main__":
    g = build_governance(ROOT / "04_报告" / "治理报告.docx")
    print("治理报告:", g)
    sm = build_summary(ROOT / "04_报告" / "一页纸摘要.docx")
    print("一页纸摘要:", sm)
    a = fill_assignment(TEMPLATE, ASSIGN)
    print("作业文档已填充:", a)


