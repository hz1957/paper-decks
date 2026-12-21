#!/usr/bin/env python3
"""Build 述职 PPTX pages from the template. Usage: python3 build_pptx.py [page ...]"""
import copy
import sys
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent
TEMPLATE = ROOT / "materials" / "模板-2026年HKRI-AI年终述职_小组_人名.pptx"

BLUE = "0028AA"
NAVY = "001964"
CYAN = "00A5FF"
RED = "FF2841"
INK = "000000"
GREY = "595959"
LIGHT = "F1F3FD"
LIGHT2 = "F2F4FD"
RULE = "E3E7F0"
FONT = "微软雅黑"


# ---------------------------------------------------------------- helpers
def _el(tag, **attrs):
    e = etree.SubElement(etree.Element("dummy"), qn(tag)) if False else None
    from pptx.oxml import parse_xml
    from pptx.oxml.ns import nsdecls
    attr = " ".join(f'{k}="{v}"' for k, v in attrs.items())
    return parse_xml(f"<{tag} {nsdecls('a', 'p')} {attr}/>")


def style_run(run, size=10, bold=False, color=None, name=FONT, spc=None, kern=None):
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.name = name
    if color:
        f.color.rgb = RGBColor.from_string(color)
    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", "zh-CN")
    rPr.set("altLang", "en-US")
    if spc is not None:
        rPr.set("spc", str(spc))
    if kern is not None:
        rPr.set("kern", str(kern))
    for tag in ("a:ea", "a:cs"):
        e = rPr.find(qn(tag))
        if e is None:
            e = etree.SubElement(rPr, qn(tag))
        e.set("typeface", name)


def fill_tf(tf, paras, anchor=MSO_ANCHOR.MIDDLE, margins=(0.04, 0.02, 0.04, 0.02),
            align=PP_ALIGN.LEFT, line_spacing=0.95, space_after=0):
    """paras: list of paragraphs; each paragraph is a list of (text, style_dict)."""
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left, tf.margin_top, tf.margin_right, tf.margin_bottom = [Inches(m) for m in margins]
    tf.clear()
    for i, runs in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        if space_after:
            p.space_after = Pt(space_after)
        for text, st in runs:
            r = p.add_run()
            r.text = text
            style_run(r, **st)
    return tf


def add_box(slide, x, y, w, h, fill=None, line=None, line_w=0.75, dash=None,
            shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE and radius is not None:
        s.adjustments[0] = radius
    s.shadow.inherit = False
    if fill:
        s.fill.solid()
        s.fill.fore_color.rgb = RGBColor.from_string(fill)
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = RGBColor.from_string(line)
        s.line.width = Pt(line_w)
        if dash:
            ln = s.line._get_or_add_ln()
            d = etree.SubElement(ln, qn("a:prstDash"))
            d.set("val", dash)
    else:
        s.line.fill.background()
    return s


def add_textbox(slide, x, y, w, h, paras, **kw):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    fill_tf(tb.text_frame, paras, **kw)
    return tb


def add_arrow(slide, x1, y1, x2, y2, color=BLUE, width=1.25, head=True):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = RGBColor.from_string(color)
    c.line.width = Pt(width)
    if head:
        ln = c.line._get_or_add_ln()
        te = etree.SubElement(ln, qn("a:tailEnd"))
        te.set("type", "triangle")
        te.set("w", "med")
        te.set("len", "med")
    return c


def _set_cell_border(cell, side, color=None, width_pt=0.75):
    tcPr = cell._tc.get_or_add_tcPr()
    tag = {"L": "a:lnL", "R": "a:lnR", "T": "a:lnT", "B": "a:lnB"}[side]
    for e in tcPr.findall(qn(tag)):
        tcPr.remove(e)
    ln = etree.Element(qn(tag))
    ln.set("w", str(int(width_pt * 12700)))
    ln.set("cap", "flat")
    ln.set("cmpd", "sng")
    ln.set("algn", "ctr")
    if color:
        sf = etree.SubElement(ln, qn("a:solidFill"))
        c = etree.SubElement(sf, qn("a:srgbClr"))
        c.set("val", color)
        d = etree.SubElement(ln, qn("a:prstDash"))
        d.set("val", "solid")
    else:
        etree.SubElement(ln, qn("a:noFill"))
    order = ["a:lnL", "a:lnR", "a:lnT", "a:lnB"]
    idx = order.index(tag)
    inserted = False
    for i, child in enumerate(list(tcPr)):
        if child.tag in [qn(t) for t in order[idx + 1:]] or child.tag not in [qn(t) for t in order]:
            tcPr.insert(i, ln)
            inserted = True
            break
    if not inserted:
        tcPr.append(ln)


def add_table(slide, x, y, col_widths, rows, row_heights, font_size=8.5,
              highlight_rows=(), header_size=None, col_align=None, body_bold_cols=()):
    nrow, ncol = len(rows), len(rows[0])
    total_w = sum(col_widths)
    total_h = sum(row_heights)
    gf = slide.shapes.add_table(nrow, ncol, Inches(x), Inches(y), Inches(total_w), Inches(total_h))
    tbl = gf.table
    tbl.first_row = False
    tbl.horz_banding = False
    tblPr = tbl._tbl.tblPr
    for sid in tblPr.findall(qn("a:tableStyleId")):
        tblPr.remove(sid)
    for j, w in enumerate(col_widths):
        tbl.columns[j].width = Inches(w)
    for i, h in enumerate(row_heights):
        tbl.rows[i].height = Inches(h)
    header_size = header_size or font_size
    col_align = col_align or [PP_ALIGN.LEFT] * ncol
    for i, row in enumerate(rows):
        is_head = i == 0
        for j, val in enumerate(row):
            cell = tbl.cell(i, j)
            cell.margin_left = Inches(0.07)
            cell.margin_right = Inches(0.05)
            cell.margin_top = Inches(0.01)
            cell.margin_bottom = Inches(0.01)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            if is_head:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string(LIGHT)
            elif (i - 1) in highlight_rows:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string(LIGHT2)
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string("FFFFFF")
            tf = cell.text_frame
            tf.word_wrap = True
            tf.clear()
            p = tf.paragraphs[0]
            p.alignment = col_align[j]
            p.line_spacing = 0.95
            r = p.add_run()
            r.text = str(val)
            if is_head:
                style_run(r, size=header_size, bold=True, color=BLUE)
            else:
                color = INK
                bold = j in body_bold_cols
                if j == ncol - 1:
                    color, bold = BLUE, True
                style_run(r, size=font_size, bold=bold, color=color)
            for side in ("L", "R", "T"):
                _set_cell_border(cell, side, None)
            _set_cell_border(cell, "B", RULE, 0.75)
    return gf


def set_title(slide, prefix, rest):
    t = slide.shapes.title
    t.left, t.top, t.width, t.height = Inches(0.52), Inches(0.10), Inches(12.16), Inches(0.56)
    tf = t.text_frame
    tf.clear()
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    r1 = p.add_run()
    r1.text = prefix
    style_run(r1, size=28, bold=False, spc=100, kern=400)
    r2 = p.add_run()
    r2.text = rest
    style_run(r2, size=28, bold=True, color=BLUE, spc=100, kern=400)


def new_deck(layout_name="标题与内容", page_num=1):
    prs = Presentation(str(TEMPLATE))
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = sldId.get(qn("r:id"))
        prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)
    layout = next(l for l in prs.slide_layouts if l.name == layout_name)
    slide = prs.slides.add_slide(layout)
    for sh in list(slide.placeholders):
        if sh.placeholder_format.idx == 13:
            sh._element.getparent().remove(sh._element)
    # copy the slide-number placeholder from template slide 5
    tpl = Presentation(str(TEMPLATE))
    for sh in tpl.slides[4].shapes:
        if sh.is_placeholder and sh.placeholder_format.idx == 12:
            el = copy.deepcopy(sh._element)
            for t in el.iter(qn("a:t")):
                t.text = str(page_num)
            slide.shapes._spTree.append(el)
            break
    return prs, slide


# ---------------------------------------------------------------- page 01
def build_01():
    prs, slide = new_deck()
    set_title(slide, "二、", "核心工作与成果 – 平台总览")

    # 结论条
    bar = add_box(slide, 0.60, 1.05, 12.16, 0.50, fill=LIGHT, radius=0.14)
    fill_tf(bar.text_frame, [
        [("围绕 RetroNova 智能体工作流，负责评测基准搭建、五模型评估与择优引入、领域后训练方案、正向验证选型及融合排序；同时独立探索自主规划逆合成 Agent 与分子生成方向。",
          dict(size=10.5, bold=True, color=BLUE))],
    ], margins=(0.14, 0.04, 0.14, 0.04), align=PP_ALIGN.LEFT, line_spacing=1.05)

    # A 标题行
    add_textbox(slide, 0.60, 1.70, 6.0, 0.24,
                [[("A  RetroNova 智能体工作流", dict(size=11.5, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, 6.00, 1.70, 6.76, 0.24,
                [[("浅蓝框 = 我直接评估、选型或优化的环节 · 白框 = 通用工程与评测对齐环节", dict(size=8.5, color=GREY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

    # 平台工作流 8 节点
    node_w, gap, x0 = 2.56, 0.64, 0.60
    xs = [x0 + i * (node_w + gap) for i in range(4)]
    row1_y, row2_y, node_h = 1.98, 2.98, 0.72
    # (title, sub, highlighted)
    row1 = [
        ("目标分子", "电解液目标分子输入", False),
        ("多模型并行召回", "RetroChimera / RetroReasoner / RXNGraphormer / RSGPT / AiZynthFinder", True),
        ("规范化去重合并", "格式统一 · 合法性校验 · 原子守恒 · 去重", False),
        ("文献融合", "文献路线并入候选池 · 保留来源标记", False),
    ]
    row2 = [
        ("前驱物过滤 / 展开 / 可购性增强", "底物库 · 商业可购与合规校验 · 多步展开", False),
        ("正向验证", "单步正反应 round-trip 校验 · FlowER → Chemformer", True),
        ("多维评分与融合排序", "来源 θ + 路线特征 φ + 偏好学习 · 文献置顶", True),
        ("排序输出", "Top-K 候选路线 + 评价依据", False),
    ]
    for row, y in ((row1, row1_y), (row2, row2_y)):
        for i, (title, sub, hi) in enumerate(row):
            fill_c = LIGHT if hi else "FFFFFF"
            line_c = BLUE if hi else "CBD4E6"
            line_w = 1.0 if hi else 0.75
            b = add_box(slide, xs[i], y, node_w, node_h, fill=fill_c, line=line_c, line_w=line_w, radius=0.10)
            fill_tf(b.text_frame, [
                [(title, dict(size=10, bold=True, color=BLUE if hi else INK))],
                [(sub, dict(size=7.5, bold=False, color=GREY))],
            ], margins=(0.07, 0.03, 0.07, 0.03), align=PP_ALIGN.CENTER, line_spacing=1.0, space_after=2)
    # 行内箭头
    for y in (row1_y + node_h / 2, row2_y + node_h / 2):
        for i in range(3):
            add_arrow(slide, xs[i] + node_w + 0.06, y, xs[i + 1] - 0.06, y)
    # 换行连接：行1 末 → 行2 首
    mid_y = (row1_y + node_h + row2_y) / 2
    add_arrow(slide, xs[3] + node_w / 2, row1_y + node_h, xs[3] + node_w / 2, mid_y, head=False)
    add_arrow(slide, xs[3] + node_w / 2, mid_y, xs[0] + node_w / 2, mid_y, head=False)
    add_arrow(slide, xs[0] + node_w / 2, mid_y, xs[0] + node_w / 2, row2_y - 0.02)

    # 下半区：左 2x2（B 平台工作流内核心工作） + 右 1x2（C 独立延伸方向）
    add_textbox(slide, 0.60, 3.92, 7.86, 0.24,
                [[("B  平台工作流内核心工作", dict(size=11.5, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, 8.76, 3.92, 4.00, 0.24,
                [[("C  独立延伸方向", dict(size=11.5, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)

    b_cards = [
        ("01｜评测基准 · P02", "覆盖工作流全流程",
         "自建零泄露电解液基准与统一口径；企业指标接入排序特征。"),
        ("02｜模型评估与择优 · P03", "多模型并行召回 · 正向验证",
         "五模型评估择优引入主力；正反应验证 FlowER 换为 Chemformer。"),
        ("03｜RetroReasoner 后训练 · P04左", "多模型并行召回 · 单步增强",
         "设计电解液领域后训练方案，提升单步 LLM 召回覆盖。"),
        ("04｜融合排序模型 · P04右", "多维评分与融合排序",
         "实现 Level 1–3 融合打分，支撑文献置顶与专家偏好校准。"),
    ]
    cw_b, gap_bx, ch, gap_y = 3.84, 0.18, 0.94, 0.14
    for idx, (head, scope, desc) in enumerate(b_cards):
        col, row = idx % 2, idx // 2
        cx = 0.60 + col * (cw_b + gap_bx)
        cy = 4.22 + row * (ch + gap_y)
        c = add_box(slide, cx, cy, cw_b, ch, fill=LIGHT2, radius=0.09)
        fill_tf(c.text_frame, [
            [(head, dict(size=10, bold=True, color=BLUE))],
            [(scope, dict(size=8.5, bold=True, color=NAVY))],
            [(desc, dict(size=8.8, bold=False, color=INK))],
        ], anchor=MSO_ANCHOR.MIDDLE, margins=(0.14, 0.06, 0.14, 0.06),
           align=PP_ALIGN.LEFT, line_spacing=1.10, space_after=3)

    c_cards = [
        ("05｜自主规划逆合成 Agent · P05", "多轮自主规划 · 独立方向",
         "跳出固定工作流限制，面向多轮断键决策、工具调用与迭代修正。"),
        ("06｜分子生成", "候选分子设计 · 独立方向",
         "面向电解液新分子候选结构生成，开展代表模型调研与对比测试。"),
    ]
    for row, (head, scope, desc) in enumerate(c_cards):
        cy = 4.22 + row * (ch + gap_y)
        c = add_box(slide, 8.76, cy, 4.00, ch, fill="FFFFFF", line=BLUE, line_w=1.0, radius=0.09)
        fill_tf(c.text_frame, [
            [(head, dict(size=10, bold=True, color=BLUE))],
            [(scope, dict(size=8.5, bold=True, color=NAVY))],
            [(desc, dict(size=8.8, bold=False, color=INK))],
        ], anchor=MSO_ANCHOR.MIDDLE, margins=(0.14, 0.06, 0.14, 0.06),
           align=PP_ALIGN.LEFT, line_spacing=1.10, space_after=3)

    out = ROOT / "01_平台总览.pptx"
    prs.save(str(out))
    print("saved", out)


# ---------------------------------------------------------------- page 02
def build_02():
    prs, slide = new_deck(page_num=2)
    set_title(slide, "二、", "核心工作与成果 – 评测基准：设计与搭建")

    BORDER = "CBD4E6"
    SNAP = ROOT / "materials" / "benchmarks" / "benchmark browser snapshot.png"

    # 结论条
    bar = add_box(slide, 0.60, 0.98, 12.16, 0.40, fill=LIGHT, radius=0.14)
    fill_tf(bar.text_frame, [
        [("自建电解液零泄露 benchmark：Tier 1 + Tier 2 主体共 165 条目 / 168 金步 / 166 唯一反应；另设 ORD 校准集 Tier 0 共 233 条用于流程校准与 GTAR 参照。",
          dict(size=9.5, bold=True, color=BLUE))],
    ], margins=(0.14, 0.03, 0.14, 0.03), align=PP_ALIGN.LEFT, line_spacing=1.05)

    def sec_hdr(x, y, w, num, title, right_hint=None):
        badge = add_box(slide, x, y + 0.02, 0.30, 0.22, fill=BLUE, radius=0.18)
        fill_tf(badge.text_frame, [[(num, dict(size=8.5, bold=True, color="FFFFFF"))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
        add_textbox(slide, x + 0.36, y, w - 0.36, 0.26,
                    [[(title, dict(size=10.8, bold=True, color=BLUE))]],
                    margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
        if right_hint:
            add_textbox(slide, x + w * 0.42, y + 0.02, w * 0.58, 0.22,
                        [[(right_hint, dict(size=7.8, color=GREY))]],
                        margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

    # ================= A: 为什么自建 + 设计四原则 (x=0.60, w=4.72) =================
    sec_hdr(0.60, 1.50, 4.72, "01", "为什么自建与设计四原则")
    add_box(slide, 0.60, 1.80, 4.72, 0.90, fill=LIGHT2, line=BORDER, line_w=0.6, radius=0.08)
    why_lines = [
        [("防记忆虚高：", dict(size=8.0, bold=True, color=BLUE)),
         ("开源模型多训于 USPTO / ORD，拿公开库做考题测的是记忆", dict(size=7.8, color=INK))],
        [("领域结构缺失：", dict(size=8.0, bold=True, color=BLUE)),
         ("公开库偏药物化学，氟代醚 / 磺酸酯 / B·Si·P 电解液极少", dict(size=7.8, color=INK))],
        [("原集样本不足：", dict(size=8.0, bold=True, color=BLUE)),
         ("原有内部集仅约 30 条，标准误 ~9%，难以支撑模型选型", dict(size=7.8, color=INK))],
    ]
    add_textbox(slide, 0.68, 1.84, 4.56, 0.82, why_lines,
                anchor=MSO_ANCHOR.MIDDLE, margins=(0.04, 0.02, 0.04, 0.02),
                align=PP_ALIGN.LEFT, line_spacing=1.12, space_after=2)

    principles = [
        ("彻底防泄露", "能力分只来自确定未见过的新题"),
        ("强领域相关", "只收录电解液特征化学空间"),
        ("难度分层", "A/B/C/D 四带，避免全员零分"),
        ("总量克制", "题精而不多，每条均有文献证据"),
    ]
    pw, pgx, ph, pgy = 2.31, 0.10, 0.41, 0.07
    for idx, (pt, pd) in enumerate(principles):
        col, row = idx % 2, idx // 2
        px = 0.60 + col * (pw + pgx)
        py = 2.76 + row * (ph + pgy)
        pb = add_box(slide, px, py, pw, ph, fill="FFFFFF", line=BLUE, line_w=0.75, radius=0.10)
        fill_tf(pb.text_frame, [
            [(pt, dict(size=8.2, bold=True, color=BLUE))],
            [(pd, dict(size=7.2, bold=False, color=GREY))],
        ], anchor=MSO_ANCHOR.MIDDLE, margins=(0.08, 0.02, 0.06, 0.02),
           align=PP_ALIGN.LEFT, line_spacing=1.0)

    # ================= B: 数据构成表 (x=5.50, w=7.26) =================
    sec_hdr(5.50, 1.50, 7.26, "02", "数据构成 · Tier 1 / Tier 2 / Tier 0", "零泄露主体 165 条目 / 168 金步 / 166 唯一反应")
    b_rows = [
        ["数据集", "规模", "来源、化学覆盖与定位"],
        ["Tier 1\n专家金标", "110 条目 / 96 金步\n95 唯一反应",
         "2024–2026 顶刊手工收集与逐条核验；C / D 带零泄露难题，用于归因与盲测；氟代醚 34 · S/P 添加剂 35 · B/Si 8 · 多官能团 19（23 步证据不足挂起）。"],
        ["Tier 2\n时间外推", "66 条目 / 72 金步\n71 唯一反应",
         "2022+ 开放文献 + 2023+ 专利工作实施例；B 带判别主战场（已知 2/3、全新 ≤1/3）；离子液体 13 · 硼酸酯 15 · 添加剂 16 · 碳酸酯/盐/溶剂等。"],
        ["Tier 0\nORD 校准", "233 条金标",
         "ORD USPTO 1976–2016：电解液过滤 247,337 → 去重 151,251 → 分层抽样 251 → 硬校验 233；不测能力，专用于 A 带流程校准与 GTAR 大样本参照。"],
    ]
    tbl_shape = add_table(slide, 5.50, 1.80, [1.18, 1.44, 4.64], b_rows,
                          [0.24, 0.48, 0.48, 0.44], font_size=7.6, header_size=8.0,
                          highlight_rows=(0, 1),
                          col_align=[PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.LEFT],
                          body_bold_cols=(0,))
    for r_idx in range(1, 4):
        cell = tbl_shape.table.cell(r_idx, 2)
        for p in cell.text_frame.paragraphs:
            for r in p.runs:
                style_run(r, size=7.5, bold=False, color=INK)
        cell1 = tbl_shape.table.cell(r_idx, 1)
        for p in cell1.text_frame.paragraphs:
            for r in p.runs:
                style_run(r, size=7.6, bold=True, color=NAVY)

    add_textbox(slide, 5.50, 3.47, 7.26, 0.20,
                [[("注：唯一反应题为单步计分去重单位；Tier 1 + Tier 2 合并构成零泄露评测主体。",
                   dict(size=7.4, color=GREY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)

    # ================= C: 质检与防泄露漏斗 (x=0.60, w=6.80) =================
    sec_hdr(0.60, 3.76, 6.80, "03", "质检与防泄露漏斗", "三层门控收缩 · 不合格样本右侧分流")
    funnel_cx = 2.94
    tiers = [
        (4.68, 4.08, "E6ECFA", "9CB0E0", 0.8,
         "01 脚本检索  +  02 实施例提取",
         "EuropePMC / EPO OPS 全文结构过滤；仅收工作实施例，单专利 ≤3 条",
         "筛除：预言式 / 超限专利"),
        (4.00, 4.63, LIGHT, "6E8EE0", 0.9,
         "03 独立复检裁决  +  04 RDKit 硬校验",
         "逐条复检裁决；本地重算原子包含性、净电荷守恒与产物 InChIKey",
         "挂起/拒绝：校验未过 / 缺证据"),
        (3.32, 5.18, "FFFFFF", BLUE, 1.1,
         "05 双重防泄露  +  06 规范去重",
         "ORD/USPTO InChIKey + ECFP4 ≥ 0.95；反应式去重排序",
         "剔除/转校准：命中训练集"),
    ]
    for idx, (tw, ty, tfill, tline, tlw, thead, tdesc, rej_txt) in enumerate(tiers):
        tx = funnel_cx - tw / 2
        trap = add_box(slide, tx, ty, tw, 0.48, fill=tfill, line=tline, line_w=tlw,
                       shape=MSO_SHAPE.TRAPEZOID, radius=None)
        trap.adjustments[0] = 0.08
        trap.rotation = 180.0
        add_textbox(slide, tx + 0.18, ty + 0.02, tw - 0.36, 0.44,
                    [[(thead, dict(size=8.2, bold=True, color=BLUE))],
                     [(tdesc, dict(size=7.0, bold=False, color=INK))]],
                    anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0),
                    align=PP_ALIGN.CENTER, line_spacing=1.05, space_after=1)
        if idx < 2:
            add_arrow(slide, funnel_cx, ty + 0.48, funnel_cx, ty + 0.54, color=BLUE, width=1.1)

        rx_start = funnel_cx + tw / 2 - 0.019
        add_arrow(slide, rx_start, ty + 0.24, 5.42, ty + 0.24, color=RED, width=0.95)
        rb = add_box(slide, 5.44, ty + 0.07, 1.96, 0.34, fill="FFFFFF", line="F2A3AE", line_w=0.75, radius=0.10)
        fill_tf(rb.text_frame, [[
            ("✕ ", dict(size=7.5, bold=True, color=RED)),
            (rej_txt, dict(size=7.1, bold=False, color=INK)),
        ]], margins=(0.07, 0, 0.05, 0), align=PP_ALIGN.LEFT)

    add_arrow(slide, funnel_cx, 5.66, funnel_cx, 5.71, color=BLUE, width=1.1)
    fout = add_box(slide, funnel_cx - 1.48, 5.71, 2.96, 0.21, fill=BLUE, radius=0.18)
    fill_tf(fout.text_frame, [[("✓ 入库零泄露金标主体 · 166 唯一反应题", dict(size=7.5, bold=True, color="FFFFFF"))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)

    anti = add_box(slide, 0.60, 5.99, 6.80, 0.33, fill=LIGHT, line=BLUE, line_w=0.7, radius=0.08)
    fill_tf(anti.text_frame, [[
        ("防伪造纪律：", dict(size=7.8, bold=True, color=BLUE)),
        ("引用 URL 实访 + Crossref 核验元数据；证据不足（仅摘要或付费墙）诚实挂起，不编造结构。",
         dict(size=7.6, bold=False, color=INK)),
    ]], margins=(0.10, 0.02, 0.10, 0.02), align=PP_ALIGN.LEFT)

    # ================= D: 指标体系、报告纪律与阅读器 (x=7.58, w=5.18) =================
    sec_hdr(7.58, 3.76, 5.18, "04", "评测指标、报告纪律与阅读器")

    # D1 左卡片组: 指标 + 报告纪律 (x=7.58, w=2.56)
    m_card = add_box(slide, 7.58, 4.08, 2.56, 1.16, fill=LIGHT2, line=BORDER, line_w=0.6, radius=0.09)
    fill_tf(m_card.text_frame, [
        [("四维主指标 · 分母 166 题", dict(size=8.4, bold=True, color=BLUE))],
        [("• 单步：", dict(size=7.2, bold=True, color=NAVY)),
         ("Top-k Recall · Exact · Round-trip@k", dict(size=6.9, color=INK))],
        [("• 路线：", dict(size=7.2, bold=True, color=NAVY)),
         ("Solved Rate@k（文献与验证器分列）", dict(size=6.9, color=INK))],
        [("• 验证：", dict(size=7.2, bold=True, color=NAVY)),
         ("GTAR ≥ 95%，A 带接近 100%", dict(size=6.9, color=INK))],
        [("• 平台：", dict(size=7.2, bold=True, color=NAVY)),
         ("加权分 1.0/0.7/0.4/0.1（归因/RL）", dict(size=6.9, color=INK))],
    ], anchor=MSO_ANCHOR.MIDDLE, margins=(0.08, 0.05, 0.07, 0.05),
       align=PP_ALIGN.LEFT, line_spacing=1.14, space_after=3)

    d_card = add_box(slide, 7.58, 5.31, 2.56, 1.01, fill="FFFFFF", line=BLUE, line_w=0.75, radius=0.09)
    fill_tf(d_card.text_frame, [
        [("报告纪律与盲测", dict(size=8.4, bold=True, color=BLUE))],
        [("• 按「类别 × 难度带」报矩阵，禁只报总平均", dict(size=7.2, color=INK))],
        [("• 区分度：A 达标、B 梯度、C 留 headroom", dict(size=7.2, color=INK))],
        [("• ~50 题盲测 Pass/Modify/Fail + 可解性", dict(size=7.2, color=INK))],
    ], anchor=MSO_ANCHOR.MIDDLE, margins=(0.09, 0.05, 0.08, 0.05),
       align=PP_ALIGN.LEFT, line_spacing=1.12, space_after=2)

    # D2 右卡片: 阅读器截图 + 说明 (x=10.24, w=2.52)
    add_box(slide, 10.24, 4.08, 2.52, 2.24, fill="FFFFFF", line=RULE, line_w=0.75, radius=0.09)
    if SNAP.exists():
        slide.shapes.add_picture(str(SNAP), Inches(10.29), Inches(4.13), Inches(2.42), Inches(1.28))
        add_box(slide, 10.29, 4.13, 2.42, 1.28, fill=None, line=RULE, line_w=0.75,
                shape=MSO_SHAPE.RECTANGLE, radius=None)
    add_textbox(slide, 10.31, 5.47, 2.38, 0.80,
                [[("Benchmark 阅读器", dict(size=8.4, bold=True, color=BLUE))],
                 [("按难度带、官能团类别与模型命中浏览题目、反应式与文献来源证据，支撑盲测与失败归因。",
                   dict(size=7.3, bold=False, color=GREY))]],
                anchor=MSO_ANCHOR.TOP, margins=(0.02, 0.02, 0.02, 0.02),
                align=PP_ALIGN.LEFT, line_spacing=1.10, space_after=2)

    out = ROOT / "02_评测基准.pptx"
    prs.save(str(out))
    print("saved", out)


# ---------------------------------------------------------------- page 03
def build_03():
    prs, slide = new_deck(page_num=3)
    set_title(slide, "二、", "核心工作与成果 – 模型评估与择优")

    BORDER = "CBD4E6"
    GREEN = "008A50"
    BAR_S1 = "4C6CB8"
    BAR_S3 = "C3D1EE"
    BAR_U3 = "8AA9EB"

    # 结论条
    bar = add_box(slide, 0.60, 0.98, 12.16, 0.40, fill=LIGHT, radius=0.14)
    fill_tf(bar.text_frame, [
        [("RetroChimera 单模型最强；五模型并集 hit@1 较最强单模型高 9.0–15.3 pp、hit@3 高 3.0–14.6 pp，验证多模型并行召回与融合排序架构；RetroReasoner 选为领域后训练底座。",
          dict(size=9.6, bold=True, color=BLUE))],
    ], margins=(0.14, 0.03, 0.14, 0.03), align=PP_ALIGN.LEFT, line_spacing=1.05)

    def sec_hdr(x, y, w, num, title, right_hint=None):
        badge = add_box(slide, x, y + 0.02, 0.30, 0.22, fill=BLUE, radius=0.18)
        fill_tf(badge.text_frame, [[(num, dict(size=8.5, bold=True, color="FFFFFF"))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
        add_textbox(slide, x + 0.36, y, w - 0.36, 0.26,
                    [[(title, dict(size=10.6, bold=True, color=BLUE))]],
                    margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
        if right_hint:
            add_textbox(slide, x + w * 0.48, y + 0.02, w * 0.52, 0.22,
                        [[(right_hint, dict(size=7.6, color=GREY))]],
                        margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

    # ================= 左主图区 01: 三带叠层条形对比图 (x=0.60, w=7.48) =================
    sec_hdr(0.60, 1.46, 7.48, "01", "五模型与并集分带表现 · hit@1 / hit@3")
    add_textbox(slide, 4.18, 1.48, 3.90, 0.22,
                [[("■ ", dict(size=7.2, color=BAR_S1)), ("单模型 hit@1  ", dict(size=7.0, color=GREY)),
                  ("■ ", dict(size=7.2, color=BAR_S3)), ("hit@3 延展  ", dict(size=7.0, color=GREY)),
                  ("■ ", dict(size=7.2, color=BLUE)), ("并集 hit@1  ", dict(size=7.0, color=GREY)),
                  ("■ ", dict(size=7.2, color=BAR_U3)), ("hit@3 延展", dict(size=7.0, color=GREY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

    tier_panels = [
        ("Tier 0", "233 题 · 校准基准", "+9.0 pp", "+3.0 pp", [
            ("RetroChimera", 63.5, 73.0, False),
            ("RXNGraphormer", 57.1, 59.7, False),
            ("RetroReasoner", 52.8, 57.1, False),
            ("RSGPT", 34.8, 43.8, False),
            ("AiZynthFinder", 27.9, 30.5, False),
            ("五模型并集", 72.5, 76.0, True),
        ]),
        ("Tier 1", "96 题 · 顶刊难题", "+12.5 pp", "+14.6 pp", [
            ("RetroChimera", 50.0, 62.5, False),
            ("RXNGraphormer", 40.6, 44.8, False),
            ("RetroReasoner", 36.5, 44.8, False),
            ("RSGPT", 24.0, 33.3, False),
            ("AiZynthFinder", 29.2, 37.5, False),
            ("五模型并集", 62.5, 77.1, True),
        ]),
        ("Tier 2", "72 题 · 外推主战场", "+15.3 pp", "+12.5 pp", [
            ("RetroChimera", 51.4, 66.7, False),
            ("RXNGraphormer", 22.2, 31.9, False),
            ("RetroReasoner", 26.4, 31.9, False),
            ("RSGPT", 29.2, 40.3, False),
            ("AiZynthFinder", 23.6, 26.4, False),
            ("五模型并集", 66.7, 79.2, True),
        ]),
    ]
    pan_y0, pan_h, pan_gap = 1.76, 1.14, 0.08
    bar_x, bar_max_w = 2.98, 3.85
    for p_idx, (t_lbl, t_sub, lift1, lift3, rows) in enumerate(tier_panels):
        py = pan_y0 + p_idx * (pan_h + pan_gap)
        add_box(slide, 0.60, py, 7.48, pan_h, fill=LIGHT2, line=BORDER, line_w=0.6, radius=0.09)
        # 左侧带标面板
        add_box(slide, 0.68, py + 0.08, 1.12, pan_h - 0.16, fill="FFFFFF", line=BORDER, line_w=0.5, radius=0.08)
        add_textbox(slide, 0.72, py + 0.12, 1.04, 0.38,
                    [[(t_lbl, dict(size=10.5, bold=True, color=BLUE))],
                     [(t_sub, dict(size=6.8, color=GREY))]],
                    margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER, line_spacing=1.05)
        lbadge = add_box(slide, 0.75, py + 0.56, 0.98, 0.40, fill=LIGHT, radius=0.10)
        fill_tf(lbadge.text_frame, [
            [("hit@1 " + lift1, dict(size=7.0, bold=True, color=BLUE))],
            [("hit@3 " + lift3, dict(size=6.6, bold=False, color=NAVY))],
        ], margins=(0.02, 0.01, 0.02, 0.01), align=PP_ALIGN.CENTER, line_spacing=1.05)

        # 6 根叠层条形
        for r_idx, (mname, v1, v3, is_u) in enumerate(rows):
            ry = py + 0.075 + r_idx * 0.168
            if is_u:
                add_box(slide, 1.86, ry - 0.01, 6.14, 0.165, fill=LIGHT, radius=0.08)
            add_textbox(slide, 1.88, ry - 0.01, 1.06, 0.16,
                        [[(mname, dict(size=7.4 if not is_u else 7.6,
                                       bold=(is_u or r_idx == 0),
                                       color=BLUE if is_u else INK))]],
                        margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
            # 背景轨道
            add_box(slide, bar_x, ry + 0.025, bar_max_w, 0.105, fill="FFFFFF", line=BORDER, line_w=0.35, radius=0.3)
            # 外延 Top-3
            add_box(slide, bar_x, ry + 0.025, bar_max_w * (v3 / 100.0), 0.105,
                    fill=BAR_U3 if is_u else BAR_S3, radius=0.3)
            # 内层 Top-1
            add_box(slide, bar_x, ry + 0.025, bar_max_w * (v1 / 100.0), 0.105,
                    fill=BLUE if is_u else BAR_S1, radius=0.3)
            # 数值标签
            add_textbox(slide, bar_x + bar_max_w + 0.06, ry - 0.01, 1.12, 0.16,
                        [[(f"{v1:.1f} / {v3:.1f}%",
                           dict(size=7.2 if not is_u else 7.5,
                                bold=(is_u or r_idx == 0),
                                color=BLUE if is_u else INK))]],
                        margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)

    # 左栏底注（对齐 5.34，单行紧凑）
    add_textbox(slide, 0.60, 5.34, 7.48, 0.16,
                [[("三带均 hit@1：Chimera 54.97 · RXNGraph 39.97 · Reasoner 38.57 · RSGPT 29.33 · AiZynth 26.90 · 并集 67.23%（greedy-5 等价）",
                   dict(size=6.8, color=GREY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)

    # ================= 右上 02: 互补性（Greedy-5 爬坡曲线 + 独占命中）(x=8.24, w=4.52) =================
    sec_hdr(8.24, 1.46, 4.52, "02", "互补性 · 贪心叠加与独占命中")

    # 02a: Greedy-5 贪心叠加曲线卡片 (y=1.74..3.06)
    add_box(slide, 8.24, 1.74, 4.52, 1.32, fill=LIGHT2, line=BORDER, line_w=0.6, radius=0.09)
    add_textbox(slide, 8.34, 1.77, 2.75, 0.17,
                [[("Greedy-5 逐路贪心叠加（hit@1 %）", dict(size=7.6, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, 10.65, 1.77, 2.02, 0.17,
                [[("— ", dict(size=7.2, bold=True, color="6E8AC7")), ("T0  ", dict(size=6.6, color=GREY)),
                  ("— ", dict(size=7.2, bold=True, color=BLUE)), ("T2  ", dict(size=6.6, color=GREY)),
                  ("— ", dict(size=7.2, bold=True, color="00A5FF")), ("T1", dict(size=6.6, color=GREY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

    # SVG 折线图 (viewBox 440 x 106, y范围 46%..76% -> y=82..12)
    def _gy(val):
        return 82.0 - (val - 46.0) / 30.0 * 70.0
    gxs = [46, 134, 222, 310, 398]
    t0_vals = [63.5, 68.7, 70.8, 72.1, 72.5]
    t2_vals = [51.4, 63.9, 66.7, 66.7, 66.7]
    t1_vals = [50.0, 58.3, 60.4, 62.5, 62.5]

    def _poly(vals):
        return " ".join(f"{x:.1f},{_gy(v):.1f}" for x, v in zip(gxs, vals))

    def _dots(vals, col):
        return "".join(f'<circle cx="{x:.1f}" cy="{_gy(v):.1f}" r="3.1" fill="{col}" stroke="#FFFFFF" stroke-width="1.1"/>'
                       for x, v in zip(gxs, vals))

    greedy_svg = f'''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 440 106">
      <line x1="34" y1="{_gy(50):.1f}" x2="424" y2="{_gy(50):.1f}" stroke="#CBD4E6" stroke-width="0.8" stroke-dasharray="3 3"/>
      <line x1="34" y1="{_gy(60):.1f}" x2="424" y2="{_gy(60):.1f}" stroke="#CBD4E6" stroke-width="0.8" stroke-dasharray="3 3"/>
      <line x1="34" y1="{_gy(70):.1f}" x2="424" y2="{_gy(70):.1f}" stroke="#CBD4E6" stroke-width="0.8" stroke-dasharray="3 3"/>
      <text x="28" y="{_gy(50)+3:.1f}" font-size="8.5" fill="#595959" text-anchor="end" font-family="Arial">50%</text>
      <text x="28" y="{_gy(60)+3:.1f}" font-size="8.5" fill="#595959" text-anchor="end" font-family="Arial">60%</text>
      <text x="28" y="{_gy(70)+3:.1f}" font-size="8.5" fill="#595959" text-anchor="end" font-family="Arial">70%</text>
      <polyline points="{_poly(t0_vals)}" fill="none" stroke="#6E8AC7" stroke-width="2.0" stroke-linecap="round" stroke-linejoin="round"/>
      <polyline points="{_poly(t2_vals)}" fill="none" stroke="#0028AA" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/>
      <polyline points="{_poly(t1_vals)}" fill="none" stroke="#00A5FF" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/>
      {_dots(t0_vals, "#6E8AC7")}
      {_dots(t2_vals, "#0028AA")}
      {_dots(t1_vals, "#00A5FF")}
      <text x="{gxs[0]}" y="{_gy(63.5)-6:.1f}" font-size="8.2" font-weight="bold" fill="#6E8AC7" text-anchor="middle" font-family="Arial">63.5</text>
      <text x="{gxs[4]+6}" y="{_gy(72.5)+3:.1f}" font-size="8.2" font-weight="bold" fill="#6E8AC7" text-anchor="start" font-family="Arial">72.5</text>
      <text x="{gxs[0]-10}" y="{_gy(51.4)-4:.1f}" font-size="8.2" font-weight="bold" fill="#0028AA" text-anchor="end" font-family="Arial">51.4</text>
      <text x="{gxs[1]-5}" y="{_gy(63.9)-3:.1f}" font-size="8.2" font-weight="bold" fill="#0028AA" text-anchor="end" font-family="Arial">63.9</text>
      <text x="{gxs[1]+6}" y="{_gy(63.9)+8:.1f}" font-size="7.6" font-weight="bold" fill="#0028AA" text-anchor="start" font-family="Arial">+12.5</text>
      <text x="{gxs[4]+6}" y="{_gy(66.7)+3:.1f}" font-size="8.2" font-weight="bold" fill="#0028AA" text-anchor="start" font-family="Arial">66.7</text>
      <text x="{gxs[0]}" y="{_gy(50.0)+12:.1f}" font-size="8.2" font-weight="bold" fill="#0077CC" text-anchor="middle" font-family="Arial">50.0</text>
      <text x="{gxs[1]}" y="{_gy(58.3)+12:.1f}" font-size="8.2" font-weight="bold" fill="#0077CC" text-anchor="middle" font-family="Arial">58.3 (+8.3)</text>
      <text x="{gxs[4]+6}" y="{_gy(62.5)+3:.1f}" font-size="8.2" font-weight="bold" fill="#0077CC" text-anchor="start" font-family="Arial">62.5</text>
      <text x="{gxs[0]}" y="101" font-size="8.5" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">1路 Chimera</text>
      <text x="{gxs[1]}" y="101" font-size="8.5" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">2路 +Reasoner*</text>
      <text x="{gxs[2]}" y="101" font-size="8.5" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">3路(T2饱和)</text>
      <text x="{gxs[3]}" y="101" font-size="8.5" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">4路</text>
      <text x="{gxs[4]}" y="101" font-size="8.5" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">5路(并集)</text>
    </svg>'''
    add_svg(slide, greedy_svg, "greedy5_curve", 8.30, 1.94, 4.40, 1.06, scale=280)

    # 02b: 独占 hit@1 紧凑分段条 (y=3.12..3.76)
    add_box(slide, 8.24, 3.12, 4.52, 0.64, fill=LIGHT2, line=BORDER, line_w=0.6, radius=0.09)
    add_textbox(slide, 8.34, 3.15, 2.30, 0.16,
                [[("独占 hit@1 命中（共 54 题次）", dict(size=7.4, bold=True, color=NAVY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, 10.60, 3.15, 2.06, 0.16,
                [[("其余四模型共补回 25 题次", dict(size=7.2, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)
    segs = [
        ("Chimera", 29, BLUE, "FFFFFF"),
        ("Reasoner", 13, "3C62C2", "FFFFFF"),
        ("AiZynth", 6, "6E8EE0", "FFFFFF"),
        ("RXNGraph", 5, "9CB4EC", NAVY),
        ("RSGPT", 1, "D2DDF7", NAVY),
    ]
    sx0, sw_tot = 8.34, 4.32
    cx_seg = sx0
    for sname, cnt, scol, stxt_c in segs:
        sw = sw_tot * (cnt / 54.0)
        sb = add_box(slide, cx_seg, 3.33, max(sw - 0.02, 0.07), 0.18, fill=scol, radius=0.14)
        if cnt >= 5:
            fill_tf(sb.text_frame, [[(str(cnt), dict(size=7.2, bold=True, color=stxt_c))]],
                    margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
        cx_seg += sw
    add_textbox(slide, 8.34, 3.54, 4.32, 0.18,
                [[("■ ", dict(size=6.8, color=BLUE)), ("Chimera 29  ", dict(size=6.6, bold=True, color=NAVY)),
                  ("■ ", dict(size=6.8, color="3C62C2")), ("Reasoner 13  ", dict(size=6.6, bold=True, color=NAVY)),
                  ("■ ", dict(size=6.8, color="6E8EE0")), ("AiZynth 6  ", dict(size=6.6, color=INK)),
                  ("■ ", dict(size=6.8, color="9CB4EC")), ("RXNGraph 5  ", dict(size=6.6, color=INK)),
                  ("■ ", dict(size=6.8, color="D2DDF7")), ("RSGPT 1", dict(size=6.6, color=INK))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)

    # ================= 右下 03: 平台择优结论 3 张紧凑卡片 (x=8.24, w=4.52) =================
    sec_hdr(8.24, 3.84, 4.52, "03", "模型择优与平台定位")
    choices = [
        ("召回主力 · RetroChimera", "多模型并行召回第一路",
         "三带 hit@1（50.0%–63.5%）与 hit@3 均居第一，独占 29 题次，作为主力引入。"),
        ("LLM 底座 · RetroReasoner", "领域后训练底座 → P04 左",
         "Tier 1/2 贪心第 2 路首选（+8.3 / +12.5 pp），独占 13 题次，适合注入领域知识。"),
        ("融合层 · 五模型并集 + 排序", "排序校准落地 → P04 右",
         "前 3 路即吃满主体增益，并集拉至 62.5%–72.5%，由融合排序模型负责排准。"),
    ]
    for idx, (ctitle, csub, cdesc) in enumerate(choices):
        cy = 4.12 + idx * 0.46
        cb = add_box(slide, 8.24, cy, 4.52, 0.42, fill=LIGHT2, line=BORDER, line_w=0.6, radius=0.08)
        add_box(slide, 8.24, cy, 0.055, 0.42, fill=BLUE, radius=0.0)
        fill_tf(cb.text_frame, [
            [(ctitle + "  ", dict(size=8.2, bold=True, color=BLUE)),
             (csub, dict(size=7.2, bold=True, color=NAVY))],
            [(cdesc, dict(size=7.0, bold=False, color=INK))],
        ], anchor=MSO_ANCHOR.MIDDLE, margins=(0.12, 0.02, 0.08, 0.02),
           align=PP_ALIGN.LEFT, line_spacing=1.02, space_after=1)

    # ================= 底部通栏 04: 正向验证模型选型 (y=5.56..6.34) =================
    add_box(slide, 0.60, 5.56, 12.16, 0.78, fill="FFFFFF", line=BLUE, line_w=0.85, radius=0.09)
    badge = add_box(slide, 0.74, 5.65, 0.30, 0.21, fill=BLUE, radius=0.18)
    fill_tf(badge.text_frame, [[("04", dict(size=8.2, bold=True, color="FFFFFF"))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
    add_textbox(slide, 1.10, 5.63, 4.00, 0.24,
                [[("正向验证模型选型 · FlowER → Chemformer", dict(size=9.4, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, 0.74, 5.88, 4.32, 0.42,
                [[("USPTO-50K 基准测试表明，Chemformer 替代 FlowER 在保持验证质量的同时显著提速，支撑评测与排序在线验证。",
                   dict(size=7.5, bold=False, color=INK))]],
                anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT, line_spacing=1.08)

    kpis = [
        ("单路线验证耗时", "6–10 分钟 → ~0.8 秒", "提速约 3 个数量级"),
        ("50 目标总耗时", "约 6 小时 → < 1 小时", "支撑在线验证闭环"),
        ("hit@10 (USPTO-50K)", "0.88 → 0.90", "验证召回小幅提升"),
        ("MRR (USPTO-50K)", "0.631 → 0.611", "排序质量基本持平"),
    ]
    kw, kg = 1.79, 0.12
    for idx, (klbl, kval, knote) in enumerate(kpis):
        kx = 5.14 + idx * (kw + kg)
        kb = add_box(slide, kx, 5.63, kw, 0.64, fill=LIGHT, line=BORDER, line_w=0.6, radius=0.09)
        fill_tf(kb.text_frame, [
            [(klbl, dict(size=7.2, bold=True, color=GREY))],
            [(kval, dict(size=8.6, bold=True, color=GREEN if idx < 3 else BLUE))],
            [(knote, dict(size=6.8, bold=False, color=NAVY))],
        ], anchor=MSO_ANCHOR.MIDDLE, margins=(0.06, 0.02, 0.06, 0.02),
           align=PP_ALIGN.CENTER, line_spacing=1.05, space_after=1)

    out = ROOT / "03_模型评估与择优.pptx"
    prs.save(str(out))
    print("saved", out)


# ---------------------------------------------------------------- page 04
def build_04():
    prs, slide = new_deck(page_num=4)
    set_title(slide, "二、", "核心工作与成果 – 平台模型：后训练与融合排序")

    BORDER = "CBD4E6"
    GREEN = "008A50"
    BAR_M = "8DA5DC"

    # 结论条
    bar = add_box(slide, 0.60, 0.98, 12.16, 0.40, fill=LIGHT, radius=0.14)
    fill_tf(bar.text_frame, [
        [("围绕平台“答得对、排得准”补齐两块模型能力：左为 RetroReasoner 电解液领域后训练方案（待执行），右为多源融合排序模型（Level 1–3 已实现）。",
          dict(size=9.8, bold=True, color=BLUE))],
    ], margins=(0.14, 0.03, 0.14, 0.03), align=PP_ALIGN.LEFT, line_spacing=1.05)

    # 垂直分隔线
    add_box(slide, 6.675, 1.46, 0.012, 4.88, fill=RULE, shape=MSO_SHAPE.RECTANGLE, radius=None)

    # ================= 左栏 01: RetroReasoner 领域后训练 (x=0.60, w=5.94) =================
    b1 = add_box(slide, 0.60, 1.46, 0.30, 0.22, fill=BLUE, radius=0.18)
    fill_tf(b1.text_frame, [[("01", dict(size=8.5, bold=True, color="FFFFFF"))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
    add_textbox(slide, 0.96, 1.44, 3.60, 0.26,
                [[("RetroReasoner 电解液后训练", dict(size=10.6, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    st1 = add_box(slide, 5.26, 1.46, 1.28, 0.22, fill=LIGHT, line=BLUE, line_w=0.7, radius=0.20)
    fill_tf(st1.text_frame, [[("方案 · 待执行", dict(size=7.6, bold=True, color=BLUE))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)

    # ① 轨迹构造、损失掩码与三处改造 (y=1.74..3.12)
    add_box(slide, 0.60, 1.74, 5.94, 1.38, fill=LIGHT2, line=BORDER, line_w=0.6, radius=0.08)
    add_textbox(slide, 0.70, 1.77, 3.00, 0.18,
                [[("① 推理轨迹、损失掩码与三处数据改造", dict(size=8.2, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, 3.70, 1.77, 2.74, 0.18,
                [[("Qwen3-8B · ORDerly 52万偏药物 vs 电解液短步高 F/S/P/B", dict(size=6.7, color=GREY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

    # 序列掩码图
    seq_nodes = [
        ("Prompt", "Masked ✕", 0.88, "E4E8F2", GREY, BORDER),
        ("R1 官能团", "RDKit", 0.96, "FFFFFF", BLUE, BLUE),
        ("R2 子结构", "RDKit", 0.86, "FFFFFF", BLUE, BLUE),
        ("R3 断键", "映射生成", 0.86, "FFFFFF", BLUE, BLUE),
        ("R4 还原", "RDKit", 0.86, "FFFFFF", BLUE, BLUE),
        ("<ANSWER>", "反应物SMILES", 0.92, BLUE, "FFFFFF", None),
    ]
    sx = 0.70
    for idx, (nt, ns, nw, nfill, ntc, nline) in enumerate(seq_nodes):
        nb = add_box(slide, sx, 1.99, nw, 0.34, fill=nfill, line=nline, line_w=0.75, radius=0.10)
        fill_tf(nb.text_frame, [
            [(nt, dict(size=7.0, bold=True, color=ntc))],
            [(ns, dict(size=5.8, color="D6E8FF" if nfill == BLUE else GREY))],
        ], margins=(0.02, 0.01, 0.02, 0.01), align=PP_ALIGN.CENTER, line_spacing=0.95)
        if idx < 5:
            add_arrow(slide, sx + nw, 2.16, sx + nw + 0.08, 2.16,
                      color=GREY if idx == 0 else BLUE, width=0.85)
        sx += nw + 0.08

    # Loss 覆盖指示条
    add_box(slide, 0.70, 2.36, 0.88, 0.14, fill="E4E8F2", radius=0.15)
    add_textbox(slide, 0.70, 2.35, 0.88, 0.15, [[("不计损", dict(size=6.2, color=GREY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
    loss_bar = add_box(slide, 1.66, 2.36, 4.78, 0.14, fill=LIGHT, line=BLUE, line_w=0.6, radius=0.15)
    fill_tf(loss_bar.text_frame, [[("Loss ✓  R1–<ANSWER> 全段计入损失（含 LLM 生成的 L12–L34 机理解释）",
                                    dict(size=6.4, bold=True, color=BLUE))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)

    # 三处改造卡片
    mods = [
        ("1. 扩充 SMARTS（R1）", "补碳酸酯/DTD·1,3-PS/CF3/P·B·N"),
        ("2. LocalMapper 质检（R3）", "含 F/S/P 映射失败样本人工补全"),
        ("3. 降扩增（×15 → ×2–3）", "仅在训练折内扩增，防止背答案"),
    ]
    mw, mg = 1.86, 0.08
    for idx, (mt, md) in enumerate(mods):
        mx = 0.70 + idx * (mw + mg)
        mb = add_box(slide, mx, 2.56, mw, 0.48, fill="FFFFFF", line=BORDER, line_w=0.6, radius=0.08)
        fill_tf(mb.text_frame, [
            [(mt, dict(size=7.2, bold=True, color=BLUE))],
            [(md, dict(size=6.6, color=INK))],
        ], anchor=MSO_ANCHOR.MIDDLE, margins=(0.06, 0.02, 0.05, 0.02),
           align=PP_ALIGN.LEFT, line_spacing=1.05, space_after=1)

    # ② 样本划分比例图与 A-C 对照阶梯 (y=3.18..4.52)
    add_box(slide, 0.60, 3.18, 5.94, 1.34, fill="FFFFFF", line=BORDER, line_w=0.7, radius=0.08)
    add_textbox(slide, 0.70, 3.21, 3.30, 0.18,
                [[("② 数据配比（200–300 条）与 A–C 对照实验", dict(size=8.2, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, 4.00, 3.21, 2.44, 0.18,
                [[("LoRA 仅挂 MLP · r=16 α=16 · bs=64", dict(size=6.7, color=GREY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

    # 数据划分比例条
    splits = [
        ("独立测试 15–20% (40–55)", 1.44, "5D76B8", "FFFFFF"),
        ("5折 CV (350–600/折)", 1.44, BLUE, "FFFFFF"),
        ("+1,500 通用回放 ≈ 2,000/折", 1.72, LIGHT, NAVY),
        ("遗忘集 500–1k", 1.04, "F4F6FA", GREY),
    ]
    sx = 0.70
    for stxt, sw, sfill, stc in splits:
        sb = add_box(slide, sx, 3.43, sw, 0.23, fill=sfill,
                     line=BORDER if sfill in (LIGHT, "F4F6FA") else None, line_w=0.5, radius=0.09)
        fill_tf(sb.text_frame, [[(stxt, dict(size=6.4, bold=True, color=stc))]],
                margins=(0.02, 0, 0.02, 0), align=PP_ALIGN.CENTER)
        sx += sw + 0.03

    # A -> B -> C 三臂推进阶梯卡片
    arms = [
        ("A｜零样本基线", "官方 RL 权重", "量化域差距作锚点", LIGHT2, NAVY),
        ("B｜论文量级微调", "LoRA lr=2e-5 · 1 ep", "验证能否学动", LIGHT, BLUE),
        ("C｜强化学习率微调", "LoRA lr=1e-4 · ≤3 ep", "测高 lr 与上限", BLUE, "FFFFFF"),
    ]
    aw, ag = 1.80, 0.17
    for idx, (at, ac, ap, af, atc) in enumerate(arms):
        ax = 0.70 + idx * (aw + ag)
        ab = add_box(slide, ax, 3.72, aw, 0.46, fill=af,
                     line=BORDER if af == LIGHT2 else (BLUE if af == LIGHT else None),
                     line_w=0.6, radius=0.09)
        fill_tf(ab.text_frame, [
            [(at, dict(size=7.4, bold=True, color=atc))],
            [(ac + " · " + ap, dict(size=6.3, color="D6E8FF" if af == BLUE else GREY))],
        ], anchor=MSO_ANCHOR.MIDDLE, margins=(0.06, 0.02, 0.06, 0.02),
           align=PP_ALIGN.LEFT, line_spacing=1.05, space_after=1)
        if idx < 2:
            add_arrow(slide, ax + aw + 0.02, 3.95, ax + aw + ag - 0.02, 3.95, color=BLUE, width=1.0)

    elim = add_box(slide, 0.70, 4.24, 5.74, 0.22, fill="FFFFFF", line=RED, line_w=0.65, radius=0.08)
    fill_tf(elim.text_frame, [[
        ("淘汰红线：", dict(size=6.9, bold=True, color=RED)),
        ("多样性降 >30% 或遗忘 Exact@1 降 >1.5pp 早停回滚（每10步）｜ 验收：Pass@1 / Top-3 升 >2–3pp",
         dict(size=6.6, color=INK)),
    ]], margins=(0.06, 0, 0.06, 0), align=PP_ALIGN.LEFT)

    # ③ 一期不做 RL：SFT vs RL 实证对比柱状图 + 部署 (y=4.58..6.34)
    add_box(slide, 0.60, 4.58, 5.94, 1.76, fill=LIGHT2, line=BLUE, line_w=0.75, radius=0.08)
    add_textbox(slide, 0.70, 4.61, 3.60, 0.18,
                [[("③ 一期不做 RL：SFT + Best-of-16 足够", dict(size=8.2, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, 4.20, 4.61, 2.24, 0.18,
                [[("■ SFT   ■ RL (官方论文对比)", dict(size=6.6, color=GREY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

    # SVG 双子图：Exact@1 / Exact@100 (%) + Template Diversity
    sft_rl_svg = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 286 112">
      <rect x="0" y="0" width="286" height="112" rx="8" fill="#FFFFFF" stroke="#CBD4E6" stroke-width="0.9"/>
      <!-- Left subchart: Exact@1 & Exact@100 (y 0..85% -> y=88..20) -->
      <line x1="12" y1="88" x2="178" y2="88" stroke="#E3E7F0" stroke-width="1"/>
      <line x1="12" y1="48" x2="178" y2="48" stroke="#E3E7F0" stroke-width="0.7" stroke-dasharray="3 2"/>
      <line x1="12" y1="20" x2="178" y2="20" stroke="#E3E7F0" stroke-width="0.7" stroke-dasharray="3 2"/>
      <!-- Exact@1: 51.2 vs 52.6 -->
      <rect x="30" y="47.0" width="22" height="41.0" rx="2.5" fill="#0028AA"/>
      <rect x="56" y="45.9" width="22" height="42.1" rx="2.5" fill="#9BB3EC"/>
      <text x="41" y="43" font-size="8.0" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Arial">51.2</text>
      <text x="67" y="42" font-size="8.0" font-weight="bold" fill="#595959" text-anchor="middle" font-family="Arial">52.6</text>
      <text x="54" y="102" font-size="8.2" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Arial">Exact@1 (+1.4)</text>
      <!-- Exact@100: 73.4 vs 72.4 -->
      <rect x="108" y="29.3" width="22" height="58.7" rx="2.5" fill="#0028AA"/>
      <rect x="134" y="30.1" width="22" height="57.9" rx="2.5" fill="#9BB3EC"/>
      <text x="119" y="25.5" font-size="8.0" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Arial">73.4</text>
      <text x="145" y="26.5" font-size="8.0" font-weight="bold" fill="#595959" text-anchor="middle" font-family="Arial">72.4</text>
      <text x="132" y="102" font-size="8.2" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Arial">Exact@100</text>
      <!-- Divider -->
      <line x1="186" y1="12" x2="186" y2="100" stroke="#E3E7F0" stroke-width="1"/>
      <!-- Right subchart: Diversity (0..4.5 -> y=88..20) -->
      <line x1="196" y1="88" x2="274" y2="88" stroke="#E3E7F0" stroke-width="1"/>
      <rect x="208" y="29.1" width="22" height="58.9" rx="2.5" fill="#0028AA"/>
      <rect x="234" y="39.9" width="22" height="48.1" rx="2.5" fill="#9BB3EC"/>
      <text x="219" y="25" font-size="8.0" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Arial">3.90</text>
      <text x="245" y="36" font-size="8.0" font-weight="bold" fill="#595959" text-anchor="middle" font-family="Arial">3.19</text>
      <text x="232" y="102" font-size="8.2" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">模板多样性</text>
    </svg>'''
    add_svg(slide, sft_rl_svg, "p04_sft_rl", 0.70, 4.84, 2.86, 1.12, scale=280)

    # 右侧三条理由
    rl_notes = [
        ("SFT 已拿主要收益", "RL Exact@1 仅 +1.4pp，但 Exact@100 与多样性（3.898 vs 3.186）均下降"),
        ("域外验证器未校准", "200–300 条不足以训验证器，错奖导致负收益；二期再视结果启 GRPO"),
        ("离线 Best-of-16", "低并发场景直接多采样 + 规则重排，无需 RL 训练开销（二期接 MORetro*）"),
    ]
    for idx, (rnt, rnd) in enumerate(rl_notes):
        ry = 4.84 + idx * 0.38
        rb = add_box(slide, 3.64, ry, 2.80, 0.35, fill="FFFFFF", line=BORDER, line_w=0.6, radius=0.08)
        fill_tf(rb.text_frame, [
            [(rnt + "：", dict(size=7.0, bold=True, color=BLUE)),
             (rnd, dict(size=6.6, color=INK))],
        ], anchor=MSO_ANCHOR.MIDDLE, margins=(0.07, 0.02, 0.06, 0.02),
           align=PP_ALIGN.LEFT, line_spacing=1.05)

    dep = add_box(slide, 0.70, 6.02, 5.74, 0.25, fill=LIGHT, radius=0.08)
    fill_tf(dep.text_frame, [[
        ("推理部署：", dict(size=7.0, bold=True, color=BLUE)),
        ("vLLM N=16 采样 → RDKit 硬过滤 → log-prob + 前体可得性排序 → Top-3 + 机理解释",
         dict(size=6.9, color=NAVY)),
    ]], margins=(0.06, 0, 0.06, 0), align=PP_ALIGN.LEFT)

    # ================= 右栏 02: 融合排序模型 (x=6.82, w=5.94) =================
    b2 = add_box(slide, 6.82, 1.46, 0.30, 0.22, fill=BLUE, radius=0.18)
    fill_tf(b2.text_frame, [[("02", dict(size=8.5, bold=True, color="FFFFFF"))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
    add_textbox(slide, 7.18, 1.44, 3.60, 0.26,
                [[("逆合成融合排序模型", dict(size=10.6, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    st2 = add_box(slide, 11.24, 1.46, 1.52, 0.22, fill=BLUE, radius=0.20)
    fill_tf(st2.text_frame, [[("已实现 Level 1–3", dict(size=7.6, bold=True, color="FFFFFF"))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)

    # ① 打分公式与重排前后示意图 (y=1.74..3.12)
    add_box(slide, 6.82, 1.74, 5.94, 1.38, fill=LIGHT2, line=BORDER, line_w=0.6, radius=0.08)
    add_textbox(slide, 6.92, 1.77, 2.20, 0.18,
                [[("① 线性打分函数与两层重排机理", dict(size=8.2, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    fbox = add_box(slide, 9.22, 1.76, 3.44, 0.21, fill="FFFFFF", line=BLUE, line_w=0.75, radius=0.12)
    fill_tf(fbox.text_frame, [[("score(route) = Σ θ_i(k_i) + w · φ(route)", dict(size=8.0, bold=True, color=BLUE, name="Consolas"))]],
            margins=(0.04, 0, 0.04, 0), align=PP_ALIGN.CENTER)

    rerank_svg = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 574 102">
      <!-- Box 1: Multi-source Input -->
      <rect x="0" y="2" width="166" height="98" rx="8" fill="#FFFFFF" stroke="#CBD4E6" stroke-width="1"/>
      <text x="83" y="16" font-size="9.5" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">多源召回输入</text>
      <rect x="10" y="24" width="146" height="20" rx="4" fill="#F1F3FD"/>
      <text x="16" y="37.5" font-size="8.5" fill="#000000" font-family="Microsoft YaHei">来源A #1 · 共识路线</text>
      <rect x="10" y="48" width="146" height="20" rx="4" fill="#F1F3FD"/>
      <text x="16" y="61.5" font-size="8.5" fill="#0028AA" font-weight="bold" font-family="Microsoft YaHei">来源A #2 · 可购/验证优</text>
      <rect x="10" y="72" width="146" height="20" rx="4" fill="#F4F6FA"/>
      <text x="16" y="85.5" font-size="8.5" fill="#595959" font-family="Microsoft YaHei">来源B #1 · 低可信来源</text>
      <!-- Arrow 1->2 -->
      <path d="M 171 51 L 195 51" stroke="#0028AA" stroke-width="1.8" fill="none"/>
      <path d="M 190 46 L 196 51 L 190 56" fill="none" stroke="#0028AA" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>
      <!-- Box 2: Voting theta -->
      <rect x="200" y="2" width="170" height="98" rx="8" fill="#FFFFFF" stroke="#8FA6DC" stroke-width="1.1"/>
      <text x="285" y="16" font-size="9.5" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">仅投票层 Σ θ_i(k_i)</text>
      <rect x="210" y="24" width="150" height="20" rx="4" fill="#E6ECFA"/>
      <text x="216" y="37.5" font-size="8.5" font-weight="bold" fill="#001964" font-family="Microsoft YaHei">① 来源A #1（共识置顶）</text>
      <rect x="210" y="48" width="150" height="20" rx="4" fill="#F1F3FD"/>
      <text x="216" y="61.5" font-size="8.5" fill="#0028AA" font-family="Microsoft YaHei">② 来源A #2（压过 B#1）</text>
      <rect x="210" y="72" width="150" height="20" rx="4" fill="#F4F6FA"/>
      <text x="216" y="85.5" font-size="8.5" fill="#595959" font-family="Microsoft YaHei">③ 来源B #1</text>
      <text x="285" y="97" font-size="7.2" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">调跨来源信任 · 不改来源内顺序</text>
      <!-- Arrow 2->3 -->
      <path d="M 375 51 L 399 51" stroke="#0028AA" stroke-width="1.8" fill="none"/>
      <path d="M 394 46 L 400 51 L 394 56" fill="none" stroke="#0028AA" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>
      <!-- Box 3: Feature phi rerank -->
      <rect x="404" y="2" width="170" height="98" rx="8" fill="#FFFFFF" stroke="#0028AA" stroke-width="1.4"/>
      <text x="489" y="16" font-size="9.5" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">加上特征层 w · φ(route)</text>
      <rect x="414" y="24" width="132" height="20" rx="4" fill="#0028AA"/>
      <text x="420" y="37.5" font-size="8.5" font-weight="bold" fill="#FFFFFF" font-family="Microsoft YaHei">① 来源A #2（特征跃升）</text>
      <rect x="414" y="48" width="132" height="20" rx="4" fill="#E6ECFA"/>
      <text x="420" y="61.5" font-size="8.5" font-weight="bold" fill="#001964" font-family="Microsoft YaHei">② 来源A #1</text>
      <rect x="414" y="72" width="132" height="20" rx="4" fill="#F4F6FA"/>
      <text x="420" y="85.5" font-size="8.5" fill="#595959" font-family="Microsoft YaHei">③ 来源B #1</text>
      <!-- Swap arrow -->
      <path d="M 556 32 C 566 36, 566 54, 556 58" fill="none" stroke="#0028AA" stroke-width="1.8"/>
      <path d="M 559 35 L 555 31 L 560 29" fill="none" stroke="#0028AA" stroke-width="1.5" stroke-linecap="round"/>
      <path d="M 559 55 L 555 59 L 560 61" fill="none" stroke="#0028AA" stroke-width="1.5" stroke-linecap="round"/>
      <text x="489" y="97" font-size="7.2" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">来源内精细重排（SA/可购/正验）</text>
    </svg>'''
    add_svg(slide, rerank_svg, "p04_rerank_mech", 6.92, 2.02, 5.74, 1.02, scale=280)

    # ② 来源打分 θ 衰减曲线图 + Pairwise 损失权重 (y=3.18..4.84)
    add_box(slide, 6.82, 3.18, 5.94, 1.66, fill="FFFFFF", line=BORDER, line_w=0.7, radius=0.08)
    add_textbox(slide, 6.92, 3.21, 3.55, 0.18,
                [[("② 来源衰减曲线 θ_i(k)（Level 1–4）与 Pairwise 权重", dict(size=8.2, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, 10.45, 3.21, 2.21, 0.18,
                [[("~100 列表 · 建议停在 Level 2/3", dict(size=6.8, color=GREY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

    # 左子图：θ_i(k) 交叉衰减曲线 + Level 1-4 标签（高排信 A · 低排信 B）
    import math
    def _kx(k): return 28.0 + (k - 1) / 7.0 * 178.0
    def _ty(v): return 88.0 - v * 68.0
    pts_a = " ".join(f"{_kx(k):.1f},{_ty(1.0 * math.exp(-0.42*(k-1))):.1f}" for k in range(1, 9))
    pts_b = " ".join(f"{_kx(k):.1f},{_ty(0.635 * math.exp(-0.11*(k-1))):.1f}" for k in range(1, 9))
    # 交叉点 k* = 1 + ln(1/0.635)/0.31 ≈ 2.465
    k_star = 1.0 + math.log(1.0 / 0.635) / 0.31
    x_star = _kx(k_star)
    y_star = _ty(1.0 * math.exp(-0.42 * (k_star - 1)))
    theta_svg = f'''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 220 132">
      <rect x="0" y="0" width="220" height="132" rx="7" fill="#F2F4FD" stroke="#CBD4E6" stroke-width="0.8"/>
      <text x="10" y="13" font-size="7.8" font-weight="bold" fill="#0028AA" font-family="Microsoft YaHei">来源衰减曲线 θ_i(k)（高低排名交叉）</text>
      <!-- 高排名区浅底纹 -->
      <rect x="28" y="18" width="{x_star - 28:.1f}" height="70" fill="#DCE6FA" fill-opacity="0.45"/>
      <line x1="28" y1="88" x2="210" y2="88" stroke="#9CB0E0" stroke-width="0.9"/>
      <line x1="28" y1="18" x2="28" y2="88" stroke="#9CB0E0" stroke-width="0.9"/>
      <!-- 交叉点竖向分界线 -->
      <line x1="{x_star:.1f}" y1="34" x2="{x_star:.1f}" y2="88" stroke="#5D76B8" stroke-width="0.9" stroke-dasharray="3 2"/>
      <polyline points="{pts_a}" fill="none" stroke="#0028AA" stroke-width="2.2" stroke-linecap="round"/>
      <polyline points="{pts_b}" fill="none" stroke="#0085D6" stroke-width="2.2" stroke-linecap="round"/>
      <circle cx="{x_star:.1f}" cy="{y_star:.1f}" r="3.4" fill="#001964" stroke="#FFFFFF" stroke-width="1.2"/>
      <text x="54" y="27" font-size="7.3" font-weight="bold" fill="#0028AA" font-family="Microsoft YaHei">来源 A：高排最信（a大·快衰）</text>
      <text x="104" y="48" font-size="7.3" font-weight="bold" fill="#0085D6" font-family="Microsoft YaHei">来源 B：低排稳信（长尾慢衰）</text>
      <text x="32" y="74" font-size="6.8" font-weight="bold" fill="#0028AA" font-family="Microsoft YaHei">A &gt; B</text>
      <text x="{x_star + 4:.1f}" y="82.5" font-size="6.6" fill="#595959" font-family="Microsoft YaHei">交叉点 · 转信 B</text>
      <text x="{_kx(1)}" y="99" font-size="7.4" fill="#595959" text-anchor="middle" font-family="Arial">k=1</text>
      <text x="{_kx(3)}" y="99" font-size="7.4" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Arial">k=3</text>
      <text x="{_kx(8)}" y="99" font-size="7.4" fill="#595959" text-anchor="middle" font-family="Arial">k=8</text>
      <text x="10" y="113" font-size="7.0" font-weight="bold" fill="#008A50" font-family="Arial">✓ L1:1/(k+c)  L2:a/(k+c)  L3:a·exp(-τk)</text>
      <text x="10" y="125" font-size="6.4" fill="#595959" font-family="Microsoft YaHei">○ L4: flip(cumsum(cumsum(exp(x)))) 需大数据量</text>
    </svg>'''
    add_svg(slide, theta_svg, "p04_theta_curve", 6.92, 3.43, 2.94, 1.34, scale=280)

    # 右子区：Pairwise 损失 + 权重条形对比
    lbox = add_box(slide, 9.96, 3.43, 2.70, 0.34, fill=LIGHT, radius=0.09)
    fill_tf(lbox.text_frame, [
        [("Pairwise 退火 Sigmoid（T→0）", dict(size=7.0, bold=True, color=BLUE))],
        [("σ((s⁻ − s⁺ + ε) / T)", dict(size=7.4, bold=True, color=NAVY, name="Consolas"))],
    ], margins=(0.06, 0.02, 0.06, 0.02), align=PP_ALIGN.CENTER, line_spacing=1.02)

    pw_bars = [
        ("赞 vs 踩", 1.00, "1.0 · 最纯", BLUE),
        ("赞 vs 未评", 0.58, "中 · 调优", "5D76B8"),
        ("未评 vs 踩", 0.30, "低 · 调优", "9BB3EC"),
    ]
    add_textbox(slide, 9.96, 3.82, 2.70, 0.16,
                [[("样本对梯度权重（按列表归一化）", dict(size=7.0, bold=True, color=NAVY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    for idx, (plbl, prat, pval, pcol) in enumerate(pw_bars):
        py = 4.02 + idx * 0.25
        add_textbox(slide, 9.96, py, 0.78, 0.20,
                    [[(plbl, dict(size=7.0, bold=True, color=INK))]],
                    margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
        add_box(slide, 10.76, py + 0.04, 1.24, 0.12, fill=LIGHT2, line=BORDER, line_w=0.4, radius=0.3)
        add_box(slide, 10.76, py + 0.04, 1.24 * prat, 0.12, fill=pcol, radius=0.3)
        add_textbox(slide, 12.04, py, 0.64, 0.20,
                    [[(pval, dict(size=6.7, bold=(idx == 0), color=BLUE if idx == 0 else GREY))]],
                    margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)

    # ③ 原因标签梯度掩码门控流向图 + 平台进展 (y=4.92..6.34)
    add_box(slide, 6.82, 4.92, 5.94, 1.42, fill="FFFFFF", line=BLUE, line_w=0.75, radius=0.08)
    add_textbox(slide, 6.92, 4.95, 5.74, 0.18,
                [[("③ 原因标签梯度掩码（按“踩”原因门控路由，防误伤参数）", dict(size=8.2, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)

    mask_svg = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 574 82">
      <!-- Left Source -->
      <rect x="0" y="18" width="84" height="46" rx="8" fill="#001964"/>
      <text x="42" y="38" font-size="9.5" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Microsoft YaHei">专家“踩”</text>
      <text x="42" y="52" font-size="8.2" fill="#D6E8FF" text-anchor="middle" font-family="Microsoft YaHei">负反馈原因</text>
      <!-- Fan-out paths -->
      <path d="M 84 41 C 108 41, 108 14, 134 14" fill="none" stroke="#0028AA" stroke-width="1.6"/>
      <path d="M 84 41 L 134 41" fill="none" stroke="#0028AA" stroke-width="1.6"/>
      <path d="M 84 41 C 108 41, 108 68, 134 68" fill="none" stroke="#94A3B8" stroke-width="1.6"/>
      <!-- Reason nodes -->
      <rect x="136" y="2" width="166" height="24" rx="6" fill="#F1F3FD" stroke="#0028AA" stroke-width="0.9"/>
      <text x="219" y="17.5" font-size="8.5" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">断键不合理（单步不可靠）</text>
      <rect x="136" y="29" width="166" height="24" rx="6" fill="#F1F3FD" stroke="#0028AA" stroke-width="0.9"/>
      <text x="219" y="44.5" font-size="8.5" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">步骤冗余（召回对 · 路线长）</text>
      <rect x="136" y="56" width="166" height="24" rx="6" fill="#F4F6FA" stroke="#CBD4E6" stroke-width="0.9"/>
      <text x="219" y="71.5" font-size="8.5" font-weight="bold" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">条件不现实（尚缺条件特征）</text>
      <!-- Gate arrows -->
      <!-- Row 1: update both -->
      <line x1="304" y1="14" x2="394" y2="14" stroke="#008A50" stroke-width="1.8"/>
      <path d="M 389 10 L 395 14 L 389 18" fill="none" stroke="#008A50" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>
      <circle cx="349" cy="14" r="7" fill="#E6F6EE" stroke="#008A50" stroke-width="1"/>
      <text x="349" y="17" font-size="8.5" font-weight="bold" fill="#008A50" text-anchor="middle" font-family="Arial">✓</text>
      <!-- Row 2: mask theta, update w -->
      <line x1="304" y1="41" x2="394" y2="41" stroke="#0028AA" stroke-width="1.8"/>
      <path d="M 389 37 L 395 41 L 389 45" fill="none" stroke="#0028AA" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>
      <rect x="319" y="33" width="60" height="16" rx="8" fill="#FFF1F2" stroke="#FF2841" stroke-width="0.8"/>
      <text x="349" y="44" font-size="7.5" font-weight="bold" fill="#FF2841" text-anchor="middle" font-family="Microsoft YaHei">✕ 掩蔽 θ</text>
      <!-- Row 3: archive only -->
      <line x1="304" y1="68" x2="394" y2="68" stroke="#94A3B8" stroke-width="1.5" stroke-dasharray="4 3"/>
      <path d="M 389 64 L 395 68 L 389 72" fill="none" stroke="#94A3B8" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>
      <circle cx="349" cy="68" r="7" fill="#F4F6FA" stroke="#94A3B8" stroke-width="1"/>
      <text x="349" y="71" font-size="8.0" font-weight="bold" fill="#595959" text-anchor="middle" font-family="Arial">✕</text>
      <!-- Right target boxes -->
      <rect x="398" y="2" width="174" height="24" rx="6" fill="#0028AA"/>
      <text x="485" y="17.5" font-size="8.5" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Microsoft YaHei">更新来源 θ 与特征权重 w</text>
      <rect x="398" y="29" width="174" height="24" rx="6" fill="#E6ECFA" stroke="#0028AA" stroke-width="0.9"/>
      <text x="485" y="44.5" font-size="8.5" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">仅更新路线特征权重 w</text>
      <rect x="398" y="56" width="174" height="24" rx="6" fill="#F4F6FA" stroke="#CBD4E6" stroke-width="0.9"/>
      <text x="485" y="71.5" font-size="8.5" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">暂不更新，仅积累训练数据</text>
    </svg>'''
    add_svg(slide, mask_svg, "p04_grad_mask", 6.92, 5.15, 5.74, 0.82, scale=280)

    prog = add_box(slide, 6.92, 6.02, 5.74, 0.25, fill=LIGHT, radius=0.08)
    add_box(slide, 6.92, 6.02, 0.055, 0.25, fill=BLUE, radius=0.0)
    fill_tf(prog.text_frame, [[
        ("平台进展：", dict(size=7.3, bold=True, color=BLUE)),
        ("2026-11-25 组会已完成 Level 1 / 2 / 3 代码实现与对比，支撑文献置顶与专家偏好校准。",
         dict(size=7.2, bold=False, color=NAVY)),
    ]], margins=(0.12, 0.01, 0.08, 0.01), align=PP_ALIGN.LEFT)

    out = ROOT / "04_后训练与融合排序.pptx"
    prs.save(str(out))
    print("saved", out)


# ---------------------------------------------------------------- page 05
def _svg_png(svg_body: str, name: str, w_px: int = 240, h_px: int = 240) -> str:
    """Render an inline SVG string to a cached high-DPI transparent PNG via PyMuPDF."""
    import pymupdf
    cache_dir = ROOT / "_qa" / "p05_icons"
    cache_dir.mkdir(parents=True, exist_ok=True)
    out = cache_dir / f"{name}.png"
    svg = svg_body.strip()
    if not svg.startswith("<svg"):
        svg = f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w_px} {h_px}">{svg}</svg>'
    doc = pymupdf.open(stream=svg.encode("utf-8"), filetype="svg")
    page = doc[0]
    rect = page.rect
    sx = w_px / max(rect.width, 1)
    sy = h_px / max(rect.height, 1)
    pix = page.get_pixmap(matrix=pymupdf.Matrix(sx, sy), alpha=True)
    pix.save(str(out))
    return str(out)


def add_svg(slide, svg_body: str, name: str, x: float, y: float, w: float, h: float, scale: int = 320):
    w_px = max(64, int(round(w * scale)))
    h_px = max(64, int(round(h * scale)))
    path = _svg_png(svg_body, name, w_px, h_px)
    return slide.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))


def build_05():
    prs, slide = new_deck(page_num=5)
    set_title(slide, "二、", "核心工作与成果 – 逆合成 Agent：从融合排序到自主规划")

    GREEN = "008A50"
    GREEN_BG = "E6F6EE"
    BORDER = "CBD4E6"
    SLATE = "4E6174"

    # 结论条
    bar = add_box(slide, 0.60, 0.98, 12.16, 0.42, fill=LIGHT, radius=0.14)
    fill_tf(bar.text_frame, [
        [("融合排序只能比较已有路线；自主规划 Agent 基于反应先例与库存反馈动态调整断键方案，提交完整路线后由验证器评分，训练阶段用 GRPO 持续优化策略。",
          dict(size=10, bold=True, color=BLUE))],
    ], margins=(0.14, 0.03, 0.14, 0.03), align=PP_ALIGN.LEFT, line_spacing=1.05)

    def col_hdr(x, y, w, num, title, bg):
        add_box(slide, x, y, w, 0.28, fill=bg, radius=0.10)
        badge = add_box(slide, x + 0.08, y + 0.04, 0.28, 0.20, fill="FFFFFF", radius=0.18)
        fill_tf(badge.text_frame, [[(num, dict(size=8.0, bold=True, color=bg))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
        add_textbox(slide, x + 0.40, y + 0.01, w - 0.48, 0.26,
                    [[(title, dict(size=10.5, bold=True, color="FFFFFF"))]],
                    margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)

    # ================= 左栏 01: 多模型融合排序 (x=0.60, w=2.36) =================
    col_hdr(0.60, 1.48, 2.36, "01", "多模型融合排序", SLATE)
    add_box(slide, 0.60, 1.82, 2.36, 3.76, fill=LIGHT2, line=BORDER, line_w=0.6, radius=0.08)

    c1_svgs = [
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#4E6174" stroke-width="1.9"><polygon points="12 4 18.5 7.75 18.5 15.25 12 19 5.5 15.25 5.5 7.75"/><line x1="18.5" y1="7.75" x2="21.5" y2="6"/><circle cx="12" cy="11.5" r="2.6" stroke-dasharray="2 1.5"/></svg>',
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#4E6174" stroke-width="1.9"><rect x="3" y="4" width="6" height="6" rx="1.2"/><rect x="9" y="9" width="6" height="6" rx="1.2" fill="#FFFFFF"/><rect x="15" y="14" width="6" height="6" rx="1.2" fill="#FFFFFF"/></svg>',
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#4E6174" stroke-width="1.9"><path d="M6 4v5a4 4 0 004 4h4a4 4 0 004-4V4M12 13v7" stroke-linecap="round"/><circle cx="6" cy="4" r="1.5" fill="#4E6174"/><circle cx="18" cy="4" r="1.5" fill="#4E6174"/><circle cx="12" cy="20" r="1.5" fill="#4E6174"/></svg>',
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#4E6174" stroke-width="1.9"><path d="M4 7h11M4 12h8M4 17h5M18 7v10m0 0l-2.5-2.5M18 17l2.5-2.5" stroke-linecap="round" stroke-linejoin="round"/></svg>',
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#FFFFFF" stroke-width="1.9"><path d="M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2" stroke-linecap="round"/><path d="M9 12h6M9 16h4" stroke-linecap="round"/></svg>',
    ]
    c1_steps = [
        ("目标分子", False),
        ("逆合成模型 A、B、C", False),
        ("汇总各模型候选路线", False),
        ("融合打分与排序", False),
        ("输出前 K 条路线", True),
    ]
    sy = 1.92
    for idx, (stxt, is_out) in enumerate(c1_steps):
        add_box(slide, 0.72, sy, 2.12, 0.31,
                fill=SLATE if is_out else "FFFFFF",
                line=None if is_out else BORDER, line_w=0.7, radius=0.10)
        add_box(slide, 0.78, sy + 0.045, 0.22, 0.22,
                fill="64788C" if is_out else LIGHT, radius=0.14)
        add_svg(slide, c1_svgs[idx], f"c1_{idx}", 0.805, sy + 0.07, 0.17, 0.17)
        add_textbox(slide, 1.04, sy + 0.02, 1.74, 0.27,
                    [[(stxt, dict(size=8.2, bold=True, color="FFFFFF" if is_out else INK))]],
                    margins=(0.02, 0, 0.02, 0), align=PP_ALIGN.LEFT)
        if idx < 4:
            add_arrow(slide, 1.78, sy + 0.32, 1.78, sy + 0.44, color=GREY, width=1.0)
            sy += 0.46
        else:
            sy += 0.40

    add_box(slide, 0.72, 4.24, 2.12, 1.24, fill="FFFFFF", line=RED, line_w=0.9, radius=0.08)
    add_box(slide, 0.72, 4.24, 0.05, 1.24, fill=RED, radius=0.0)
    warn_svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#FF2841" stroke-width="2.3"><path stroke-linecap="round" stroke-linejoin="round" d="M12 9v2m0 4h.01m-6.938 4h13.856c1.54 0 2.502-1.667 1.732-3L13.732 4c-.77-1.333-2.694-1.333-3.464 0L3.34 16c-.77 1.333.192 3 1.732 3z"/></svg>'
    add_svg(slide, warn_svg, "warn", 0.84, 4.35, 0.17, 0.17)
    add_textbox(slide, 1.04, 4.33, 1.70, 0.22,
                [[("候选范围受限", dict(size=8.8, bold=True, color=RED))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, 0.84, 4.56, 1.90, 0.86,
                [[("排序只能比较已有路线。如果所有模型都遗漏了某种断键方案，调整排序也无法补回这条路线。",
                   dict(size=7.9, bold=False, color=INK))]],
                anchor=MSO_ANCHOR.TOP, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT, line_spacing=1.12)

    # ================= 中栏 02: 逆合成 Agent 技术架构 (x=3.12, w=7.08) =================
    col_hdr(3.12, 1.48, 7.08, "02", "逆合成 Agent 技术架构", NAVY)

    # 输入条
    add_box(slide, 3.12, 1.82, 7.08, 0.29, fill=LIGHT, line=BORDER, line_w=0.6, radius=0.10)
    in_tag = add_box(slide, 3.20, 1.855, 0.42, 0.22, fill=BLUE, radius=0.16)
    fill_tf(in_tag.text_frame, [[("输入", dict(size=7.8, bold=True, color="FFFFFF"))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
    add_textbox(slide, 3.66, 1.83, 4.46, 0.27,
                [[("目标分子 SMILES、最大步数、路线数量及原料限制", dict(size=8.1, bold=True, color=NAVY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_box(slide, 8.16, 1.855, 1.96, 0.22, fill="FFFFFF", line=BORDER, line_w=0.7, radius=0.12)
    hex_svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#0028AA" stroke-width="2.1"><polygon points="12 3 19.5 7.5 19.5 16.5 12 21 4.5 16.5 4.5 7.5"/></svg>'
    add_svg(slide, hex_svg, "smi_hex", 8.23, 1.895, 0.14, 0.14)
    add_textbox(slide, 8.38, 1.86, 1.70, 0.21,
                [[("CC(=O)Oc1ccccc1C(=O)O", dict(size=6.8, bold=False, color=BLUE, name="Consolas"))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)

    # Agent Loop 深蓝主机框
    add_box(slide, 3.12, 2.16, 7.08, 1.66, fill=NAVY, line=BLUE, line_w=0.8, radius=0.10)
    loop_ico = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#7DD3FC" stroke-width="2.2"><path stroke-linecap="round" stroke-linejoin="round" d="M4 4v5h.582m15.356 2A8.001 8.001 0 004.582 9m0 0H9m11 11v-5h-.581m0 0a8.003 8.003 0 01-15.357-2m15.357 2H15"/></svg>'
    add_box(slide, 3.24, 2.21, 0.20, 0.20, fill="133E82", line="4C82D6", line_w=0.6, radius=0.16)
    add_svg(slide, loop_ico, "loop_hdr", 3.265, 2.235, 0.15, 0.15)
    add_textbox(slide, 3.48, 2.19, 1.80, 0.24,
                [[("LLM Agent 自主规划", dict(size=9.2, bold=True, color="FFFFFF"))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    loop_pill = add_box(slide, 5.32, 2.215, 1.48, 0.19, fill="163F80", line="4C82D6", line_w=0.6, radius=0.35)
    fill_tf(loop_pill.text_frame, [[("环状闭环 · Agent Loop", dict(size=7.0, bold=True, color="D6E8FF"))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
    add_textbox(slide, 6.90, 2.20, 3.18, 0.22,
                [[("顺时针多轮迭代直至生成可行路线", dict(size=7.4, color="B8D4F8"))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

    # 轨道环与发光顺时针弧线 SVG 背景（使用纯半透明图元，避免渐变黑底）
    orbit_svg = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 696 138">
      <ellipse cx="348" cy="69" rx="138" ry="56" fill="#0028AA" fill-opacity="0.28"/>
      <ellipse cx="348" cy="69" rx="92" ry="46" fill="#00A5FF" fill-opacity="0.16"/>
      <ellipse cx="348" cy="69" rx="224" ry="56" fill="none" stroke="#7DD3FC" stroke-opacity="0.25" stroke-width="1.6" stroke-dasharray="5 4"/>
      <circle cx="348" cy="69" r="52" fill="none" stroke="#7DD3FC" stroke-opacity="0.42" stroke-width="1.5" stroke-dasharray="5 4"/>
      <!-- Top arc STEP1 -> STEP2 -->
      <path d="M 262 24 Q 348 3 432 24" fill="none" stroke="#7DD3FC" stroke-width="2.6" stroke-linecap="round"/>
      <path d="M 424 17 L 434 25 L 421 27" fill="none" stroke="#7DD3FC" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/>
      <!-- Right arc STEP2 -> STEP3 (clearly visible in gap y=58..80) -->
      <path d="M 560 60 Q 582 69 561 77" fill="none" stroke="#5EEAD4" stroke-width="2.5" stroke-linecap="round"/>
      <path d="M 569 72 L 560 78 L 559 68" fill="none" stroke="#5EEAD4" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>
      <!-- Bottom arc STEP3 -> STEP4 -->
      <path d="M 434 114 Q 348 135 264 114" fill="none" stroke="#00A5FF" stroke-width="2.6" stroke-linecap="round"/>
      <path d="M 272 121 L 262 113 L 275 111" fill="none" stroke="#7DD3FC" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/>
      <!-- Left arc STEP4 -> STEP1 (clearly visible in gap y=58..80) -->
      <path d="M 136 78 Q 114 69 135 61" fill="none" stroke="#7DD3FC" stroke-width="2.5" stroke-linecap="round"/>
      <path d="M 127 66 L 136 60 L 137 70" fill="none" stroke="#7DD3FC" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>
    </svg>'''
    add_svg(slide, orbit_svg, "agent_orbit_v3", 3.18, 2.44, 6.96, 1.38, scale=260)

    # 中心枢纽圆
    add_box(slide, 6.18, 2.71, 0.96, 0.84, fill=BLUE, line="7DD3FC", line_w=1.4, shape=MSO_SHAPE.OVAL, radius=None)
    icons = ROOT / "materials" / "05-agent-loop"
    slide.shapes.add_picture(str(icons / "agent-loop.png"), Inches(6.50), Inches(2.745), width=Inches(0.32))
    add_textbox(slide, 6.20, 3.01, 0.92, 0.44,
                [[("Agent Loop", dict(size=8.2, bold=True, color="FFFFFF"))],
                 [("反思 · 规划闭环", dict(size=6.5, bold=False, color="D6E8FF"))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER, line_spacing=1.0)

    # STEP 1-4 科学图例 + 卡片
    step_specs = [
        (3.24, 2.48, "STEP 1", "理解目标", "解析分子结构与约束", BLUE, LIGHT),
        (7.56, 2.48, "STEP 2", "选择断键", "决策候选拆分位点", "3730A3", "EEF2FF"),
        (7.56, 3.24, "STEP 3", "调用工具", "检索先例与原料库存", "005A9E", "EBF7FD"),
        (3.24, 3.24, "STEP 4", "反馈调整路线", "剪枝改道或继续拆分", "B45309", "FEF7EC"),
    ]
    for idx, (sx, sy, stag, stitle, sdesc, tag_c, bg_c) in enumerate(step_specs):
        add_box(slide, sx, sy, 2.52, 0.54, fill="FFFFFF", line="D6E4FA", line_w=0.7, radius=0.10)
        add_box(slide, sx + 0.06, sy + 0.055, 0.60, 0.43, fill=bg_c, line=BORDER, line_w=0.5, radius=0.10)
        slide.shapes.add_picture(
            str(icons / f"step-{idx + 1}.png"),
            Inches(sx + 0.15), Inches(sy + 0.06), width=Inches(0.42),
        )
        sp = add_box(slide, sx + 0.72, sy + 0.055, 0.48, 0.145, fill=bg_c, radius=0.16)
        fill_tf(sp.text_frame, [[(stag, dict(size=6.2, bold=True, color=tag_c))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
        add_textbox(slide, sx + 0.72, sy + 0.20, 1.74, 0.31,
                    [[(stitle, dict(size=8.4, bold=True, color=NAVY))],
                     [(sdesc, dict(size=6.9, bold=False, color=GREY))]],
                    margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT, line_spacing=1.0)

    # 中排左：六类化学工具 + 四类知识资源 (x=3.12, w=2.84)
    add_textbox(slide, 3.12, 3.84, 2.84, 0.16,
                [[("↕ 调用工具并获取反馈", dict(size=7.6, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
    add_box(slide, 3.12, 4.00, 2.84, 0.20, fill=LIGHT2, line=BORDER, line_w=0.6, radius=0.08)
    flask_svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#0028AA" stroke-width="2"><path d="M9 3h6m-5 0v6l-5 9a2 2 0 001.7 3h10.6a2 2 0 001.7-3l-5-9V3" stroke-linecap="round" stroke-linejoin="round"/></svg>'
    add_svg(slide, flask_svg, "flask_hdr", 3.92, 4.03, 0.14, 0.14)
    add_textbox(slide, 4.08, 4.00, 1.30, 0.20,
                [[("六类化学工具", dict(size=7.8, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)

    tools = ["分子结构分析", "反应先例检索", "候选断键验证", "原料库存查询", "反应类型识别", "条件与文献检索"]
    for idx, tname in enumerate(tools):
        col, row = idx % 2, idx // 2
        tx = 3.12 + col * 1.44
        ty = 4.23 + row * 0.195
        tb = add_box(slide, tx, ty, 1.40, 0.175, fill="FFFFFF", line=BORDER, line_w=0.6, radius=0.08)
        fill_tf(tb.text_frame, [[("• " + tname, dict(size=6.9, bold=False, color=INK))]],
                margins=(0.05, 0, 0.03, 0), align=PP_ALIGN.LEFT)

    add_textbox(slide, 3.12, 4.82, 2.84, 0.15,
                [[("↑ 四类知识资源为工具提供数据", dict(size=7.0, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
    knowledges = ["反应数据与模板", "专利索引", "原料库存库", "PubChem 缓存"]
    for idx, kname in enumerate(knowledges):
        col, row = idx % 2, idx // 2
        kx = 3.12 + col * 1.44
        ky = 4.98 + row * 0.155
        kb = add_box(slide, kx, ky, 1.40, 0.14, fill=LIGHT, line=BORDER, line_w=0.5, radius=0.08)
        fill_tf(kb.text_frame, [[(kname, dict(size=6.8, bold=True, color=NAVY))]],
                margins=(0.03, 0, 0.03, 0), align=PP_ALIGN.CENTER)

    # 中排中：六项路线验证与评价 + 验证器输出 (x=6.06, w=2.84)
    add_textbox(slide, 6.06, 3.84, 2.84, 0.16,
                [[("↓ 提交完整路线", dict(size=7.6, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
    add_box(slide, 6.06, 4.00, 2.84, 0.20, fill=LIGHT2, line=BORDER, line_w=0.6, radius=0.08)
    shield_svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#0028AA" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M9 12l2 2 4-4m5.618-4.016A11.955 11.955 0 0112 2.944a11.955 11.955 0 01-8.618 3.04A12.02 12.02 0 003 9c0 5.591 3.824 10.29 9 11.622 5.176-1.332 9-6.03 9-11.622 0-1.042-.133-2.052-.382-3.016z"/></svg>'
    add_svg(slide, shield_svg, "shield_hdr", 6.71, 4.03, 0.14, 0.14)
    add_textbox(slide, 6.87, 4.00, 1.55, 0.20,
                [[("六项路线验证与评价", dict(size=7.8, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)

    checks = ["分子合法性", "反应依据", "库存可得性", "路线完整性", "约束满足度", "效率与多样性"]
    for idx, cname in enumerate(checks):
        col, row = idx % 2, idx // 2
        vx = 6.06 + col * 1.44
        vy = 4.23 + row * 0.195
        vb = add_box(slide, vx, vy, 1.40, 0.175, fill="FFFFFF", line=BORDER, line_w=0.6, radius=0.08)
        fill_tf(vb.text_frame, [[("• " + cname, dict(size=6.9, bold=False, color=INK))]],
                margins=(0.05, 0, 0.03, 0), align=PP_ALIGN.LEFT)

    add_arrow(slide, 7.48, 4.82, 7.48, 4.91, color=BLUE, width=1.0)
    add_box(slide, 6.06, 4.92, 2.84, 0.36, fill=LIGHT, line=BLUE, line_w=0.8, radius=0.08)
    add_textbox(slide, 6.13, 4.94, 1.38, 0.32,
                [[("验证器输出", dict(size=7.8, bold=True, color=NAVY))],
                 [("通过与否 · 奖励分数", dict(size=6.6, bold=False, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT, line_spacing=1.0)
    p_badge = add_box(slide, 7.56, 4.96, 0.60, 0.18, fill=GREEN_BG, line=GREEN, line_w=0.6, radius=0.14)
    fill_tf(p_badge.text_frame, [[("PASS ✓", dict(size=6.6, bold=True, color=GREEN))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
    r_badge = add_box(slide, 8.21, 4.96, 0.62, 0.18, fill="FFFFFF", line=BORDER, line_w=0.6, radius=0.14)
    fill_tf(r_badge.text_frame, [[("R=0.92", dict(size=6.6, bold=True, color=BLUE))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
    add_box(slide, 7.56, 5.18, 1.27, 0.055, fill="FFFFFF", line=BORDER, line_w=0.4, radius=0.4)
    add_box(slide, 7.56, 5.18, 1.09, 0.055, fill=GREEN, radius=0.4)

    # 中排右：GRPO 强化学习 (x=9.00, w=1.20)
    add_arrow(slide, 8.91, 5.10, 8.99, 5.10, color=BLUE, width=1.0)
    add_arrow(slide, 9.60, 3.98, 9.60, 3.84, color=BLUE, width=1.15)
    add_box(slide, 9.00, 4.00, 1.20, 1.28, fill=LIGHT, line=BLUE, line_w=0.85, radius=0.08)
    t_pill = add_box(slide, 9.20, 4.06, 0.80, 0.17, fill=BLUE, radius=0.16)
    fill_tf(t_pill.text_frame, [[("训练阶段", dict(size=6.8, bold=True, color="FFFFFF"))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
    add_textbox(slide, 9.03, 4.25, 1.14, 0.29,
                [[("GRPO", dict(size=8.8, bold=True, color=NAVY))],
                 [("策略优化", dict(size=7.4, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER, line_spacing=0.95)
    add_box(slide, 9.10, 4.57, 1.00, 0.33, fill="FFFFFF", line=BORDER, line_w=0.5, radius=0.08)
    for bi, (bh, bc) in enumerate([(0.10, "B7C6EA"), (0.17, "6E8EE0"), (0.24, BLUE), (0.14, "B7C6EA")]):
        add_box(slide, 9.19 + bi * 0.22, 4.86 - bh, 0.14, bh, fill=bc, radius=0.12)
    add_textbox(slide, 9.03, 4.92, 1.14, 0.34,
                [[("比较同题多轨迹", dict(size=6.6, color=GREY))],
                 [("更新策略", dict(size=7.3, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER, line_spacing=1.0)

    # 输出条 + 奖励反馈 (y=5.32..5.58)
    add_box(slide, 3.12, 5.32, 5.78, 0.26, fill=NAVY, radius=0.08)
    out_tag = add_box(slide, 3.20, 5.35, 0.44, 0.20, fill=GREEN, radius=0.16)
    fill_tf(out_tag.text_frame, [[("输出", dict(size=7.3, bold=True, color="FFFFFF"))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
    add_textbox(slide, 3.70, 5.33, 4.80, 0.24,
                [[("满足任务约束、通过反应与库存检查的逆合成路线", dict(size=8.1, bold=True, color="FFFFFF"))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    tree_svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 28 20" fill="none" stroke="#6EE7B7" stroke-width="2"><circle cx="5" cy="10" r="2.5" fill="#6EE7B7"/><path d="M7.5 10h6m0 0l4-5m-4 5l4 5" stroke-linecap="round"/><circle cx="20" cy="5" r="2.2"/><circle cx="20" cy="15" r="2.2"/></svg>'
    add_svg(slide, tree_svg, "out_tree", 8.54, 5.365, 0.24, 0.17)

    rew_box = add_box(slide, 9.00, 5.32, 1.20, 0.26, fill=LIGHT2, line=BLUE, line_w=0.8, radius=0.08)
    fill_tf(rew_box.text_frame, [[("奖励 ↑", dict(size=8.0, bold=True, color=BLUE))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)

    # ================= 右栏 03: 核心能力升级 (x=10.36, w=2.40) =================
    col_hdr(10.36, 1.48, 2.40, "03", "核心能力升级", BLUE)
    c3_svgs = [
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#0028AA" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M12 2v4m0 12v4M4.93 4.93l2.83 2.83m8.48 8.48l2.83 2.83M2 12h4m12 0h4M4.93 19.07l2.83-2.83m8.48-8.48l2.83-2.83"/><circle cx="12" cy="12" r="3"/></svg>',
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#0028AA" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M12 6.253v13m0-13C10.832 5.477 9.246 5 7.5 5S4.168 5.477 3 6.253v13C4.168 18.477 5.754 18 7.5 18s3.332.477 4.5 1.253m0-13C13.168 5.477 14.754 5 16.5 5c1.747 0 3.332.477 4.5 1.253v13C19.832 18.477 18.247 18 16.5 18c-1.746 0-3.332.477-4.5 1.253"/></svg>',
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#0028AA" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M9 12l2 2 4-4m6 2a9 9 0 11-18 0 9 9 0 0118 0z"/></svg>',
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#0028AA" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M12 6V4m0 2a2 2 0 100 4m0-4a2 2 0 110 4m-6 8a2 2 0 100-4m0 4a2 2 0 110-4m0 4v2m0-6V4m6 6v10m6-2a2 2 0 100-4m0 4a2 2 0 110-4m0 4v2m0-6V4"/></svg>',
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#0028AA" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M13 7h8m0 0v8m0-8l-8 8-4-4-6 6"/></svg>',
    ]
    caps = [
        ("自主决策", "根据任务选工具，决定下一步断键。"),
        ("知识增强", "检索相似反应与专利，支撑断键。"),
        ("过程验证", "缺反应依据时提交前可更换方案。"),
        ("约束控制", "原料缺货时深度内继续拆或改道。"),
        ("策略学习", "比较同题多轨迹，提升高分采样率。"),
    ]
    for idx, (cname, cdesc) in enumerate(caps):
        cy = 1.82 + idx * 0.765
        add_box(slide, 10.36, cy, 2.40, 0.70, fill=LIGHT2, line=BORDER, line_w=0.6, radius=0.09)
        add_box(slide, 10.45, cy + 0.13, 0.30, 0.30, fill=LIGHT, line=BORDER, line_w=0.5, radius=0.14)
        add_svg(slide, c3_svgs[idx], f"c3_{idx}", 10.50, cy + 0.18, 0.20, 0.20)
        add_textbox(slide, 10.81, cy + 0.05, 1.88, 0.60,
                    [[(cname, dict(size=8.8, bold=True, color=BLUE))],
                     [(cdesc, dict(size=7.4, bold=False, color=INK))]],
                    anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT,
                    line_spacing=1.08, space_after=2)

    # ================= 底部三组升级结论条 (y=5.66..5.98) =================
    upgrades = [
        ("多路候选生成", "自主路线规划"),
        ("融合排序", "逐步验证与调整"),
        ("单次任务评分", "多轮策略学习"),
    ]
    uw, ug = (12.16 - 2 * 0.20) / 3, 0.20
    for idx, (lhs, rhs) in enumerate(upgrades):
        ux = 0.60 + idx * (uw + ug)
        ub = add_box(slide, ux, 5.66, uw, 0.32, fill=LIGHT, line=BORDER, line_w=0.7, radius=0.10)
        fill_tf(ub.text_frame, [[
            (lhs + "  ", dict(size=8.6, bold=False, color=GREY)),
            ("→  ", dict(size=9.0, bold=True, color=BLUE)),
            (rhs, dict(size=8.8, bold=True, color=NAVY)),
        ]], margins=(0.08, 0, 0.08, 0), align=PP_ALIGN.CENTER)

    # ================= 底部设计依据脚注 (y=6.05..6.34) =================
    foot = add_box(slide, 0.60, 6.05, 12.16, 0.29, fill=LIGHT2, radius=0.08)
    fill_tf(foot.text_frame, [[
        ("设计依据（《Agent 架构论文分享》）：", dict(size=8.0, bold=False, color=GREY)),
        ("Delivered Quality = Coverage × Selection Reliability × Budget Efficiency", dict(size=8.0, bold=True, color=BLUE)),
        (" —— 多候选生成、验证选择与推理预算分配的乘积决定最终交付质量。", dict(size=8.0, bold=False, color=GREY)),
    ]], margins=(0.12, 0.01, 0.12, 0.01), align=PP_ALIGN.LEFT)

    out = ROOT / "05_逆合成Agent.pptx"
    prs.save(str(out))
    print("saved", out)


if __name__ == "__main__":
    which = sys.argv[1:] or ["01"]
    for w in which:
        globals()[f"build_{w}"]()
