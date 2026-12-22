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


def new_deck(layout_name="标题与内容", page_num=1, prs=None):
    if prs is None:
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


def _finish_slide(prs, prs_in, filename):
    if prs_in is None:
        out = ROOT / filename
        prs.save(str(out))
        print("saved", out)


# ---------------------------------------------------------------- page 01
def build_01(prs_in=None, page_num=1):
    prs, slide = new_deck(page_num=page_num, prs=prs_in)
    set_title(slide, "二、", "核心工作与成果 – 平台总览")

    BORDER = "CBD4E6"

    # 结论条 (y=0.98..1.38)
    bar = add_box(slide, 0.60, 0.98, 12.16, 0.40, fill=LIGHT, radius=0.14)
    fill_tf(bar.text_frame, [[
        ("围绕 RetroNova 智能体工作流，负责评测基准搭建、五模型评估择优、领域后训练方案、正向验证选型与融合排序；同时探索自主规划 Agent 与分子生成。",
         dict(size=10.1, bold=True, color=BLUE)),
    ]], margins=(0.14, 0.03, 0.14, 0.03), align=PP_ALIGN.LEFT, line_spacing=1.05)

    # ================= 上半区 A: 左→右 发散召回 → 清洗扩展 → 验证收敛 架构图 =================
    add_textbox(slide, 0.60, 1.44, 4.00, 0.24,
                [[("A  RetroNova 智能体工作流", dict(size=11.0, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, 5.40, 1.46, 7.36, 0.20,
                [[("浅蓝框 = 我重点评估、选型或优化的环节   ·   白框 = 通用工程与评测对齐环节", dict(size=8.0, color=GREY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

    # 1216 x 186 SVG: 左输入 -> 1分5扇出 + 文献旁路 -> 汇聚去重与前驱物展开 -> ★正向验证 -> ★融合排序 -> Top-K输出
    flow_svg = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1216 186">
      <!-- 阶段浅底分区提示 -->
      <rect x="0" y="0" width="356" height="186" rx="10" fill="#F8FAFF" stroke="#E3E7F0" stroke-width="0.9"/>
      <text x="12" y="15" font-size="8.0" font-weight="bold" fill="#5D76B8" font-family="Microsoft YaHei">01 输入与多源发散召回</text>
      <rect x="366" y="0" width="374" height="186" rx="10" fill="#FFFFFF" stroke="#E3E7F0" stroke-width="0.9"/>
      <text x="378" y="15" font-size="8.0" font-weight="bold" fill="#595959" font-family="Microsoft YaHei">02 规范汇聚与前驱体扩展</text>
      <rect x="750" y="0" width="466" height="186" rx="10" fill="#F8FAFF" stroke="#CBD4E6" stroke-width="0.9"/>
      <text x="762" y="15" font-size="8.0" font-weight="bold" fill="#0028AA" font-family="Microsoft YaHei">03 校验筛选与融合排序收敛</text>

      <!-- ① 目标分子输入 (x=12..106, y=64..128) -->
      <rect x="12" y="64" width="94" height="64" rx="8" fill="#FFFFFF" stroke="#CBD4E6" stroke-width="1.2"/>
      <polygon points="59,74 66,78 66,86 59,90 52,86 52,78" fill="#F1F3FD" stroke="#0028AA" stroke-width="1.3"/>
      <text x="59" y="106" font-size="10.2" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">目标分子</text>
      <text x="59" y="119" font-size="7.8" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">电解液分子输入</text>

      <!-- 1 分 5 扇出与文献旁路弧线 -->
      <path d="M 106 96 C 128 96, 128 48, 152 48" fill="none" stroke="#0028AA" stroke-width="1.6"/>
      <path d="M 106 96 C 128 96, 128 70, 152 70" fill="none" stroke="#0028AA" stroke-width="1.6"/>
      <path d="M 106 96 L 152 92" fill="none" stroke="#8FA6DC" stroke-width="1.3"/>
      <path d="M 106 96 C 128 96, 128 114, 152 114" fill="none" stroke="#8FA6DC" stroke-width="1.3"/>
      <path d="M 106 96 C 128 96, 128 136, 152 136" fill="none" stroke="#8FA6DC" stroke-width="1.3"/>
      <path d="M 106 96 C 128 96, 128 164, 152 164" fill="none" stroke="#94A3B8" stroke-width="1.3"/>

      <!-- ② 高亮组: 多模型并行召回 (x=152..344, y=22..148) -->
      <rect x="152" y="22" width="192" height="124" rx="8" fill="#F1F3FD" stroke="#0028AA" stroke-width="1.5"/>
      <text x="248" y="35" font-size="9.5" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">多模型并行召回（5路）</text>
      <!-- 5 model pills -->
      <rect x="160" y="40" width="176" height="18" rx="4" fill="#FFFFFF" stroke="#0028AA" stroke-width="1.0"/>
      <text x="168" y="52.5" font-size="8.4" font-weight="bold" fill="#0028AA" font-family="Arial">RetroChimera</text>
      <rect x="292" y="42.5" width="38" height="13" rx="3" fill="#0028AA"/>
      <text x="311" y="51.5" font-size="6.8" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Microsoft YaHei">主力引入</text>

      <rect x="160" y="61" width="176" height="18" rx="4" fill="#FFFFFF" stroke="#0028AA" stroke-width="1.0"/>
      <text x="168" y="73.5" font-size="8.4" font-weight="bold" fill="#0028AA" font-family="Arial">RetroReasoner</text>
      <rect x="292" y="63.5" width="38" height="13" rx="3" fill="#E6ECFA"/>
      <text x="311" y="72.5" font-size="6.8" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">训练底座</text>

      <rect x="160" y="82" width="176" height="18" rx="4" fill="#FFFFFF" stroke="#CBD4E6" stroke-width="0.7"/>
      <text x="168" y="94.5" font-size="8.3" fill="#334155" font-family="Arial">RXNGraphormer</text>

      <rect x="160" y="103" width="176" height="18" rx="4" fill="#FFFFFF" stroke="#CBD4E6" stroke-width="0.7"/>
      <text x="168" y="115.5" font-size="8.3" fill="#334155" font-family="Arial">RSGPT</text>

      <rect x="160" y="124" width="176" height="18" rx="4" fill="#FFFFFF" stroke="#CBD4E6" stroke-width="0.7"/>
      <text x="168" y="136.5" font-size="8.3" fill="#334155" font-family="Arial">AiZynthFinder</text>

      <!-- 文献融合旁路 (x=152..344, y=151..178) -->
      <rect x="152" y="151" width="192" height="26" rx="6" fill="#FFFFFF" stroke="#CBD4E6" stroke-width="1.0"/>
      <text x="248" y="162.5" font-size="8.6" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">文献融合</text>
      <text x="248" y="173" font-size="7.1" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">文献路线并入候选池 · 保留来源标记</text>

      <!-- Converge arrows from Recall + Lit into Dedup -->
      <path d="M 344 84 C 362 84, 362 96, 378 96" fill="none" stroke="#0028AA" stroke-width="1.8"/>
      <path d="M 344 164 C 364 164, 364 108, 378 104" fill="none" stroke="#94A3B8" stroke-width="1.4"/>
      <polygon points="380,96 372,91 372,101" fill="#0028AA"/>

      <!-- ③ 规范化去重合并 (x=380..542, y=54..138) -->
      <rect x="380" y="54" width="162" height="84" rx="8" fill="#FFFFFF" stroke="#CBD4E6" stroke-width="1.2"/>
      <text x="461" y="79" font-size="10.2" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">规范化去重合并</text>
      <text x="461" y="99" font-size="8.0" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">SMILES 格式统一</text>
      <text x="461" y="113" font-size="8.0" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">合法性校验 · 原子守恒</text>
      <text x="461" y="127" font-size="8.0" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">跨来源候选路线去重</text>

      <!-- Arrow Dedup -> Precursor -->
      <line x1="542" y1="96" x2="564" y2="96" stroke="#8FA6DC" stroke-width="1.8"/>
      <polygon points="566,96 558,91 558,101" fill="#8FA6DC"/>

      <!-- ④ 前驱物过滤/展开/可购性增强 (x=566..730, y=54..138) -->
      <rect x="566" y="54" width="164" height="84" rx="8" fill="#FFFFFF" stroke="#CBD4E6" stroke-width="1.2"/>
      <text x="648" y="78" font-size="9.8" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">前驱物过滤 / 展开</text>
      <text x="648" y="97" font-size="8.0" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">可购性增强 · 底物库</text>
      <text x="648" y="111" font-size="8.0" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">商业可购与合规校验</text>
      <text x="648" y="125" font-size="8.0" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">逆合成树多步展开</text>

      <!-- Arrow Precursor -> Forward Validation -->
      <line x1="730" y1="96" x2="758" y2="96" stroke="#0028AA" stroke-width="1.8"/>
      <polygon points="760,96 752,91 752,101" fill="#0028AA"/>

      <!-- ⑤ 高亮: 正向验证 (x=760..916, y=42..150) -->
      <rect x="760" y="42" width="156" height="108" rx="9" fill="#F1F3FD" stroke="#0028AA" stroke-width="1.6"/>
      <text x="838" y="65" font-size="10.4" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">正向验证</text>
      <text x="838" y="83" font-size="8.0" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">单步正反应 round-trip 校验</text>
      <rect x="772" y="94" width="132" height="44" rx="6" fill="#FFFFFF" stroke="#8FA6DC" stroke-width="0.9"/>
      <text x="838" y="111" font-size="8.4" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Arial">FlowER → Chemformer</text>
      <text x="838" y="128" font-size="7.6" fill="#008A50" font-weight="bold" text-anchor="middle" font-family="Microsoft YaHei">提速 ~1000× · 在线可用</text>

      <!-- Arrow Forward -> Ranking -->
      <line x1="916" y1="96" x2="938" y2="96" stroke="#0028AA" stroke-width="1.8"/>
      <polygon points="940,96 932,91 932,101" fill="#0028AA"/>

      <!-- ⑥ 高亮: 多维评分与融合排序 (x=940..1102, y=42..150) -->
      <rect x="940" y="42" width="162" height="108" rx="9" fill="#F1F3FD" stroke="#0028AA" stroke-width="1.6"/>
      <text x="1021" y="65" font-size="10.4" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">多维评分与融合排序</text>
      <text x="1021" y="83" font-size="8.0" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">来源衰减 + 路线特征 + 偏好</text>
      <rect x="952" y="94" width="138" height="44" rx="6" fill="#FFFFFF" stroke="#8FA6DC" stroke-width="0.9"/>
      <text x="1021" y="111" font-size="8.4" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Consolas">Σ θ_i(k_i) + w · φ</text>
      <text x="1021" y="128" font-size="7.6" fill="#001964" font-weight="bold" text-anchor="middle" font-family="Microsoft YaHei">已实现 L1–3 · 文献置顶</text>

      <!-- Arrow Ranking -> Output -->
      <line x1="1102" y1="96" x2="1122" y2="96" stroke="#001964" stroke-width="2.0"/>
      <polygon points="1124,96 1116,91 1116,101" fill="#001964"/>

      <!-- ⑦ 排序输出 (x=1124..1206, y=54..138) -->
      <rect x="1124" y="54" width="82" height="84" rx="8" fill="#001964"/>
      <circle cx="1146" cy="76" r="3" fill="#6EE7B7"/>
      <path d="M 1149 76 L 1164 76 M 1164 76 L 1176 68 M 1164 76 L 1176 84" stroke="#6EE7B7" stroke-width="1.6" fill="none"/>
      <circle cx="1179" cy="68" r="2.5" fill="#FFFFFF"/>
      <circle cx="1179" cy="84" r="2.5" fill="#FFFFFF"/>
      <text x="1165" y="106" font-size="10.0" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Microsoft YaHei">排序输出</text>
      <text x="1165" y="122" font-size="7.5" fill="#D6E8FF" text-anchor="middle" font-family="Arial">Top-K 路线</text>
    </svg>'''
    add_svg(slide, flow_svg, "p01_expand_converge", 0.60, 1.70, 12.16, 1.86, scale=280)

    # 评测基准底座横条（直观体现“评测基准覆盖全工作流”）(y=3.62..3.90)
    base = add_box(slide, 0.60, 3.62, 12.16, 0.28, fill=LIGHT, line=BORDER, line_w=0.6, radius=0.08)
    fill_tf(base.text_frame, [[
        ("全链路支撑底座｜自建零泄露电解液评测基准：", dict(size=8.4, bold=True, color=BLUE)),
        ("统一评估口径与难度分带，持续支撑多模型召回择优、正向验证筛选、融合排序回归与企业指标接入。",
         dict(size=8.2, bold=False, color=NAVY)),
    ]], margins=(0.14, 0.01, 0.14, 0.01), align=PP_ALIGN.LEFT)

    # ================= 下半区: 左 B (2x2) + 右 C (1x2) =================
    add_textbox(slide, 0.60, 4.02, 4.50, 0.22,
                [[("B  平台工作流内核心工作", dict(size=10.8, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, 8.80, 4.02, 3.96, 0.22,
                [[("C  独立延伸方向", dict(size=10.8, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, 10.60, 4.04, 2.16, 0.18,
                [[("跳出固定工作流的探索", dict(size=7.6, color=GREY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

    b_cards = [
        ("01｜评测基准", "覆盖工作流全流程",
         "自建零泄露电解液基准与统一口径；企业指标接入排序特征。"),
        ("02｜模型评估与择优", "多模型并行召回 · 正向验证",
         "五模型评估择优引入主力；正反应验证 FlowER 换为 Chemformer。"),
        ("03｜RetroReasoner 后训练", "多模型并行召回 · 单步增强",
         "设计电解液领域后训练方案，提升单步 LLM 召回覆盖。"),
        ("04｜融合排序模型", "多维评分与融合排序",
         "实现 Level 1–3 融合打分，支撑文献置顶与专家偏好校准。"),
    ]
    cw_b, gap_bx, ch_b, gap_by = 3.90, 0.18, 0.94, 0.12
    for idx, (head, scope, desc) in enumerate(b_cards):
        col, row = idx % 2, idx // 2
        cx = 0.60 + col * (cw_b + gap_bx)
        cy = 4.30 + row * (ch_b + gap_by)
        c = add_box(slide, cx, cy, cw_b, ch_b, fill=LIGHT2, line=BORDER, line_w=0.6, radius=0.08)
        fill_tf(c.text_frame, [
            [(head, dict(size=9.5, bold=True, color=BLUE)),
             ("   " + scope, dict(size=8.0, bold=True, color=NAVY))],
            [(desc, dict(size=8.4, bold=False, color=INK))],
        ], anchor=MSO_ANCHOR.MIDDLE, margins=(0.13, 0.05, 0.12, 0.05),
           align=PP_ALIGN.LEFT, line_spacing=1.12, space_after=3)

    c_cards = [
        ("05｜自主规划逆合成 Agent", "多轮自主规划 · 独立方向",
         "突破单向流水线约束，面向多轮断键决策、工具调用与过程验证反馈。"),
        ("06｜分子生成", "候选分子设计 · 独立方向",
         "面向电解液新分子候选结构生成，开展代表模型调研与测试对比。"),
    ]
    for row, (head, scope, desc) in enumerate(c_cards):
        cy = 4.30 + row * (ch_b + gap_by)
        c = add_box(slide, 8.80, cy, 3.96, ch_b, fill="FFFFFF", line=BLUE, line_w=1.0, radius=0.08)
        fill_tf(c.text_frame, [
            [(head, dict(size=9.5, bold=True, color=BLUE)),
             ("   " + scope, dict(size=8.0, bold=True, color=NAVY))],
            [(desc, dict(size=8.4, bold=False, color=INK))],
        ], anchor=MSO_ANCHOR.MIDDLE, margins=(0.13, 0.05, 0.12, 0.05),
           align=PP_ALIGN.LEFT, line_spacing=1.12, space_after=3)

    _finish_slide(prs, prs_in, "01_平台总览.pptx")


# ---------------------------------------------------------------- page 02
def build_02(prs_in=None, page_num=2):
    prs, slide = new_deck(page_num=page_num, prs=prs_in)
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
    sec_hdr(0.60, 1.48, 4.72, "01", "为什么自建与设计四原则")

    # 痛点视觉对比 SVG (公开库偏置 vs 样本方差对比)
    why_svg = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 472 90">
      <!-- Left: 公开库偏置 -->
      <rect x="0" y="0" width="228" height="90" rx="7" fill="#F2F4FD" stroke="#CBD4E6" stroke-width="0.9"/>
      <text x="12" y="16" font-size="8.4" font-weight="bold" fill="#0028AA" font-family="Microsoft YaHei">公开库（USPTO / ORD）失真</text>
      <rect x="10" y="23" width="208" height="26" rx="5" fill="#FFFFFF" stroke="#CBD4E6" stroke-width="0.7"/>
      <text x="18" y="34.5" font-size="7.7" font-weight="bold" fill="#595959" font-family="Microsoft YaHei">偏药物化学 · 模型已训练记忆</text>
      <text x="18" y="44.5" font-size="7.0" fill="#595959" font-family="Microsoft YaHei">直接评测得到记忆虚高分</text>
      <rect x="10" y="54" width="208" height="28" rx="5" fill="#E6ECFA" stroke="#8FA6DC" stroke-width="0.8"/>
      <text x="18" y="66" font-size="7.7" font-weight="bold" fill="#001964" font-family="Microsoft YaHei">电解液特征结构极稀少</text>
      <text x="18" y="77" font-size="7.0" fill="#0028AA" font-family="Microsoft YaHei">氟代醚 / 磺酸酯 / B·Si·P 几乎空白</text>

      <!-- Right: 样本量与标准误对比 -->
      <rect x="238" y="0" width="234" height="90" rx="7" fill="#FFFFFF" stroke="#CBD4E6" stroke-width="0.9"/>
      <text x="250" y="16" font-size="8.4" font-weight="bold" fill="#0028AA" font-family="Microsoft YaHei">样本量对比（消除高方差）</text>
      <text x="250" y="35" font-size="7.6" fill="#595959" font-family="Microsoft YaHei">原有内部集</text>
      <rect x="316" y="26" width="32" height="12" rx="3" fill="#CBD4E6"/>
      <text x="354" y="35" font-size="7.6" font-weight="bold" fill="#595959" font-family="Microsoft YaHei">~30 条（标准误 ~9%）</text>
      <text x="250" y="61" font-size="7.6" font-weight="bold" fill="#0028AA" font-family="Microsoft YaHei">零泄露主体</text>
      <rect x="316" y="52" width="136" height="12" rx="3" fill="#0028AA"/>
      <text x="250" y="78" font-size="7.6" font-weight="bold" fill="#001964" font-family="Microsoft YaHei">166 唯一反应 + 233 校准（稳健选型）</text>
    </svg>'''
    add_svg(slide, why_svg, "p02_why_cmp", 0.60, 1.78, 4.72, 0.90, scale=280)

    p_svgs = [
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#0028AA" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M12 3l7 3v5c0 4.5-3 8.2-7 9.5-4-1.3-7-5-7-9.5V6l7-3z"/><path stroke-linecap="round" stroke-linejoin="round" d="M9.5 12l2 2 3.5-3.5"/></svg>',
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#0028AA" stroke-width="2"><polygon points="12,3 20,7.5 20,16.5 12,21 4,16.5 4,7.5" stroke-linejoin="round"/><circle cx="12" cy="12" r="3"/></svg>',
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#0028AA" stroke-width="2"><path stroke-linecap="round" d="M4 19h16M6 19v-4h3v4M11 19v-8h3v8M16 19V7h3v12"/></svg>',
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="#0028AA" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M7 4h10a2 2 0 012 2v12a2 2 0 01-2 2H7a2 2 0 01-2-2V6a2 2 0 012-2z"/><path stroke-linecap="round" d="M9 9h6M9 13h6M9 17h4"/></svg>',
    ]
    principles = [
        ("彻底防泄露", "能力分只来自未见过新题"),
        ("强领域相关", "只收录电解液特征空间"),
        ("难度分层", "A/B/C/D 四带防全员零分"),
        ("总量克制", "题精且有真实文献证据"),
    ]
    pw, pgx, ph, pgy = 2.31, 0.10, 0.41, 0.07
    for idx, (pt, pd) in enumerate(principles):
        col, row = idx % 2, idx // 2
        px = 0.60 + col * (pw + pgx)
        py = 2.74 + row * (ph + pgy)
        add_box(slide, px, py, pw, ph, fill="FFFFFF", line=BLUE, line_w=0.75, radius=0.10)
        add_box(slide, px + 0.07, py + 0.075, 0.26, 0.26, fill=LIGHT, radius=0.14)
        add_svg(slide, p_svgs[idx], f"p02_pr_{idx}", px + 0.105, py + 0.11, 0.19, 0.19)
        add_textbox(slide, px + 0.39, py + 0.03, pw - 0.45, 0.35, [
            [(pt, dict(size=8.1, bold=True, color=BLUE))],
            [(pd, dict(size=7.0, bold=False, color=GREY))],
        ], anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT, line_spacing=1.02)

    # ================= B: 数据构成可视分布图 (x=5.50, w=7.26) =================
    sec_hdr(5.50, 1.48, 7.26, "02", "数据构成 · Tier 1 / Tier 2 / Tier 0", "零泄露主体 165 条目 / 168 金步 / 166 唯一反应")

    # 3 个可视条带：Tier 1 化学覆盖条 / Tier 2 化学覆盖条 / Tier 0 ORD 过滤链路条
    # Row 1: Tier 1 (96步)
    add_box(slide, 5.50, 1.78, 7.26, 0.54, fill=LIGHT2, line=BLUE, line_w=0.75, radius=0.08)
    add_textbox(slide, 5.58, 1.80, 1.88, 0.50, [
        [("Tier 1 专家金标", dict(size=8.6, bold=True, color=BLUE))],
        [("110 条目 · 96 金步 · 95 反应", dict(size=7.0, bold=True, color=NAVY))],
    ], anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT, line_spacing=1.05)
    t1_tag = add_box(slide, 7.48, 1.85, 0.94, 0.40, fill=NAVY, radius=0.10)
    fill_tf(t1_tag.text_frame, [
        [("C/D 带难题", dict(size=7.3, bold=True, color="FFFFFF"))],
        [("顶刊归因盲测", dict(size=6.3, color="D6E8FF"))],
    ], anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER, line_spacing=1.0)

    t1_svg = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 416 44">
      <!-- 96 steps -> width 412: SP=35(150), F=34(146), Multi=19(82), BSi=8(34) -->
      <rect x="2" y="3" width="149" height="17" rx="3" fill="#0028AA"/>
      <text x="76" y="14.5" font-size="7.5" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Microsoft YaHei">S·P 添加剂 35</text>
      <rect x="153" y="3" width="145" height="17" rx="3" fill="#2B56C5"/>
      <text x="225" y="14.5" font-size="7.5" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Microsoft YaHei">氟代醚 34</text>
      <rect x="300" y="3" width="80" height="17" rx="3" fill="#6E8EE0"/>
      <text x="340" y="14.5" font-size="7.2" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Microsoft YaHei">多官能 19</text>
      <rect x="382" y="3" width="32" height="17" rx="3" fill="#A8BDF0"/>
      <text x="398" y="14.5" font-size="6.8" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Arial">B·Si 8</text>
      <text x="2" y="35" font-size="7.3" fill="#595959" font-family="Microsoft YaHei">2024–2026 顶刊手工逐条核验 · 零泄露（另 23 步证据不足挂起）</text>
    </svg>'''
    add_svg(slide, t1_svg, "p02_t1_bar", 8.50, 1.83, 4.16, 0.44, scale=280)

    # Row 2: Tier 2 (72步)
    add_box(slide, 5.50, 2.38, 7.26, 0.54, fill=LIGHT2, line=BORDER, line_w=0.75, radius=0.08)
    add_textbox(slide, 5.58, 2.40, 1.88, 0.50, [
        [("Tier 2 时间外推", dict(size=8.6, bold=True, color=BLUE))],
        [("66 条目 · 72 金步 · 71 反应", dict(size=7.0, bold=True, color=NAVY))],
    ], anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT, line_spacing=1.05)
    t2_tag = add_box(slide, 7.48, 2.45, 0.94, 0.40, fill=BLUE, radius=0.10)
    fill_tf(t2_tag.text_frame, [
        [("B 带主战场", dict(size=7.3, bold=True, color="FFFFFF"))],
        [("判别梯度主力", dict(size=6.3, color="D6E8FF"))],
    ], anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER, line_spacing=1.0)

    t2_svg = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 416 44">
      <!-- 72 steps -> width 412: Add=16(91), Borate=15(86), IL=13(74), Other=28(157) -->
      <rect x="2" y="3" width="90" height="17" rx="3" fill="#0028AA"/>
      <text x="47" y="14.5" font-size="7.3" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Microsoft YaHei">添加剂 16</text>
      <rect x="94" y="3" width="85" height="17" rx="3" fill="#2B56C5"/>
      <text x="136" y="14.5" font-size="7.3" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Microsoft YaHei">硼酸酯 15</text>
      <rect x="181" y="3" width="74" height="17" rx="3" fill="#5D76B8"/>
      <text x="218" y="14.5" font-size="7.2" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Microsoft YaHei">离子液体 13</text>
      <rect x="257" y="3" width="157" height="17" rx="3" fill="#A8BDF0"/>
      <text x="335" y="14.5" font-size="7.1" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">溶剂6·盐5·碳酸酯5·腈1·其他11</text>
      <text x="2" y="35" font-size="7.3" fill="#595959" font-family="Microsoft YaHei">2022+ 开放文献 + 2023+ 专利实施例 · 已知占 2/3、全新 ≤1/3</text>
    </svg>'''
    add_svg(slide, t2_svg, "p02_t2_bar", 8.50, 2.43, 4.16, 0.44, scale=280)

    # Row 3: Tier 0 ORD 校准
    add_box(slide, 5.50, 2.98, 7.26, 0.48, fill="FFFFFF", line=BORDER, line_w=0.7, radius=0.08)
    add_textbox(slide, 5.58, 3.00, 1.88, 0.44, [
        [("Tier 0 ORD 校准", dict(size=8.6, bold=True, color=INK))],
        [("233 条金标 · 1976–2016", dict(size=7.0, color=GREY))],
    ], anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT, line_spacing=1.05)
    t0_tag = add_box(slide, 7.48, 3.04, 0.94, 0.36, fill=LIGHT, line=BORDER, line_w=0.6, radius=0.10)
    fill_tf(t0_tag.text_frame, [
        [("A 带流程校准", dict(size=7.2, bold=True, color=BLUE))],
        [("不测泛化能力", dict(size=6.2, color=GREY))],
    ], anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER, line_spacing=1.0)

    t0_svg = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 416 40">
      <rect x="2" y="4" width="96" height="19" rx="4" fill="#F4F6FA" stroke="#CBD4E6" stroke-width="0.7"/>
      <text x="50" y="16" font-size="7.1" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">过滤 247,337</text>
      <path d="M 99 13.5 L 111 13.5" stroke="#8FA6DC" stroke-width="1.3"/>
      <rect x="112" y="4" width="92" height="19" rx="4" fill="#F4F6FA" stroke="#CBD4E6" stroke-width="0.7"/>
      <text x="158" y="16" font-size="7.1" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">去重 151,251</text>
      <path d="M 205 13.5 L 217 13.5" stroke="#8FA6DC" stroke-width="1.3"/>
      <rect x="218" y="4" width="84" height="19" rx="4" fill="#F1F3FD" stroke="#8FA6DC" stroke-width="0.7"/>
      <text x="260" y="16" font-size="7.1" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">分层抽样 251</text>
      <path d="M 303 13.5 L 315 13.5" stroke="#0028AA" stroke-width="1.3"/>
      <rect x="316" y="4" width="96" height="19" rx="4" fill="#0028AA"/>
      <text x="364" y="16" font-size="7.2" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Microsoft YaHei">硬校验 233 条</text>
      <text x="2" y="34.5" font-size="7.1" fill="#595959" font-family="Microsoft YaHei">在公开训练语料内，专用于 A 带流程校准与 GTAR 大样本参照</text>
    </svg>'''
    add_svg(slide, t0_svg, "p02_t0_pipe", 8.50, 3.02, 4.16, 0.40, scale=280)

    add_textbox(slide, 5.50, 3.50, 7.26, 0.18,
                [[("注：唯一反应题为单步计分去重单位；Tier 1 + Tier 2 合并构成零泄露评测主体（165 条目 / 168 金步 / 166 唯一反应）。",
                   dict(size=7.2, color=GREY))]],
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

    # D1 左上: 四维主指标
    m_card = add_box(slide, 7.58, 4.08, 2.56, 1.12, fill=LIGHT2, line=BORDER, line_w=0.6, radius=0.09)
    fill_tf(m_card.text_frame, [
        [("四维主指标 · 分母 166 题", dict(size=8.3, bold=True, color=BLUE))],
        [("• 单步：", dict(size=7.2, bold=True, color=NAVY)),
         ("Top-k Recall · Exact · Round-trip@k", dict(size=6.8, color=INK))],
        [("• 路线：", dict(size=7.2, bold=True, color=NAVY)),
         ("Solved Rate@k（文献与验证器分列）", dict(size=6.8, color=INK))],
        [("• 验证：", dict(size=7.2, bold=True, color=NAVY)),
         ("GTAR ≥ 95%，A 带接近 100%", dict(size=6.8, color=INK))],
        [("• 平台：", dict(size=7.2, bold=True, color=NAVY)),
         ("加权分 1.0/0.7/0.4/0.1（归因/RL）", dict(size=6.8, color=INK))],
    ], anchor=MSO_ANCHOR.MIDDLE, margins=(0.08, 0.04, 0.07, 0.04),
       align=PP_ALIGN.LEFT, line_spacing=1.12, space_after=2.5)

    # D1 左下: 报告纪律 + A/B/C 理想区分度小柱图
    add_box(slide, 7.58, 5.26, 2.56, 1.06, fill="FFFFFF", line=BLUE, line_w=0.75, radius=0.09)
    add_textbox(slide, 7.66, 5.29, 2.40, 0.19,
                [[("报告纪律与区分度", dict(size=8.2, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    disc_svg = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 240 46">
      <rect x="0" y="0" width="240" height="46" rx="5" fill="#F2F4FD"/>
      <!-- 3 stepped bars for A / B / C bands -->
      <rect x="8" y="8" width="18" height="24" rx="2" fill="#001964"/>
      <rect x="38" y="15" width="18" height="17" rx="2" fill="#0028AA"/>
      <rect x="68" y="23" width="18" height="9" rx="2" fill="#8FA6DC"/>
      <text x="17" y="42" font-size="6.5" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">A 达标</text>
      <text x="47" y="42" font-size="6.5" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">B 梯度</text>
      <text x="77" y="42" font-size="6.5" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">C 余量</text>
      <text x="98" y="16" font-size="7.0" fill="#001964" font-family="Microsoft YaHei">禁只报总平均</text>
      <text x="98" y="28" font-size="7.0" fill="#595959" font-family="Microsoft YaHei">报「类别×难度带」矩阵</text>
      <text x="98" y="40" font-size="7.0" font-weight="bold" fill="#0028AA" font-family="Microsoft YaHei">~50题盲测 Pass/Mod/Fail</text>
    </svg>'''
    add_svg(slide, disc_svg, "p02_disc", 7.66, 5.51, 2.40, 0.48, scale=280)
    add_textbox(slide, 7.66, 6.02, 2.40, 0.24,
                [[("含可解性诊断，定位真短板", dict(size=7.0, color=GREY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)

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

    _finish_slide(prs, prs_in, "02_评测基准.pptx")


# ---------------------------------------------------------------- page 03
def build_03(prs_in=None, page_num=3):
    prs, slide = new_deck(page_num=page_num, prs=prs_in)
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
        ("LLM 底座 · RetroReasoner", "领域后训练底座",
         "Tier 1/2 贪心第 2 路首选（+8.3 / +12.5 pp），独占 13 题次，适合注入领域知识。"),
        ("融合层 · 五模型并集 + 排序", "多源融合排序校准",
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

    _finish_slide(prs, prs_in, "03_模型评估与择优.pptx")


# ---------------------------------------------------------------- page 04
def build_04(prs_in=None, page_num=4):
    prs, slide = new_deck(page_num=page_num, prs=prs_in)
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

    _finish_slide(prs, prs_in, "04_后训练与融合排序.pptx")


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


def build_05(prs_in=None, page_num=5):
    prs, slide = new_deck(page_num=page_num, prs=prs_in)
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

    _finish_slide(prs, prs_in, "05_逆合成Agent.pptx")


# ---------------------------------------------------------------- page 06
def build_06(prs_in=None, page_num=6):
    prs, slide = new_deck(page_num=page_num, prs=prs_in)
    set_title(slide, "二、", "核心工作与成果 – 能力提升")

    BORDER = "CBD4E6"
    GREEN = "008A50"

    # 结论条 (y=1.00..1.38)
    bar = add_box(slide, 0.60, 1.00, 12.16, 0.38, fill=LIGHT, radius=0.14)
    fill_tf(bar.text_frame, [[
        ("两个半月完成从通用 AI 到电解液研发的实战切换：补齐化学信息学工具、用实测选型破局、推进偏好排序落地及后训练 / Agent 设计。",
         dict(size=9.9, bold=True, color=BLUE)),
    ]], margins=(0.16, 0.03, 0.16, 0.03), align=PP_ALIGN.LEFT)

    # 4 张可视化图解：把抽象能力变成直观流程图 / 对比柱图 / 双轨进度图
    svg_chem = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 210 144">
      <rect x="0" y="0" width="210" height="144" rx="8" fill="#F2F4FD" stroke="#CBD4E6" stroke-width="0.9"/>
      <text x="12" y="17" font-size="8.2" font-weight="bold" fill="#0028AA" font-family="Microsoft YaHei">反应数据可信化管线</text>
      <!-- Top source pill -->
      <rect x="14" y="25" width="182" height="20" rx="5" fill="#FFFFFF" stroke="#CBD4E6" stroke-width="0.8"/>
      <text x="105" y="38.5" font-size="8.0" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">文献 / 专利原始反应式（非结构化）</text>
      <path d="M 105 46 L 105 55" stroke="#0028AA" stroke-width="1.5"/>
      <path d="M 101 52 L 105 56 L 109 52" fill="none" stroke="#0028AA" stroke-width="1.4"/>
      <!-- Center RDKit Hex + Tools -->
      <rect x="14" y="57" width="182" height="28" rx="6" fill="#0028AA"/>
      <polygon points="34,63 41,67 41,75 34,79 27,75 27,67" fill="none" stroke="#FFFFFF" stroke-width="1.5"/>
      <text x="118" y="74.5" font-size="7.8" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Arial">SMILES · SMARTS · RDKit · InChIKey</text>
      <path d="M 105 86 L 105 95" stroke="#0028AA" stroke-width="1.5"/>
      <path d="M 101 92 L 105 96 L 109 92" fill="none" stroke="#0028AA" stroke-width="1.4"/>
      <!-- 3 QC checks -->
      <rect x="14" y="97" width="56" height="20" rx="4" fill="#E6F6EE" stroke="#008A50" stroke-width="0.7"/>
      <text x="42" y="110" font-size="7.3" font-weight="bold" fill="#008A50" text-anchor="middle" font-family="Microsoft YaHei">✓ 原子包含</text>
      <rect x="77" y="97" width="56" height="20" rx="4" fill="#E6F6EE" stroke="#008A50" stroke-width="0.7"/>
      <text x="105" y="110" font-size="7.3" font-weight="bold" fill="#008A50" text-anchor="middle" font-family="Microsoft YaHei">✓ 电荷守恒</text>
      <rect x="140" y="97" width="56" height="20" rx="4" fill="#E6F6EE" stroke="#008A50" stroke-width="0.7"/>
      <text x="168" y="110" font-size="7.3" font-weight="bold" fill="#008A50" text-anchor="middle" font-family="Microsoft YaHei">✓ 零泄露</text>
      <text x="105" y="133" font-size="7.8" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">→ 零泄露电解液 Benchmark</text>
    </svg>'''

    svg_bench = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 210 144">
      <rect x="0" y="0" width="210" height="144" rx="8" fill="#F2F4FD" stroke="#CBD4E6" stroke-width="0.9"/>
      <text x="12" y="17" font-size="8.2" font-weight="bold" fill="#0028AA" font-family="Microsoft YaHei">正向验证耗时瓶颈突破</text>
      <!-- Bar card -->
      <rect x="12" y="25" width="186" height="68" rx="6" fill="#FFFFFF" stroke="#CBD4E6" stroke-width="0.8"/>
      <text x="20" y="42" font-size="7.8" fill="#595959" font-family="Arial">FlowER</text>
      <rect x="20" y="47" width="132" height="11" rx="3" fill="#CBD4E6"/>
      <text x="157" y="55.5" font-size="7.5" fill="#595959" font-family="Microsoft YaHei">6–10 分</text>
      <text x="20" y="72" font-size="7.8" font-weight="bold" fill="#0028AA" font-family="Arial">Chemformer</text>
      <rect x="20" y="76" width="10" height="11" rx="3" fill="#0028AA"/>
      <text x="36" y="84.5" font-size="8.0" font-weight="bold" fill="#0028AA" font-family="Microsoft YaHei">~0.8 秒（提速 ~1000×）</text>
      <!-- Bottom 2 assessment chips -->
      <rect x="12" y="101" width="90" height="32" rx="5" fill="#FFFFFF" stroke="#8FA6DC" stroke-width="0.8"/>
      <text x="57" y="114" font-size="7.5" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">防泄露分组评测</text>
      <text x="57" y="126" font-size="6.8" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">不靠公开库背答案</text>
      <rect x="108" y="101" width="90" height="32" rx="5" fill="#0028AA"/>
      <text x="153" y="114" font-size="7.5" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Microsoft YaHei">在线校验可用</text>
      <text x="153" y="126" font-size="6.8" fill="#D6E8FF" text-anchor="middle" font-family="Microsoft YaHei">支撑评测与排序重排</text>
    </svg>'''

    svg_model = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 210 144">
      <rect x="0" y="0" width="210" height="144" rx="8" fill="#F2F4FD" stroke="#CBD4E6" stroke-width="0.9"/>
      <text x="12" y="17" font-size="8.2" font-weight="bold" fill="#0028AA" font-family="Microsoft YaHei">已落地代码 vs 待执行方案（实事求是）</text>
      <!-- Track 1: Implemented Ranking -->
      <rect x="12" y="26" width="186" height="50" rx="6" fill="#FFFFFF" stroke="#008A50" stroke-width="0.9"/>
      <rect x="18" y="32" width="52" height="14" rx="4" fill="#008A50"/>
      <text x="44" y="42" font-size="7.0" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Microsoft YaHei">已实现 L1–3</text>
      <text x="76" y="42" font-size="7.8" font-weight="bold" fill="#001964" font-family="Microsoft YaHei">多源融合排序模型</text>
      <rect x="18" y="52" width="52" height="16" rx="3" fill="#F1F3FD"/>
      <text x="44" y="63" font-size="6.9" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">赞/踩反馈</text>
      <path d="M 72 60 L 82 60" stroke="#0028AA" stroke-width="1.3"/>
      <rect x="84" y="52" width="54" height="16" rx="3" fill="#F1F3FD"/>
      <text x="111" y="63" font-size="6.9" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">Pairwise+掩码</text>
      <path d="M 140 60 L 150 60" stroke="#0028AA" stroke-width="1.3"/>
      <rect x="152" y="52" width="40" height="16" rx="3" fill="#0028AA"/>
      <text x="172" y="63" font-size="6.9" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Microsoft YaHei">已接入</text>
      <!-- Track 2: Planned Post-training -->
      <rect x="12" y="84" width="186" height="50" rx="6" fill="#FFFFFF" stroke="#8FA6DC" stroke-width="0.9"/>
      <rect x="18" y="90" width="52" height="14" rx="4" fill="#F1F3FD" stroke="#0028AA" stroke-width="0.7"/>
      <text x="44" y="100" font-size="7.0" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">方案·待执行</text>
      <text x="76" y="100" font-size="7.8" font-weight="bold" fill="#001964" font-family="Microsoft YaHei">RetroReasoner 后训练</text>
      <rect x="18" y="110" width="52" height="16" rx="3" fill="#F4F6FA"/>
      <text x="44" y="121" font-size="6.9" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">小样本集</text>
      <path d="M 72 118 L 82 118" stroke="#5D76B8" stroke-width="1.3"/>
      <rect x="84" y="110" width="54" height="16" rx="3" fill="#F4F6FA"/>
      <text x="111" y="121" font-size="6.9" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">回放+A/B/C</text>
      <path d="M 140 118 L 150 118" stroke="#5D76B8" stroke-width="1.3"/>
      <rect x="152" y="110" width="40" height="16" rx="3" fill="#F4F6FA"/>
      <text x="172" y="121" font-size="6.9" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">红线停训</text>
    </svg>'''

    svg_collab = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 210 144">
      <rect x="0" y="0" width="210" height="144" rx="8" fill="#F2F4FD" stroke="#CBD4E6" stroke-width="0.9"/>
      <text x="12" y="17" font-size="8.2" font-weight="bold" fill="#0028AA" font-family="Microsoft YaHei">前沿论文转化为工程协同</text>
      <!-- Left input: Papers -->
      <rect x="12" y="34" width="66" height="44" rx="6" fill="#001964"/>
      <text x="45" y="52" font-size="7.6" font-weight="bold" fill="#FFFFFF" text-anchor="middle" font-family="Microsoft YaHei">推理时扩展</text>
      <text x="45" y="65" font-size="7.0" fill="#D6E8FF" text-anchor="middle" font-family="Microsoft YaHei">39 页精读 PDF</text>
      <!-- Fork arrows -->
      <path d="M 78 56 C 92 56, 92 42, 108 42" fill="none" stroke="#0028AA" stroke-width="1.5"/>
      <path d="M 78 56 C 92 56, 92 78, 108 78" fill="none" stroke="#0028AA" stroke-width="1.5"/>
      <!-- Right Branch 1 -->
      <rect x="108" y="28" width="90" height="30" rx="5" fill="#FFFFFF" stroke="#0028AA" stroke-width="0.8"/>
      <text x="153" y="41" font-size="7.5" font-weight="bold" fill="#0028AA" text-anchor="middle" font-family="Microsoft YaHei">Agent 自主规划</text>
      <text x="153" y="52" font-size="6.7" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">多候选 + 过程验证</text>
      <!-- Right Branch 2 -->
      <rect x="108" y="64" width="90" height="30" rx="5" fill="#FFFFFF" stroke="#8FA6DC" stroke-width="0.8"/>
      <text x="153" y="77" font-size="7.5" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">团队接口对齐</text>
      <text x="153" y="88" font-size="6.7" fill="#595959" text-anchor="middle" font-family="Microsoft YaHei">评测口径 + 排序接入</text>
      <!-- Bottom workflow ribbon -->
      <rect x="12" y="104" width="186" height="28" rx="5" fill="#E6ECFA" stroke="#8FA6DC" stroke-width="0.7"/>
      <text x="105" y="121" font-size="7.4" font-weight="bold" fill="#001964" text-anchor="middle" font-family="Microsoft YaHei">召回 → 去重 → 正验 → 排序 → Agent 探索</text>
    </svg>'''

    cards = [
        ("01", "化学信息学方法应用", "从 AI 背景切入电解液领域", svg_chem, "p06_v_chem", [
            ("面对痛点", "需把非结构化文献与专利反应转为可校验评测集"),
            ("实际掌握", "应用 SMILES、SMARTS、RDKit 与 InChIKey"),
            ("对应落地", "构建零泄露电解液 Benchmark 与自动校验脚本"),
        ]),
        ("02", "基准评测与组件选型", "用对比实验定位并解决瓶颈", svg_bench, "p06_v_bench", [
            ("面对痛点", "公开库易测成记忆背答案；FlowER 验证耗时长"),
            ("实际掌握", "建立防泄露分带评估意识，能定位并替换瓶颈组件"),
            ("对应落地", "择优引入主力；Chemformer 替换后在线校验可用"),
        ]),
        ("03", "建模落地与实验设计", "务实区分已实现与待执行", svg_model, "p06_v_model", [
            ("面对痛点", "缺多源融合重排逻辑；小样本微调易过拟合遗忘"),
            ("实际掌握", "能将反馈落成 Pairwise+掩码代码及带红线训练设计"),
            ("对应落地", "完成排序 L1–3 实现；输出后训练完整方案"),
        ]),
        ("04", "前沿追踪与团队协同", "论文思路转化与平台接口对齐", svg_collab, "p06_v_collab", [
            ("面对痛点", "需探索多轮规划形态，并配合团队现有工作流推进"),
            ("实际掌握", "提炼推理扩展采样/验证思路，熟悉团队评估规范"),
            ("对应落地", "完成 39 页论文分享与 Agent 方案；对齐排序接入"),
        ]),
    ]

    cw, gap_x = 5.94, 0.28
    ch, gap_y = 2.32, 0.20
    for idx, (num, title, sub, svg_code, svg_name, pts) in enumerate(cards):
        col, row = idx % 2, idx // 2
        cx = 0.60 + col * (cw + gap_x)
        cy = 1.50 + row * (ch + gap_y)

        # 外卡片 (h=2.32 -> radius=0.05)
        add_box(slide, cx, cy, cw, ch, fill="FFFFFF", line=BORDER, line_w=0.8, radius=0.05)
        # 顶栏标题
        add_box(slide, cx + 0.06, cy + 0.06, cw - 0.12, 0.36, fill=LIGHT, radius=0.07)
        nb = add_box(slide, cx + 0.14, cy + 0.12, 0.32, 0.24, fill=BLUE, radius=0.16)
        fill_tf(nb.text_frame, [[(num, dict(size=8.2, bold=True, color="FFFFFF"))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
        add_textbox(slide, cx + 0.52, cy + 0.08, 2.70, 0.32,
                    [[(title, dict(size=10.2, bold=True, color=NAVY))]],
                    anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
        add_textbox(slide, cx + 3.20, cy + 0.08, cw - 3.34, 0.32,
                    [[(sub, dict(size=7.9, color=GREY))]],
                    anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

        # 左侧可视化图表 SVG (w=2.48, h=1.70)
        add_svg(slide, svg_code, svg_name, cx + 0.14, cy + 0.50, 2.48, 1.70, scale=280)

        # 右侧 3 条简明要点 (x=cx+2.74, w=3.06)
        for pi, (pk, pv) in enumerate(pts):
            py = cy + 0.52 + pi * 0.57
            tag_bg = LIGHT if pi < 2 else BLUE
            tag_fg = BLUE if pi < 2 else "FFFFFF"
            tb = add_box(slide, cx + 2.74, py + 0.02, 0.72, 0.22, fill=tag_bg, radius=0.14)
            fill_tf(tb.text_frame, [[(pk, dict(size=7.2, bold=True, color=tag_fg))]],
                    margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
            add_textbox(slide, cx + 2.74, py + 0.25, 3.06, 0.29,
                        [[(pv, dict(size=8.2, bold=(pi == 2), color=NAVY if pi == 2 else INK))]],
                        anchor=MSO_ANCHOR.TOP, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT, line_spacing=1.08)

    _finish_slide(prs, prs_in, "06_能力提升.pptx")


# ---------------------------------------------------------------- page 07
def build_07(prs_in=None, page_num=7):
    prs, slide = new_deck(page_num=page_num, prs=prs_in)
    set_title(slide, "二、", "核心工作与成果 – 知识沉淀、技术输出")

    BORDER = "CBD4E6"
    GREEN = "008A50"
    QA = ROOT / "_qa"

    # 结论条 (y=1.02..1.42)
    bar = add_box(slide, 0.60, 1.02, 12.16, 0.40, fill=LIGHT, radius=0.14)
    fill_tf(bar.text_frame, [[
        ("重点沉淀四类可复用资产：Agent 架构论文分享、电解液 Benchmark 体系、RetroReasoner 后训练方案与排序模型偏好学习实现。",
         dict(size=10.3, bold=True, color=BLUE)),
    ]], margins=(0.16, 0.03, 0.16, 0.03), align=PP_ALIGN.LEFT)

    # 左侧：极简水平条列（无盒框堆砌，大编号 + 标题状态 + 一段说明 + 细底分割线）
    items = [
        ("01", "论文分享", "组会分享 · 39 页 PDF", (BLUE, "FFFFFF", None),
         "《Agent 架构论文分享》（39 页 PDF）：系统精读 Repeated Sampling、Compute-Optimal 与 Archon 三篇论文，梳理测试时计算扩展方法。"),
        ("02", "电解液 Benchmark", "已完成 · 可回归复用", (GREEN, "FFFFFF", None),
         "零泄露数据集（Tier 1 金标 + Tier 2 外推共 166 唯一反应 + Tier 0 校准 233 条）、benchmark_browser.html 阅读器、自动化评测脚本与配套报告。"),
        ("03", "RetroReasoner 领域后训练", "方案完成 · 待执行", ("FFFFFF", BLUE, BLUE),
         "沉淀《RetroReasoner 后训练方案》，完整设计小样本推理轨迹、Loss Mask、SMARTS 扩充、通用回放与 A–C 对照及淘汰红线，可随时启动实验。"),
        ("04", "排序模型偏好学习", "已实现 Level 1–3", (GREEN, "FFFFFF", None),
         "沉淀《逆合成排序模型方案》（线性打分、Pairwise 退火损失、原因标签梯度掩码），已完成 Level 1–3 代码实现并支撑文献置顶与偏好校准。"),
    ]

    lx, lw = 0.60, 7.66
    for idx, (num, title, st_txt, (st_bg, st_fg, st_ln), desc) in enumerate(items):
        ry = 1.66 + idx * 1.12
        # 左侧数字徽章
        nb = add_box(slide, lx, ry + 0.04, 0.46, 0.46, fill=LIGHT, line=BORDER, line_w=0.6, radius=0.14)
        fill_tf(nb.text_frame, [[(num, dict(size=12.0, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
        # 标题 + 右对齐状态胶囊
        add_textbox(slide, lx + 0.60, ry + 0.02, 4.60, 0.28,
                    [[(title, dict(size=11.0, bold=True, color=NAVY))]],
                    anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
        sb = add_box(slide, lx + lw - 1.72, ry + 0.04, 1.72, 0.24, fill=st_bg,
                     line=st_ln, line_w=0.7 if st_ln else 0, radius=0.18)
        fill_tf(sb.text_frame, [[(st_txt, dict(size=7.6, bold=True, color=st_fg))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
        # 说明正文
        add_textbox(slide, lx + 0.60, ry + 0.32, lw - 0.62, 0.62,
                    [[(desc, dict(size=8.8, color=INK))]],
                    anchor=MSO_ANCHOR.TOP, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT, line_spacing=1.18)
        # 底部分割线（前 3 项）
        if idx < 3:
            add_box(slide, lx + 0.60, ry + 0.99, lw - 0.60, 0.012, fill=RULE,
                    shape=MSO_SHAPE.RECTANGLE, radius=None)

    # 右侧：交付物实景展示栏 (x=8.56, w=4.20, y=1.66..6.04)
    rx, rw = 8.56, 4.20
    add_box(slide, rx, 1.66, rw, 4.38, fill=LIGHT2, line=BORDER, line_w=0.7, radius=0.10)
    add_textbox(slide, rx + 0.20, 1.80, rw - 0.40, 0.26, [
        [("代表性输出预览", dict(size=10.2, bold=True, color=BLUE))],
    ], margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, rx + 0.20, 1.82, rw - 0.40, 0.22, [
        [("分享 · 数据 · 方案", dict(size=8.0, color=GREY))],
    ], margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

    # 右侧：错开的三层纸张叠放预览 (p23 Archon -> p4 LLM Monkeys -> p1 封面)
    stack = [
        ("agent_pdf_p23.png", rx + 0.94, 2.08, BORDER, 0.75),
        ("agent_pdf_p4.png", rx + 0.56, 2.40, BORDER, 0.80),
        ("agent_pdf_p1.png", rx + 0.18, 2.72, BLUE, 0.95),
    ]
    pw, ph = 2.94, 1.65
    for fname, sx, sy, sline, slw in stack:
        fpath = QA / fname
        if fpath.exists():
            # 轻量纸张边缘投影层
            add_box(slide, sx + 0.04, sy + 0.04, pw, ph, fill="DCE3F2", shape=MSO_SHAPE.RECTANGLE, radius=None)
            add_box(slide, sx, sy, pw, ph, fill="FFFFFF", line=sline, line_w=slw,
                    shape=MSO_SHAPE.RECTANGLE, radius=None)
            slide.shapes.add_picture(str(fpath), Inches(sx + 0.03), Inches(sy + 0.03), width=Inches(pw - 0.06))

    add_textbox(slide, rx + 0.20, 4.44, rw - 0.40, 0.20,
                [[("《Agent 架构论文分享》（共 39 页 PDF）", dict(size=7.8, color=GREY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)

    # 底部 3 条精简资产概览条
    summary_pills = [
        ("1 篇", "测试时计算扩展论文精读 PDF（39 页）"),
        ("1 套", "零泄露电解液基准数据集与回归流水线"),
        ("2 份", "模型方案文档（后训练待执行 · 排序 L1–3）"),
    ]
    for si, (knum, kdesc) in enumerate(summary_pills):
        sy = 4.72 + si * 0.40
        add_box(slide, rx + 0.22, sy, rw - 0.44, 0.33, fill="FFFFFF", line=BORDER, line_w=0.5, radius=0.08)
        kb = add_box(slide, rx + 0.29, sy + 0.045, 0.62, 0.24, fill=LIGHT, radius=0.14)
        fill_tf(kb.text_frame, [[(knum, dict(size=7.8, bold=True, color=BLUE))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
        add_textbox(slide, rx + 0.98, sy + 0.015, rw - 1.26, 0.30,
                    [[(kdesc, dict(size=8.0, color=NAVY))]],
                    anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)

    _finish_slide(prs, prs_in, "07_知识沉淀与技术输出.pptx")


# ---------------------------------------------------------------- page 08 (可编辑填空框架)
def build_08(prs_in=None, page_num=8):
    prs, slide = new_deck(page_num=page_num, prs=prs_in)
    set_title(slide, "三、", "问题 & 不足与复盘")

    BORDER = "CBD4E6"

    # 结论条（可编辑占位）
    bar = add_box(slide, 0.60, 1.02, 12.16, 0.42, fill=LIGHT, radius=0.14)
    fill_tf(bar.text_frame, [[
        ("[一句话总结：基于 OKR 达成情况的总体复盘与核心改进方向]",
         dict(size=10.3, bold=True, color=BLUE)),
    ]], margins=(0.16, 0.03, 0.16, 0.03), align=PP_ALIGN.LEFT)

    # 左右两栏极简框：每栏只放 1 个大文本框，方便在 PPT 中直接增删文字
    cols = [
        (0.60, "01", "未达成情况 & 问题根因", BLUE, LIGHT2, [
            [("问题 1｜[待填标题：例如 部分训练实验尚未启动 / 周期偏差]", dict(size=10.5, bold=True, color=NAVY))],
            [("•  实际差异：[待填：原定目标 vs 当前进度，影响范围]", dict(size=9.5, color=INK))],
            [("•  根因分析：[待填：时间排期 / 上游数据依赖 / 优先级切换]", dict(size=9.5, color=GREY))],
            [("", dict(size=6.0))],
            [("问题 2｜[待填标题：例如 领域机理直觉或工程深度不足]", dict(size=10.5, bold=True, color=NAVY))],
            [("•  实际差异：[待填：暴露出的短板或返工环节]", dict(size=9.5, color=INK))],
            [("•  根因分析：[待填：化学反应经验 / 跨端对齐节奏等]", dict(size=9.5, color=GREY))],
            [("", dict(size=6.0))],
            [("问题 3｜[按需保留或直接整段删除]", dict(size=10.5, bold=True, color=NAVY))],
            [("•  表现与根因：[待填]", dict(size=9.5, color=GREY))],
        ]),
        (6.84, "02", "改进措施 & 后续行动", BLUE, "FFFFFF", [
            [("改进 1｜[对应问题 1 的具体行动与完成节点]", dict(size=10.5, bold=True, color=NAVY))],
            [("•  具体动作：[待填：如何落地、排期到几月]", dict(size=9.5, color=INK))],
            [("•  验收标准：[待填：以什么指标或交付物作为关闭标志]", dict(size=9.5, color=BLUE))],
            [("", dict(size=6.0))],
            [("改进 2｜[对应问题 2 的具体行动与方法调整]", dict(size=10.5, bold=True, color=NAVY))],
            [("•  具体动作：[待填：工作习惯 / 领域知识补齐方式]", dict(size=9.5, color=INK))],
            [("•  验收标准：[待填：可衡量的改进结果]", dict(size=9.5, color=BLUE))],
            [("", dict(size=6.0))],
            [("改进 3｜[按需保留或直接整段删除]", dict(size=10.5, bold=True, color=NAVY))],
            [("•  动作与标志：[待填]", dict(size=9.5, color=GREY))],
        ]),
    ]

    for cx, num, title, hdr_col, card_bg, paras in cols:
        cw, ch = 5.92, 4.46
        add_box(slide, cx, 1.62, cw, ch, fill=card_bg, line=BORDER, line_w=0.8, radius=0.025)
        add_box(slide, cx + 0.08, 1.69, cw - 0.16, 0.44, fill=LIGHT, radius=0.08)
        nb = add_box(slide, cx + 0.16, 1.77, 0.36, 0.28, fill=hdr_col, radius=0.16)
        fill_tf(nb.text_frame, [[(num, dict(size=8.8, bold=True, color="FFFFFF"))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
        add_textbox(slide, cx + 0.60, 1.71, cw - 0.76, 0.40,
                    [[(title, dict(size=11.0, bold=True, color=NAVY))]],
                    anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
        add_textbox(slide, cx + 0.24, 2.26, cw - 0.48, ch - 0.80, paras,
                    anchor=MSO_ANCHOR.TOP, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT,
                    line_spacing=1.22, space_after=4)

    _finish_slide(prs, prs_in, "08_问题与不足复盘.pptx")


# ---------------------------------------------------------------- page 09 (可编辑填空框架)
def build_09(prs_in=None, page_num=9):
    prs, slide = new_deck(page_num=page_num, prs=prs_in)
    set_title(slide, "四、", "2027 年度工作规划")

    BORDER = "CBD4E6"

    # 结论条（可编辑占位）
    bar = add_box(slide, 0.60, 1.02, 12.16, 0.42, fill=LIGHT, radius=0.14)
    fill_tf(bar.text_frame, [[
        ("[一句话总目标：2027 年度围绕逆合成工作流上线迭代与个人技术深化的核心主线]",
         dict(size=10.3, bold=True, color=BLUE)),
    ]], margins=(0.16, 0.03, 0.16, 0.03), align=PP_ALIGN.LEFT)

    # 左宽栏（业务目标 62%）：1 个大文本框承载模板要求的 4 个维度（做什么 / 怎么实现 / 难度 / 成功率）
    lx, lw, ch = 0.60, 7.56, 4.46
    add_box(slide, lx, 1.62, lw, ch, fill="FFFFFF", line=BORDER, line_w=0.8, radius=0.025)
    add_box(slide, lx + 0.08, 1.69, lw - 0.16, 0.44, fill=LIGHT, radius=0.08)
    nb1 = add_box(slide, lx + 0.16, 1.77, 0.36, 0.28, fill=BLUE, radius=0.16)
    fill_tf(nb1.text_frame, [[("01", dict(size=8.8, bold=True, color="FFFFFF"))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
    add_textbox(slide, lx + 0.60, 1.71, 4.60, 0.40,
                [[("业务目标（偏短期输出）", dict(size=11.0, bold=True, color=NAVY))]],
                anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, lx + 4.80, 1.73, 2.58, 0.36,
                [[("做什么 · 怎么实现 · 难度 · 成功率", dict(size=8.2, color=GREY))]],
                anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

    biz_paras = [
        [("目标 1｜[待填重点项目，如：RetroReasoner 后训练与融合排序上线]", dict(size=10.5, bold=True, color=BLUE))],
        [("•  做什么 & 怎么实现：[待填：具体任务拆分、阶段节点与技术路线]", dict(size=9.4, color=INK))],
        [("•  预期难度 & 成功概率：[待填：中/高 · 约 XX% · 主要风险点与对策]", dict(size=9.4, color=GREY))],
        [("", dict(size=5.0))],
        [("目标 2｜[待填重点项目，如：逆合成 Agent / 分子生成深化探索]", dict(size=10.5, bold=True, color=BLUE))],
        [("•  做什么 & 怎么实现：[待填：原型验证、评测基准闭环或新方向推进]", dict(size=9.4, color=INK))],
        [("•  预期难度 & 成功概率：[待填：中/高 · 约 XX% · 关键前置条件]", dict(size=9.4, color=GREY))],
        [("", dict(size=5.0))],
        [("目标 3｜[待填常态工作，如：Benchmark 扩充与线上回归机制，或按需删除]", dict(size=10.5, bold=True, color=BLUE))],
        [("•  做什么 & 预期成效：[待填]", dict(size=9.4, color=GREY))],
    ]
    add_textbox(slide, lx + 0.24, 2.24, lw - 0.48, ch - 0.76, biz_paras,
                anchor=MSO_ANCHOR.TOP, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT,
                line_spacing=1.20, space_after=3.5)

    # 右窄栏（个人能力提升 38%）：1 个大文本框
    rx, rw = 8.40, 4.36
    add_box(slide, rx, 1.62, rw, ch, fill=LIGHT2, line=BORDER, line_w=0.8, radius=0.025)
    add_box(slide, rx + 0.08, 1.69, rw - 0.16, 0.44, fill=LIGHT, radius=0.08)
    nb2 = add_box(slide, rx + 0.16, 1.77, 0.36, 0.28, fill=NAVY, radius=0.16)
    fill_tf(nb2.text_frame, [[("02", dict(size=8.8, bold=True, color="FFFFFF"))]],
            margins=(0, 0, 0, 0), align=PP_ALIGN.CENTER)
    add_textbox(slide, rx + 0.60, 1.71, rw - 0.76, 0.40,
                [[("能力提升（偏长期发展）", dict(size=11.0, bold=True, color=NAVY))]],
                anchor=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)

    cap_paras = [
        [("方向 1｜[待填，如：领域知识深化]", dict(size=10.3, bold=True, color=NAVY))],
        [("•  提升动作：[待填：电解液机理、实验可行性判断积累]", dict(size=9.3, color=INK))],
        [("", dict(size=6.0))],
        [("方向 2｜[待填，如：模型与 Agent 工程]", dict(size=10.3, bold=True, color=NAVY))],
        [("•  提升动作：[待填：后训练 / RL 与复杂系统工程落地]", dict(size=9.3, color=INK))],
        [("", dict(size=6.0))],
        [("方向 3｜[待填，如：方法沉淀与影响力]", dict(size=10.3, bold=True, color=NAVY))],
        [("•  提升动作：[待填：高质量报告、复用组件或专利产出]", dict(size=9.3, color=INK))],
    ]
    add_textbox(slide, rx + 0.24, 2.24, rw - 0.48, ch - 0.76, cap_paras,
                anchor=MSO_ANCHOR.TOP, margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT,
                line_spacing=1.22, space_after=4)

    _finish_slide(prs, prs_in, "09_2027年工作规划.pptx")


def build_00(prs_in=None, page_num=4):
    """一、试用期目标（对照《员工试用期目标设定表格》，轻样式表格 + 真实完成度分色标记）"""
    prs, slide = new_deck(page_num=page_num, prs=prs_in)
    set_title(slide, "一、", "试用期目标")

    BORDER = "CBD4E6"
    GREEN = "008A50"
    GREEN_INK = "0E6240"

    # 顶栏信息 + 状态图例 (y=0.74..0.98)
    add_textbox(slide, 0.60, 0.75, 6.80, 0.22,
                [[("考核周期：2026.10.6 – 2027.4.6   ｜   岗位：高级 AI 工程师（HKRI-AI）",
                   dict(size=8.4, color=GREY))]],
                margins=(0, 0, 0, 0), align=PP_ALIGN.LEFT)
    add_textbox(slide, 7.40, 0.75, 5.36, 0.22, [[
        ("● 已完成/已落地   ", dict(size=8.2, bold=True, color=GREEN)),
        ("● 进行中/已出方案   ", dict(size=8.2, bold=True, color=BLUE)),
        ("○ 后续展开/暂不考虑", dict(size=8.2, color=GREY)),
    ]], margins=(0, 0, 0, 0), align=PP_ALIGN.RIGHT)

    headers = ["工作模块", "KPI 结果考核 / 应知项", "重点工作考核（履责承诺）/ 应会项"]
    col_widths = [1.58, 4.90, 5.68]
    row_heights = [0.34, 2.18, 0.86, 0.82]

    # 创建基础表格后进行精细分段落与边框/填充样式设定
    gf = slide.shapes.add_table(4, 3, Inches(0.60), Inches(1.02),
                                Inches(sum(col_widths)), Inches(sum(row_heights)))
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

    # 表头
    for j, htxt in enumerate(headers):
        cell = tbl.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor.from_string(LIGHT)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left, cell.margin_right = Inches(0.08), Inches(0.06)
        fill_tf(cell.text_frame, [[(htxt, dict(size=8.9, bold=True, color=BLUE))]],
                margins=(0.08, 0.02, 0.06, 0.02), align=PP_ALIGN.LEFT)
        _set_cell_border(cell, "T", BORDER, 0.75)
        _set_cell_border(cell, "B", BLUE, 1.50)
        _set_cell_border(cell, "L", BORDER if j == 0 else RULE, 0.75 if j == 0 else 0.50)
        _set_cell_border(cell, "R", BORDER if j == 2 else RULE, 0.75 if j == 2 else 0.50)

    # 表体结构化内容（用列表段落支持同一单元格内按条分色）
    body_data = [
        # Row 1: 逆合成核心模块
        (
            [
                [("1. 电解液逆合成\n平台、评测基准与\n文献工作流", dict(size=8.6, bold=True, color=NAVY))],
                [("主线已落地", dict(size=7.4, bold=True, color=GREEN))],
            ],
            [
                [("[已完成] ", dict(size=7.9, bold=True, color=GREEN)),
                 ("逆合成平台与规划：掌握 AiZynthFinder / RetroChimera / RetroReasoner 等模型原理与优缺点；理解多维评估排序（融合、化学合理性、正反应验证、可合成性初筛）与 Agent 闭环协同逻辑。",
                  dict(size=7.9, color=GREEN_INK))],
                [("[已完成] ", dict(size=7.9, bold=True, color=GREEN)),
                 ("评测基准与评估：熟悉期刊/专利/工业反应 SMILES 规范与条件字段，掌握基准清洗质检标准、Top-K 命中与回环准确率等多维评估及微调策略方法论。",
                  dict(size=7.9, color=GREEN_INK))],
                [("[暂不考虑] ", dict(size=7.9, bold=True, color=GREY)),
                 ("文献工作流：面向实验步骤及后处理工艺（淬灭/萃取/干燥/蒸馏/纯化）的文献 RAG 设计方法。",
                  dict(size=7.9, color=GREY))],
            ],
            [
                [("[已完成] ", dict(size=7.9, bold=True, color=GREEN)),
                 ("① 评估择优引入 RetroChimera 主力，完成正反应 Chemformer 替换（提速 ~1000×）；",
                  dict(size=7.9, color=GREEN_INK)),
                 ("[方案完成] ", dict(size=7.9, bold=True, color=BLUE)),
                 ("RetroReasoner 领域后训练方案（SFT/RL）已设计，待执行。", dict(size=7.9, color=NAVY))],
                [("[已完成] ", dict(size=7.9, bold=True, color=GREEN)),
                 ("② 开发融合排序引擎（来源 θ + 路线特征 φ + 原因掩码），已完成 Level 1–3 代码实现并支撑文献置顶与偏好校准。",
                  dict(size=7.9, color=GREEN_INK))],
                [("[进行中] ", dict(size=7.9, bold=True, color=BLUE)),
                 ("③ 设计并落地基于大语言模型的逆合成 Agent 方案：集成多逆合成模型、正反应验证工具及文献检索接口，实现合成路径自主规划、工具动态调用与迭代修正，推进端到端智能逆合成推理闭环（已完成架构设计与论文依据梳理）。",
                  dict(size=7.9, color=NAVY))],
                [("[已完成] ", dict(size=7.9, bold=True, color=GREEN)),
                 ("基准评测：建成零泄露数据集（Tier 1+2 166 唯一反应 + Tier 0 233 条）、benchmark_browser 阅读器与自动化回归流水线。",
                  dict(size=7.9, color=GREEN_INK))],
                [("[未展开] ", dict(size=7.9, bold=True, color=GREY)),
                 ("文献工作流：文献 Agentic RAG 实验合成与后处理推荐工作流。", dict(size=7.9, color=GREY))],
            ],
        ),
        # Row 2: 分子生成
        (
            [
                [("2. 电解液分子\n生成与多目标优化", dict(size=8.6, bold=True, color=NAVY))],
                [("调研已开展", dict(size=7.4, bold=True, color=BLUE))],
            ],
            [
                [("[已掌握] ", dict(size=7.9, bold=True, color=GREEN)),
                 ("掌握生成式表征（SMILES、SAFE）及 MolLEO 等主流生成优化范式核心机制；",
                  dict(size=7.9, color=GREEN_INK)),
                 ("专有模型与 LLM 的领域微调（SFT/LoRA）及强化学习（GRPO/DPO）路线待深化实践。",
                  dict(size=7.9, color=INK))],
            ],
            [
                [("[已调研对比] ", dict(size=7.9, bold=True, color=GREEN)),
                 ("完成代表分子生成模型（MOLLEO / C-MORAL）调研与对比测试；",
                  dict(size=7.9, color=GREEN_INK)),
                 ("[待展开] ", dict(size=7.9, bold=True, color=GREY)),
                 ("面向电解液溶剂与添加剂的 SFT/RL 微调实验及协同分子筛选留待后续。", dict(size=7.9, color=GREY))],
            ],
        ),
        # Row 3: 其他辅助工作
        (
            [
                [("3. 其他辅助工作", dict(size=8.6, bold=True, color=NAVY))],
                [("常态化推进", dict(size=7.4, bold=True, color=GREEN))],
            ],
            [
                [("[已完成] ", dict(size=7.9, bold=True, color=GREEN)),
                 ("持续跟进大模型推理时扩展与 Agent 最新架构，完成 2 次组会分享（含 39 页论文精读 PDF）。",
                  dict(size=7.9, color=GREEN_INK))],
                [("[进行中] ", dict(size=7.9, bold=True, color=BLUE)),
                 ("理解化学实验痛点，沉淀将实验需求转化为 AI 算法与工程方案的跨学科协作经验。",
                  dict(size=7.9, color=INK))],
            ],
            [
                [("[已完成] ", dict(size=7.9, bold=True, color=GREEN)),
                 ("为团队评测基准、自动化回归、排序模型实现及选型项目提供开发支撑；",
                  dict(size=7.9, color=GREEN_INK)),
                 ("[进行中] ", dict(size=7.9, bold=True, color=BLUE)),
                 ("常态化对接化学实验部门痛点与干湿闭环需求。", dict(size=7.9, color=INK))],
            ],
        ),
    ]

    for r_idx, row_cols in enumerate(body_data, start=1):
        row_bg = "FFFFFF" if r_idx % 2 == 1 else "F8FAFF"
        for c_idx, paras in enumerate(row_cols):
            cell = tbl.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(LIGHT if c_idx == 0 else row_bg)
            fill_tf(cell.text_frame, paras, anchor=MSO_ANCHOR.TOP,
                    margins=(0.08, 0.07, 0.07, 0.06), align=PP_ALIGN.LEFT,
                    line_spacing=1.08, space_after=2.5)
            _set_cell_border(cell, "T", RULE, 0.60)
            _set_cell_border(cell, "B", BORDER if r_idx == 3 else RULE, 0.85 if r_idx == 3 else 0.60)
            _set_cell_border(cell, "L", BORDER if c_idx == 0 else RULE, 0.75 if c_idx == 0 else 0.50)
            _set_cell_border(cell, "R", BORDER if c_idx == 2 else RULE, 0.75 if c_idx == 2 else 0.50)

    _finish_slide(prs, prs_in, "00_试用期目标.pptx")


def build_all():
    """合订版：模板封面/个人背景/目录 + 00 试用期目标 + 01–09 页 + 模板结束页（共 14 页）"""
    prs = Presentation(str(TEMPLATE))
    sldIdLst = prs.slides._sldIdLst
    all_ids = list(sldIdLst)

    # 填入第 2 页「关键职责」（版本 A）
    resp_lines = [
        ("1、", "负责电解液逆合成多模型评估择优、正向验证选型及融合排序引擎研发；"),
        ("2、", "构建零泄露电解液逆合成评测基准与回归流水线，制定领域后训练方案；"),
        ("3、", "探索自主规划逆合成 Agent 与分子生成方向，协同团队推进平台落地。"),
    ]
    for sh in prs.slides[1].shapes:
        if sh.has_text_frame and "1、" in sh.text:
            sh.height = Inches(2.25)
            fill_tf(sh.text_frame, [
                [(prefix, dict(size=13.5, bold=True, color=INK)),
                 (body, dict(size=13.5, bold=False, color=INK))]
                for prefix, body in resp_lines
            ], anchor=MSO_ANCHOR.TOP, margins=(0.05, 0.04, 0.05, 0.04),
               align=PP_ALIGN.LEFT, line_spacing=1.22, space_after=8)
            break

    # 先追加 00–09 页（避免与模板 slide10.xml 命名冲突），再删模板 3..8 占位页
    builders = [
        build_00, build_01, build_02, build_03, build_04,
        build_05, build_06, build_07, build_08, build_09,
    ]
    for idx, fn in enumerate(builders):
        fn(prs_in=prs, page_num=4 + idx)

    for sldId in all_ids[3:9]:
        rId = sldId.get(qn("r:id"))
        prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)
    end_sldId = all_ids[9]
    sldIdLst.remove(end_sldId)
    sldIdLst.append(end_sldId)

    out = ROOT / "2026年HKRI-AI年终述职_GenAI组_张昊明_合订版.pptx"
    prs.save(str(out))
    print("saved", out, f"({len(prs.slides)} slides)")


if __name__ == "__main__":
    which = sys.argv[1:] or ["01"]
    for w in which:
        globals()[f"build_{w}"]()
