# -*- coding: utf-8 -*-
"""工单智派 SmartDispatch · 课题开题介绍 PPT 生成器
用 python-pptx 生成 5 页 16:9 全可编辑演示文稿。
"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

BASE = os.path.dirname(os.path.abspath(__file__))
COVER = os.path.join(BASE, "assets", "cover_hero.png")
OUT = os.path.join(BASE, "工单智派_课题介绍.pptx")

W, H = 13.333, 7.5
FONT = "Microsoft YaHei"

# ---- 配色 ----
DEEP      = RGBColor(0x0B, 0x15, 0x21)   # 封面深底
INK       = RGBColor(0x1A, 0x2A, 0x3A)   # 主文字
NAVY      = RGBColor(0x1E, 0x3A, 0x5F)   # 深蓝
BLUE      = RGBColor(0x2E, 0x5A, 0x88)   # 主蓝
BLUE_LT   = RGBColor(0xEA, 0xF1, 0xF9)   # 浅蓝底
TEAL      = RGBColor(0x23, 0x75, 0x84)   # 青绿强调
TEAL_LT   = RGBColor(0xE7, 0xF3, 0xF4)   # 浅青底
AMBER     = RGBColor(0xC0, 0x5A, 0x4A)   # 痛点警示
AMBER_LT  = RGBColor(0xFA, 0xEF, 0xEC)   # 浅警示底
SECOND    = RGBColor(0x5A, 0x6C, 0x7E)   # 次级文字
MUTED     = RGBColor(0x8A, 0x96, 0xA4)   # 弱化文字
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
PAPER     = RGBColor(0xFA, 0xFC, 0xFE)
SURFACE   = RGBColor(0xF3, 0xF6, 0xFA)
LINE      = RGBColor(0xD6, 0xDE, 0xE9)
ICE       = RGBColor(0x8F, 0xBC, 0xE4)


def set_alpha(fill, transparency):
    """给纯色填充设置透明度 (0=不透明, 1=全透明)"""
    try:
        sf = fill._xPr.solidFill
        clr = sf.srgbClr
        alpha = clr.makeelement(qn('a:alpha'), {'val': str(int((1 - transparency) * 100000))})
        clr.append(alpha)
    except Exception:
        pass


def set_ea_font(run, name=FONT):
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    for tag in ('a:ea', 'a:cs'):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set('typeface', name)


def textbox(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0)
    tf.margin_top = tf.margin_bottom = Inches(0)
    tf.vertical_anchor = anchor
    return tb, tf


def add_text(slide, x, y, w, h, text, size=14, color=INK, bold=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, spacing=1.0,
             italic=False, font=FONT):
    tb, tf = textbox(slide, x, y, w, h, anchor)
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = spacing
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    set_ea_font(r, font)
    return tb


def add_lines(slide, x, y, w, h, lines, size=13, color=INK, spacing=1.25,
              bold_first=False, bullet=False, bullet_color=None):
    """lines: list of str 或 (str, color) 或 (str, color, bold)"""
    tb, tf = textbox(slide, x, y, w, h)
    for i, item in enumerate(lines):
        if isinstance(item, tuple):
            txt = item[0]
            clr = item[1] if len(item) > 1 else color
            bd = item[2] if len(item) > 2 else False
        else:
            txt, clr, bd = item, color, (bold_first and i == 0)
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.line_spacing = spacing
        p.space_after = Pt(4)
        prefix = "· " if bullet else ""
        r = p.add_run()
        r.text = prefix + txt
        r.font.size = Pt(size)
        r.font.bold = bd
        r.font.color.rgb = clr
        set_ea_font(r)
    return tb


def rect(slide, x, y, w, h, fill=WHITE, line=None, line_w=0.75,
         shape=MSO_SHAPE.RECTANGLE, transparency=None, radius=None):
    sp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = fill
        if transparency is not None:
            set_alpha(sp.fill, transparency)
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(line_w)
    sp.shadow.inherit = False
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            sp.adjustments[0] = radius
        except Exception:
            pass
    return sp


def line(slide, x, y, w, color=LINE, h=0.012):
    return rect(slide, x, y, w, h, fill=color)


def circle(slide, x, y, d, fill, line=None, line_w=1):
    sp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d))
    sp.fill.solid()
    sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(line_w)
    sp.shadow.inherit = False
    return sp


def arrow(slide, x, y, w, h, color=BLUE):
    sp = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.fill.solid()
    sp.fill.fore_color.rgb = color
    sp.line.fill.background()
    sp.shadow.inherit = False
    return sp


def footer(slide, page_note=""):
    rect(slide, 0.55, 7.06, 0.10, 0.10, fill=BLUE)
    add_text(slide, 0.74, 6.98, 4.0, 0.26, "工单智派 · SmartDispatch", 9, MUTED)
    if page_note:
        add_text(slide, 9.0, 6.98, 3.78, 0.26, page_note, 9, MUTED, align=PP_ALIGN.RIGHT)


def header(slide, kicker, title):
    rect(slide, 0, 0, W, 0.10, fill=BLUE)
    rect(slide, 0.55, 0.38, 0.055, 0.24, fill=TEAL)
    add_text(slide, 0.72, 0.38, 8.0, 0.26, kicker, 11, SECOND, bold=True)
    add_text(slide, 0.55, 0.74, 12.0, 0.5, title, 28, INK, bold=True)
    line(slide, 0.55, 1.34, 12.23, color=LINE)


prs = Presentation()
prs.slide_width = Inches(W)
prs.slide_height = Inches(H)
blank = prs.slide_layouts[6]

# =====================================================================
# Slide 1 — 封面
# =====================================================================
s = prs.slides.add_slide(blank)
rect(s, 0, 0, W, H, fill=DEEP)
s.shapes.add_picture(COVER, 0, 0, width=Inches(W), height=Inches(H))
# 底部暗色蒙层（半透明）
rect(s, 0, 3.4, W, 4.1, fill=DEEP, transparency=0.30)
rect(s, 0, 4.6, W, 2.9, fill=DEEP, transparency=0.12)
# 顶部细线
rect(s, 0.55, 0.52, 0.06, 0.30, fill=ICE)
add_text(s, 0.75, 0.52, 8.0, 0.32, "课题开题申报 · 创新实践", 13, ICE, bold=True)
# 标题组
add_text(s, 0.55, 4.28, 11.8, 0.95, "工单智派", 58, WHITE, bold=True)
add_text(s, 0.58, 5.22, 8.0, 0.42, "SmartDispatch", 24, ICE, bold=True)
line(s, 0.58, 5.78, 4.2, color=ICE, h=0.02)
add_text(s, 0.58, 5.98, 11.5, 0.38, "基于历史派单学习的浏览器工单自动分派工具", 19, WHITE)
add_text(s, 0.58, 6.48, 11.5, 0.34, "让 AI 接管重复派单，人只做复核与兜底", 15, ICE)

# =====================================================================
# Slide 2 — 现状与问题
# =====================================================================
s = prs.slides.add_slide(blank)
rect(s, 0, 0, W, H, fill=PAPER)
header(s, "现状与问题 · BUSINESS SCENARIO", "每日工单成山，派单卡在「人」")

# 左侧业务场景深色卡
rect(s, 0.55, 1.62, 3.05, 4.48, fill=NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05)
circle(s, 0.85, 1.95, 0.52, fill=BLUE)
add_text(s, 0.85, 2.05, 0.52, 0.30, "01", 15, WHITE, bold=True, align=PP_ALIGN.CENTER)
add_text(s, 0.85, 2.66, 2.5, 0.40, "业务场景", 22, WHITE, bold=True)
line(s, 0.85, 3.18, 2.40, color=ICE, h=0.015)
add_lines(s, 0.85, 3.40, 2.48, 2.20, [
    "台室 / 班组日常系统工单处置",
    "每日新到工单量大",
    "需人工逐条阅读、判断归属",
    "手工填写派单字段并提交",
], size=13, color=WHITE, spacing=1.35, bullet=True, bullet_color=ICE)
rect(s, 0.85, 5.58, 2.40, 0.32, fill=TEAL, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.25)
add_text(s, 0.85, 5.62, 2.40, 0.24, "识别 → 填单 → 提交", 11, WHITE, bold=True, align=PP_ALIGN.CENTER)

# 右侧四大痛点 2x2
pains = [
    ("01", "分派耗时，高峰成瓶颈", "逐条阅读判断、手工填写；工单集中到达时，分派成为处理链条瓶颈。"),
    ("02", "口径依赖个人经验", "同类工单不同人分派结果不一致，判断依据散落、难复现、难追溯，新人上手慢。"),
    ("03", "历史派单经验未沉淀", "大量已闭环工单的分派决策沉睡在系统里，未转化为可复用规则，重复判断。"),
    ("04", "跨系统操作机械重复", "浏览器 B/S 架构下逐条打开、填写、提交，机械重复且占用大量人力。"),
]
cx, cy = 3.85, 1.62
cw, ch, gap = 4.42, 2.14, 0.20
for i, (num, t, d) in enumerate(pains):
    col, row = i % 2, i // 2
    x = cx + col * (cw + gap)
    y = cy + row * (ch + gap)
    rect(s, x, y, cw, ch, fill=WHITE, line=LINE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
    rect(s, x, y, 0.06, ch, fill=AMBER)
    add_text(s, x + 0.28, y + 0.22, 0.6, 0.36, num, 20, AMBER, bold=True)
    add_text(s, x + 0.95, y + 0.26, cw - 1.2, 0.34, t, 15, INK, bold=True)
    add_text(s, x + 0.28, y + 0.86, cw - 0.56, 1.1, d, 12, SECOND, spacing=1.3)

rect(s, 0.55, 6.30, 12.23, 0.50, fill=AMBER_LT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.12)
rect(s, 0.55, 6.30, 0.06, 0.50, fill=AMBER)
add_text(s, 0.80, 6.40, 11.8, 0.30, "结论：人工逐条分派，已成为工单处理链条的瓶颈 —— 经验在沉睡，人力在空转。", 13, AMBER, bold=True)
footer(s)

# =====================================================================
# Slide 3 — 课题目标
# =====================================================================
s = prs.slides.add_slide(blank)
rect(s, 0, 0, W, H, fill=PAPER)
header(s, "课题目标 · PROJECT GOALS", "四个转变，把「人找单」变成「单找人」")

# 列头
add_text(s, 0.55, 1.50, 1.45, 0.30, "转变", 11, MUTED, bold=True)
add_text(s, 2.10, 1.50, 3.95, 0.30, "现状 · 人工分派", 11, MUTED, bold=True)
add_text(s, 6.55, 1.50, 1.0, 0.30, "→", 13, TEAL, bold=True, align=PP_ALIGN.CENTER)
add_text(s, 7.85, 1.50, 4.9, 0.30, "目标 · 智能分派", 11, TEAL, bold=True)

goals = [
    ("提速", "逐条阅读、手工填写，单批耗时小时级", "自动识别并预填，人工批量复核，小时级 → 分钟级"),
    ("统一口径", "同类工单不同人结果不一致", "历史学习形成规则库，结果一致、可复现、可追溯"),
    ("沉淀经验", "判断依据在个人经验里，新人上手慢", "决策转为规则与知识库并持续迭代，新人达熟练水平"),
    ("不改原系统", "需在页面逐条操作、改造成本高", "浏览器自动化在原系统内闭环，无需改造或新增接口"),
]
ry, rh = 1.90, 0.90
for i, (name, cur, tgt) in enumerate(goals):
    y = ry + i * (rh + 0.08)
    rect(s, 0.55, y, 12.23, rh, fill=WHITE, line=LINE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08)
    rect(s, 0.55, y, 0.055, rh, fill=BLUE)
    add_text(s, 0.80, y + 0.24, 1.25, 0.42, name, 16, NAVY, bold=True)
    add_text(s, 2.10, y + 0.22, 4.15, 0.52, cur, 12.5, SECOND, spacing=1.15, anchor=MSO_ANCHOR.MIDDLE)
    arrow(s, 6.55, y + 0.33, 0.90, 0.26, color=TEAL)
    add_text(s, 7.85, y + 0.22, 4.70, 0.52, tgt, 12.5, NAVY, bold=True, spacing=1.15, anchor=MSO_ANCHOR.MIDDLE)

# 底部硬指标
rect(s, 0.55, 5.86, 12.23, 0.92, fill=NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08)
kpis = [("≥80%", "回放一致率"), ("≥50%", "效率提升"), ("≥95%", "端到端成功率"), ("100%", "低置信度转人工")]
for i, (v, k) in enumerate(kpis):
    x = 0.80 + i * 3.02
    add_text(s, x, 5.98, 2.8, 0.44, v, 24, ICE, bold=True)
    add_text(s, x, 6.44, 2.8, 0.26, k, 11, WHITE)
    if i < 3:
        rect(s, x + 2.82, 6.02, 0.012, 0.56, fill=RGBColor(0x3E, 0x5B, 0x7A))
footer(s)

# =====================================================================
# Slide 4 — 边界与价值 · 8 列维度矩阵
# =====================================================================
s = prs.slides.add_slide(blank)
rect(s, 0, 0, W, H, fill=PAPER)
header(s, "边界与价值 · 8 列维度", "8 个维度，讲清边界与价值")

fields = [
    # 现状与目标（蓝）
    ("01", "业务场景", BLUE, BLUE_LT, [
        "台室 / 班组工单处置",
        "每日新工单量大",
        "逐条人工判断分派",
    ]),
    ("02", "现状与问题", BLUE, BLUE_LT, [
        "耗时长，高峰成瓶颈",
        "口径依赖个人经验",
        "历史经验未沉淀",
    ]),
    ("03", "课题目标", BLUE, BLUE_LT, [
        "提速：小时级 → 分钟级",
        "统一口径、可追溯",
        "不改原系统",
    ]),
    ("04", "成功标准", BLUE, BLUE_LT, [
        "准确率 ≥80%",
        "效率提升 ≥50%",
        "成功率 ≥95%、无误派",
    ]),
    # 边界与价值（青）
    ("05", "问题与范围", TEAL, TEAL_LT, [
        "做：识别—填单—提交",
        "不做：实际处理 / 审批",
        "不做：原系统改造",
    ]),
    ("06", "用户与客户", TEAL, TEAL_LT, [
        "用户：值班人员、管理员",
        "客户：归口部门",
        "及责任专业",
    ]),
    ("07", "证据待核实", TEAL, TEAL_LT, [
        "工单量级与单条耗时",
        "历史数据可导出性",
        "页面结构与登录合规",
    ]),
    ("08", "预期价值", TEAL, TEAL_LT, [
        "压缩耗时、统一口径",
        "沉淀经验为规则资产",
        "支撑调度与根因分析",
    ]),
]
gx, gy = 0.55, 1.58
gw, gh, ggap_x, ggap_y = 2.92, 2.40, 0.18, 0.16
for i, (num, name, accent, light, bullets) in enumerate(fields):
    col, row = i % 4, i // 4
    x = gx + col * (gw + ggap_x)
    y = gy + row * (gh + ggap_y)
    rect(s, x, y, gw, gh, fill=WHITE, line=LINE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
    # 顶部色带
    rect(s, x, y, gw, 0.075, fill=accent)
    # 编号圆
    circle(s, x + 0.22, y + 0.26, 0.40, fill=light)
    add_text(s, x + 0.22, y + 0.33, 0.40, 0.26, num, 12, accent, bold=True, align=PP_ALIGN.CENTER)
    add_text(s, x + 0.74, y + 0.30, gw - 0.95, 0.34, name, 15, INK, bold=True)
    line(s, x + 0.22, y + 0.82, gw - 0.44, color=LINE)
    add_lines(s, x + 0.24, y + 0.98, gw - 0.46, 1.30, bullets, size=11.5, color=SECOND, spacing=1.22, bullet=True, bullet_color=accent)
footer(s, "8 列 · 现状与目标 / 边界与价值")

# =====================================================================
# Slide 5 — 价值愿景
# =====================================================================
s = prs.slides.add_slide(blank)
rect(s, 0, 0, W, H, fill=PAPER)
header(s, "预期价值 · LONG-TERM VALUE", "一次工具建设，换长期效率复利")

steps = [
    ("01", "压缩耗时", "分派由小时级降至分钟级，值班人力从重复操作里解放。", BLUE, BLUE_LT),
    ("02", "统一口径", "同类工单同一答案，可复现、可追溯，质量不再看人。", NAVY, BLUE_LT),
    ("03", "沉淀经验", "历史决策固化为规则与知识库，新人也能达熟练水平。", TEAL, TEAL_LT),
    ("04", "数据基础", "为工单智能调度、根因分析积累规则与数据底座。", TEAL, TEAL_LT),
]
sx, sy = 0.55, 1.70
sw, sh, sgap = 2.86, 3.10, 0.26
for i, (num, title, desc, accent, light) in enumerate(steps):
    x = sx + i * (sw + sgap)
    rect(s, x, sy, sw, sh, fill=WHITE, line=LINE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
    rect(s, x, sy, sw, 0.075, fill=accent)
    circle(s, x + 0.28, sy + 0.34, 0.62, fill=light)
    add_text(s, x + 0.28, sy + 0.50, 0.62, 0.32, num, 16, accent, bold=True, align=PP_ALIGN.CENTER)
    add_text(s, x + 0.28, sy + 1.18, sw - 0.56, 0.40, title, 18, INK, bold=True)
    line(s, x + 0.28, sy + 1.72, sw - 0.56, color=LINE)
    add_text(s, x + 0.28, sy + 1.92, sw - 0.56, 1.0, desc, 12.5, SECOND, spacing=1.32)
    if i < 3:
        arrow(s, x + sw + 0.02, sy + 1.36, 0.22, 0.30, color=TEAL)

# 收尾宣言
rect(s, 0.55, 5.20, 12.23, 1.34, fill=NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.07)
rect(s, 0.55, 5.20, 0.08, 1.34, fill=TEAL)
add_text(s, 0.90, 5.40, 11.5, 0.36, "把依赖人工经验、逐条耗时的分派", 15, ICE)
add_text(s, 0.90, 5.78, 11.5, 0.40,
         "改造为「历史学习 — 规则固化 — 浏览器自动执行 — 人工复核兜底」的智能化流程", 16, WHITE, bold=True)
add_text(s, 0.90, 6.18, 11.5, 0.28, "不改造一行原系统代码，以一次工具建设，换取长期的分派效率与质量提升。", 12, ICE)
footer(s)

prs.save(OUT)
print("saved:", OUT)
print("slides:", len(prs.slides._sldIdLst))
