# -*- coding: utf-8 -*-
"""从生成的 PPTX 反向渲染成 HTML，用于截图校验真实排版。"""
import os, base64
from pptx import Presentation
from pptx.util import Emu
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

BASE = os.path.dirname(os.path.abspath(__file__))
PPTX = os.path.join(BASE, "工单智派_课题介绍.pptx")
OUTDIR = os.path.join(BASE, "preview")
os.makedirs(OUTDIR, exist_ok=True)

prs = Presentation(PPTX)
SW = prs.slide_width
SH = prs.slide_height
SCALE = 1280 / SW  # px per EMU


def px(v):
    return round(v * SCALE, 2)


def color_hex(cf, default=None):
    try:
        if cf and cf.type is not None:
            return "#%s" % str(cf.rgb)
    except Exception:
        pass
    return default


def get_alpha(shape):
    try:
        sf = shape.fill._xPr.solidFill
        a = sf.srgbClr.find(qn('a:alpha'))
        if a is not None:
            return int(a.get('val')) / 100000.0
    except Exception:
        pass
    return 1.0


def esc(s):
    return (s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;'))


def shape_html(sp):
    x, y = px(sp.left), px(sp.top)
    w, h = px(sp.width), px(sp.height)
    st = []
    # 图片
    if sp.shape_type == MSO_SHAPE_TYPE.PICTURE:
        try:
            b64 = base64.b64encode(sp.image.blob).decode('ascii')
            st.append("position:absolute;left:%spx;top:%spx;width:%spx;height:%spx;" % (x, y, w, h))
            return '<img src="data:image/png;base64,%s" style="%s">' % (b64, "".join(st))
        except Exception:
            return ""
    st.append("position:absolute;left:%spx;top:%spx;width:%spx;height:%spx;box-sizing:border-box;" % (x, y, w, h))
    st.append("overflow:hidden;")

    # 形状几何（箭头 special）
    is_arrow = False
    is_oval = False
    try:
        at = sp.auto_shape_type
        if at is not None and 'ARROW' in str(at):
            is_arrow = True
        if at is not None and 'OVAL' in str(at):
            is_oval = True
    except Exception:
        pass

    # 填充
    try:
        if sp.fill.type is not None and sp.fill.type == 1:
            c = color_hex(sp.fill.fore_color)
            alpha = get_alpha(sp)
            if c:
                if alpha < 1:
                    st.append("background:%s;opacity:%.3f;" % (c, alpha))
                else:
                    st.append("background:%s;" % c)
    except Exception:
        pass
    # 边框
    try:
        if sp.line.fill.type is not None:
            lc = color_hex(sp.line.color, "#000")
            st.append("border:1px solid %s;" % lc)
    except Exception:
        pass
    # 圆角 / 椭圆
    if is_oval:
        st.append("border-radius:50%;")
    else:
        try:
            if sp.auto_shape_type is not None and 'ROUNDED_RECTANGLE' in str(sp.auto_shape_type):
                st.append("border-radius:8px;")
        except Exception:
            pass
    if is_arrow:
        st.append("clip-path:polygon(0 30%%,72%% 30%%,72%% 0,100%% 50%%,72%% 100%%,72%% 70%%,0 70%%);")

    # 文字
    inner = ""
    if sp.has_text_frame and sp.text_frame.text.strip():
        tf = sp.text_frame
        anchor = 'flex-start'
        try:
            if tf.vertical_anchor == 3:  # MIDDLE
                anchor = 'center'
        except Exception:
            pass
        st.append("display:flex;flex-direction:column;justify-content:%s;" % anchor)
        lines = []
        for p in tf.paragraphs:
            runs = []
            for r in p.runs:
                fs = 14
                try:
                    if r.font.size:
                        fs = r.font.size.pt * SCALE / (96 / 72)  # pt->px approx *1.333
                except Exception:
                    pass
                # 修正：pt 到 px = pt*96/72 ；这里 SCALE 是 px/EMU, 不适用，直接用 pt*1.333
                try:
                    fs = r.font.size.pt * 1.333 if r.font.size else 13
                except Exception:
                    fs = 13
                col = "#1A2A3A"
                try:
                    if r.font.color and r.font.color.type is not None:
                        col = color_hex(r.font.color, col)
                except Exception:
                    pass
                bold = 'font-weight:bold;' if r.font.bold else ''
                runs.append('<span style="font-size:%.1fpx;color:%s;%s">%s</span>' % (fs, col, bold, esc(r.text)))
            align = 'left'
            try:
                if p.alignment == 2:
                    align = 'center'
                elif p.alignment == 3:
                    align = 'right'
            except Exception:
                pass
            lines.append('<div style="text-align:%s;line-height:1.25;">%s</div>' % (align, "".join(runs)))
        inner = "".join(lines)
    return '<div style="%s">%s</div>' % ("".join(st), inner)


parts = []
for si, slide in enumerate(prs.slides):
    body = []
    # 背景
    bg = "#FFFFFF"
    try:
        bg = color_hex(slide.background.fill.fore_color, "#FFFFFF") or "#FFFFFF"
    except Exception:
        pass
    for sp in slide.shapes:
        body.append(shape_html(sp))
    parts.append(
        '<section class="slide" style="width:1280px;height:720px;position:relative;background:%s;overflow:hidden;">%s</section>'
        % (bg, "".join(body))
    )

html = """<!DOCTYPE html><html><head><meta charset="utf-8"><style>
*{margin:0;padding:0;font-family:'Microsoft YaHei','Segoe UI',sans-serif;}
body{background:#444;display:flex;flex-direction:column;align-items:center;gap:24px;padding:24px;}
.slide{box-shadow:0 8px 30px rgba(0,0,0,.4);}
</style></head><body>%s</body></html>""" % "".join(parts)

out = os.path.join(OUTDIR, "pptx_preview.html")
with open(out, "w", encoding="utf-8") as f:
    f.write(html)
print("html:", out)
