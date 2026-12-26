# -*- coding: utf-8 -*-
"""中电港 · 咨询报告信息图风 —— 原生可编辑 PPTX 组件库
着色规则：形状默认纯色（蓝阶 NAVY/BLUE/SKY/MIST + 橙 ORANGE）；
V2.2 起允许「同色系不同明度」渐变（tone_gradient，内置合规校验，不合规直接抛错）：
两端色相差 ≤12°、明度差 L* 2–35（弱渐变允许，>35 会读成两个色块），禁跨色相（蓝↔橙）、禁橙色向下压暗；
set_gradient 仍只服务页眉那根官方蓝→橙细竖线。
中文排版：段落开启避头尾（eaLnBrk）+ 标点悬挂（hangingPunct），run 标 zh-CN；
不写 presentation 级 kinsoku 表（PowerPoint 对自注字符表校验严格易触发修复，
内置中文规则已覆盖常用标点）。"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
import os
import sys
import math

# ---------------- tokens ----------------
BG      = RGBColor(0xF3, 0xF5, 0xF8)
CARD    = RGBColor(0xFF, 0xFF, 0xFF)
HAIR    = RGBColor(0xE2, 0xE8, 0xF0)
# 4 级蓝阶（2026-10-14 重定：整体提饱和、去发灰淡蓝；深→浅）
NAVY    = RGBColor(0x00, 0x57, 0xC8)   # hsl 214/100%/39% 标题·一级
BLUE    = RGBColor(0x14, 0x78, 0xE0)   # hsl 211/84%/48% 二级
SKY     = RGBColor(0x45, 0x99, 0xF0)   # hsl 210/85%/61% 三级
MIST    = RGBColor(0x6A, 0xAE, 0xF3)   # hsl 210/85%/68% 四级（仍饱和，不发灰）
TINT    = RGBColor(0xE7, 0xF0, 0xF8)
TINT2   = RGBColor(0xF2, 0xF7, 0xFC)
ORANGE  = RGBColor(0xE8, 0x6F, 0x0B)
ORANGE2 = RGBColor(0xC9, 0x5E, 0x09)
TINT_OR = RGBColor(0xFB, 0xEF, 0xE3)
OR_LINE = RGBColor(0xF3, 0xD3, 0xB4)
INK     = RGBColor(0x20, 0x29, 0x36)
SUB     = RGBColor(0x5C, 0x66, 0x75)
MUTE    = RGBColor(0x93, 0xA0, 0xAF)
WHITE   = RGBColor(0xFF, 0xFF, 0xFF)

# 蓝色阶（纯色，并列同类元素由深到浅取色）
BLUE_SCALE = [NAVY, BLUE, SKY]

LATIN = "MiSans"
EA    = "MiSans"

W, H = 13.333, 7.5
ML, MR = 0.55, 0.55
CW = W - ML - MR

_HERE = os.path.dirname(os.path.abspath(__file__))
_ASSETS = None
for _cand in (os.path.join(_HERE, "assets"),
              os.path.join(_HERE, "..", "assets"),
              os.path.join(os.getcwd(), "assets")):
    if os.path.isdir(_cand):
        _ASSETS = os.path.abspath(_cand); break
if _ASSETS is None:
    _ASSETS = os.path.join(_HERE, "assets")
LOGO   = os.path.join(_ASSETS, "logo.png")
FOOTER = os.path.join(_ASSETS, "footer.png")
ICONS  = os.path.join(_ASSETS, "icons2/")
ICONS_W = os.path.join(_ASSETS, "icons2w/")
FBOX = dict(x=511628/914400, y=6543487/914400, w=11079491/914400, h=149095/914400)

# ---------------- low level ----------------
def set_font(run, size=None, bold=None, color=None, latin=LATIN, ea=EA):
    f = run.font
    if size is not None: f.size = Pt(size)
    if bold is not None: f.bold = bold
    if color is not None: f.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", "zh-CN")
    rPr.set("altLang", "en-US")
    for tag, face in (("a:latin", latin), ("a:ea", ea), ("a:cs", latin)):
        e = rPr.find(qn(tag))
        if e is None:
            e = rPr.makeelement(qn(tag), {}); rPr.append(e)
        e.set("typeface", face)

def soft_shadow(shape, blur=0.10, dist=0.035, alpha=13, color="1B2A41"):
    spPr = shape._element.spPr
    for old in spPr.findall(qn("a:effectLst")):
        spPr.remove(old)
    eff = spPr.makeelement(qn("a:effectLst"), {})
    sh = eff.makeelement(qn("a:outerShdw"), {
        "blurRad": str(int(blur * 914400)), "dist": str(int(dist * 914400)),
        "dir": "5400000", "rotWithShape": "0"})
    c = sh.makeelement(qn("a:srgbClr"), {"val": color})
    a = c.makeelement(qn("a:alpha"), {"val": str(alpha * 1000)})
    c.append(a); sh.append(c); eff.append(sh)
    ln = spPr.find(qn("a:ln"))
    if ln is not None: ln.addnext(eff)
    else: spPr.append(eff)

def add_rect(slide, x, y, w, h, fill=None, line=None, line_w=0.75,
             shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.055, shadow=False):
    sp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None: sp.fill.background()
    else: sp.fill.solid(); sp.fill.fore_color.rgb = fill
    if line is None: sp.line.fill.background()
    else: sp.line.color.rgb = line; sp.line.width = Pt(line_w)
    if shape in (MSO_SHAPE.ROUNDED_RECTANGLE, MSO_SHAPE.ROUND_2_SAME_RECTANGLE):
        try: sp.adjustments[0] = radius
        except Exception: pass
    if shadow: soft_shadow(sp)
    sp.shadow.inherit = False
    return sp

# 圆角统一语言（绝对英寸）。坑：ROUNDED_RECTANGLE 的 adjustments[0] 是
# 「圆角半径 / 短边」的比例而非英寸——同写 0.10、高度不同的框实际弧度会差一倍，
# 必须用 rr() 换算。三档：外卡/大容器 0.10，内盒/记录卡 0.08，图标方块自定 0.12。
R_CARD = 0.10
R_BOX  = 0.08
def rr(w, h, r=R_BOX):
    return r / min(w, h)

def card_shadow(shape):
    """整页只有外层卡片带投影：轻柔、短距离、低透明，层级语言统一。
    卡内元素（药丸/标签/小盒）一律不加阴影，靠填色描边分层。"""
    soft_shadow(shape, blur=0.09, dist=0.022, alpha=9)

def add_text(slide, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP, wrap=True):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = p.get("align", PP_ALIGN.LEFT)
        if p.get("space_after") is not None: para.space_after = Pt(p["space_after"])
        if p.get("line_spacing"): para.line_spacing = p["line_spacing"]
        # 显式开启中文避头尾：后置标点不进行首，行尾标点允许悬挂溢出
        pPr = para._p.get_or_add_pPr()
        pPr.set("eaLnBrk", "1")
        pPr.set("latinLnBrk", "0")
        pPr.set("hangingPunct", "1")
        for text, o in p["runs"]:
            r = para.add_run(); r.text = text
            set_font(r, o.get("size", 11), o.get("bold", False), o.get("color", INK))
    return tb

def R(text, size=11, bold=False, color=INK):
    return (text, {"size": size, "bold": bold, "color": color})

def ink_ctr(y, size, anchor=MSO_ANCHOR.TOP, h=None, n=1, sp=1.0):
    """文字首行墨迹中心 y（in）。PowerPoint 实测标定（MiSans，1600px 渲染）：
    墨迹上缘 = 行盒顶 + 0.017，墨迹高 ≈ 0.96*size。
    标记（短线/图标/圆点/方块）一律用 mark_y() 算 y，中心才不会随字号漂移。"""
    lh = sp * 1.2 * size / 72.0
    top = y + (h - n * lh) / 2.0 if (anchor == MSO_ANCHOR.MIDDLE and h is not None) else y
    return top + 0.017 + 0.48 * size / 72.0

def mark_y(y, size, d, **kw):
    """标记上缘 y：让标记中心正好落在文字首行墨迹中心上（d = 标记自身高度）"""
    return ink_ctr(y, size, **kw) - d / 2.0

def set_gradient(shape, c1, c2, angle=0):
    """仅用于官方蓝→橙装饰细线（页眉竖线、价值卡短线），不要给色块/形状用；
    色块要渐变走 tone_gradient（V2.2 用户改规：可以用渐变，但必须同色不同明度）。"""
    spPr = shape._element.spPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill",
                "a:pattFill", "a:grpFill"):
        for e in spPr.findall(qn(tag)): spPr.remove(e)
    grad = spPr.makeelement(qn("a:gradFill"), {})
    lst = grad.makeelement(qn("a:gsLst"), {})
    for pos, col in ((0, c1), (100000, c2)):
        gs = grad.makeelement(qn("a:gs"), {"pos": str(pos)})
        cl = gs.makeelement(qn("a:srgbClr"), {"val": str(col)})
        gs.append(cl); lst.append(gs)
    grad.append(lst)
    grad.append(grad.makeelement(qn("a:lin"), {"ang": str(angle * 60000), "scaled": "1"}))
    ln = spPr.find(qn("a:ln"))
    if ln is not None: ln.addprevious(grad)
    else:
        eff = spPr.find(qn("a:effectLst"))
        (eff.addprevious(grad) if eff is not None else spPr.append(grad))

# ---------- 同色系明度渐变（V2.2 用户改规） ----------
def _rgb(col):
    s = str(col)
    return tuple(int(s[i:i + 2], 16) for i in (0, 2, 4))

def lstar(col):
    """CIE L* 感知明度（0–100）。渐变两端的明度差按它量，不按 RGB 差。"""
    r, g, b = _rgb(col)
    def _lin(c):
        c /= 255.0
        return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4
    Y = 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)
    return 116 * (Y ** (1 / 3)) - 16 if Y > 0.008856 else 903.3 * Y

def hue_sat(col):
    """(色相 0–360, HSV 饱和度 0–1)。"""
    r, g, b = (v / 255.0 for v in _rgb(col))
    mx, mn = max(r, g, b), min(r, g, b)
    d = mx - mn
    if d == 0:
        h = 0.0
    elif mx == r:
        h = (60 * ((g - b) / d)) % 360
    elif mx == g:
        h = 60 * ((b - r) / d) + 120
    else:
        h = 60 * ((r - g) / d) + 240
    return h, (d / mx if mx else 0.0)

def tone_gradient(shape, c1, c2, angle=90, dmin=2, dmax=35):
    """同色系明度渐变 —— V2.2 用户改规：可以用渐变，但必须同色不同明度。
    不合规直接抛错，不静默降级成纯色：规则要能挡住人，不靠事后看图。
      1. 禁跨色相：两端都有彩度（饱和度 ≥0.08）且色相差 >12° → 抛错（蓝↔橙）；
         一端接近无彩色（白/极浅灰）时视为「该色淡出到白」，只查明度。
      2. 明度差（L*）必须落在 2–35：<2 等于没做（两端同色，直接用纯色），
         >35 会被读成两个色块（等于假色阶）。**弱渐变是允许的** ——
         刘总述职稿 P22 的蓝 0057C8→0B63D2 只有 ΔL* 4.1、橙 E86F0B→F5932A 只有 9.4，
         那种「同色轻微提亮」正是这套风格的常用手法，不要因为"太弱"就否掉。
      3. 橙色只许向上变浅：c2 比 c1 暗且任一端落在橙区 → 抛错（橙不压暗）。
    官方页眉那根蓝→橙细竖线是唯一跨色相例外，走 set_gradient。
    注意：python-pptx 的 shape.fill 是 lazyproperty —— 同进程内先读过 .fill 再调本函数，
    shape.fill 会读到缓存的旧值；要读回填充请重开文件，或直接读 shape._element.spPr。"""
    h1, s1 = hue_sat(c1); h2, s2 = hue_sat(c2)
    if s1 >= 0.08 and s2 >= 0.08:
        dh = abs(h1 - h2); dh = min(dh, 360 - dh)
        if dh > 12:
            raise ValueError(f"跨色相渐变被禁（色相差 {dh:.0f}°）：{c1} → {c2}。"
                             f"蓝↔橙、蓝↔暖灰都不允许；页眉蓝→橙细线请用 set_gradient。")
    dl = abs(lstar(c1) - lstar(c2))
    if dl < dmin or dl > dmax:
        why = "太弱看不出渐变（不如纯色）" if dl < dmin else "太强会被读成两个色块（等于假色阶）"
        raise ValueError(f"明度差 {dl:.1f}（L*）不在 {dmin}–{dmax} 区间：{c1} → {c2}。{why}。")
    if any(12 <= h <= 48 and s >= 0.5 for h, s in ((h1, s1), (h2, s2))) and lstar(c2) < lstar(c1):
        raise ValueError(f"橙色只许向上变浅、不许压暗：{c1} → {c2}。")
    return set_gradient(shape, c1, c2, angle=angle)

def fill_alpha(shape, pct):
    """整体不透明度（pct 为百分比）。实底改 solidFill 的 alpha；
    渐变（V2.2 起允许）改每个 stop 的 alpha，避免「渐变块一压透明就崩」。"""
    spPr = shape._element.spPr
    sf = spPr.find(qn("a:solidFill"))
    if sf is not None:
        targets = [sf.find(qn("a:srgbClr"))]
    else:
        gf = spPr.find(qn("a:gradFill"))
        targets = [] if gf is None else [gs.find(qn("a:srgbClr")) for gs in gf.findall(qn("a:gs"))]
    for c in targets:
        if c is None:
            continue
        for a in c.findall(qn("a:alpha")): c.remove(a)
        c.append(c.makeelement(qn("a:alpha"), {"val": str(int(pct * 1000))}))

def add_line(slide, x, y, w, color=HAIR, weight=0.75):
    ln = slide.shapes.add_connector(1, Inches(x), Inches(y), Inches(x + w), Inches(y))
    ln.line.color.rgb = color; ln.line.width = Pt(weight)
    ln.shadow.inherit = False
    return ln

def add_line_xy(slide, x1, y1, x2, y2, color=MIST, weight=1.0):
    ln = slide.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    ln.line.color.rgb = color; ln.line.width = Pt(weight)
    ln.shadow.inherit = False
    return ln

def _ln(shape):
    return shape.line._get_or_add_ln()

def set_dash(shape, val="dash"):
    """流程虚线：a:prstDash（dash/dashDot 等）。"""
    el = _ln(shape)
    for c in el.findall(qn("a:prstDash")):
        el.remove(c)
    child = el.makeelement(qn("a:prstDash"), {"val": val})
    # schema 顺序：fill → prstDash → round/bevel/miter → headEnd/tailEnd
    later = {qn("a:round"), qn("a:bevel"), qn("a:miter"),
             qn("a:headEnd"), qn("a:tailEnd")}
    idx = next((i for i, c in enumerate(el) if c.tag in later), len(el))
    el.insert(idx, child)

def set_arrow(shape, head=False, tail=False):
    """三角箭头。坑：a:headEnd 装饰画线起点、a:tailEnd 才在画线终点；
    add_line_xy(x1,y1,x2,y2) 的终点是 (x2,y2)，要箭头指到 (x2,y2) 用 tail=True。
    双向流 head+tail 同开。"""
    el = _ln(shape)
    if head:
        for c in el.findall(qn("a:headEnd")):
            el.remove(c)
        child = el.makeelement(qn("a:headEnd"),
            {"type": "triangle", "w": "med", "len": "med"})
        tail_el = el.find(qn("a:tailEnd"))
        if tail_el is not None:
            el.insert(list(el).index(tail_el), child)
        else:
            el.append(child)
    if tail:
        for c in el.findall(qn("a:tailEnd")):
            el.remove(c)
        el.append(el.makeelement(qn("a:tailEnd"),
            {"type": "triangle", "w": "med", "len": "med"}))

def add_icon(slide, name, x, y, d, white=False):
    return slide.shapes.add_picture((ICONS_W if white else ICONS) + name + ".png",
                                    Inches(x), Inches(y), Inches(d), Inches(d))

def icon_chip(slide, name, cx, cy, d=0.52, bg=TINT):
    x, y = cx - d / 2, cy - d / 2
    add_rect(slide, x, y, d, d, fill=bg, radius=0.28)
    pad = d * 0.20
    add_icon(slide, name, x + pad, y + pad, d - 2 * pad)
    return x, y

# ---------------- 流程图：泳道与穿线标签 ----------------
def dashed_box(slide, x, y, w, h, fill=TINT, line=SKY, weight=1.1):
    """泳道虚线容器：浅色实底 + 同色系 1.1pt 虚线描边，外卡圆角档。"""
    sp = add_rect(slide, x, y, w, h, fill=fill, line=line, line_w=weight,
                  radius=rr(w, h, R_CARD))
    set_dash(sp, "dash")
    return sp

def lane_title(slide, cx, y, w, text, fill, h=0.36):
    """泳道标题药丸：实底白字、无阴影（卡内元素不投影）。"""
    add_rect(slide, cx - w / 2, y, w, h, fill=fill, radius=0.5)
    add_text(slide, cx - w / 2, y - 0.005, w, h,
             [{"runs": [R(text, 11, True, WHITE)], "align": PP_ALIGN.CENTER}],
             anchor=MSO_ANCHOR.MIDDLE)

VL_W = 0.22   # 竖排穿线标签框宽（全角字 8pt≈0.11in + 两侧小余量）

def vlabel(slide, cx, cy, text, color=BLUE, size=8):
    """竖排穿线标签（列间隙放不下横排胶囊时用）：
    PPT 原生东亚竖排 a:bodyPr vert=eaVert（字形正立、自上而下成列，绝不旋转文本框）；
    文字框本身白色实填、直角、无描边，居中压在贯通连线上断线，文字色随线色。
    实线可整条贯通由白框压线；虚线必须画两段、端点切入白框 0.02in（否则框边外露虚线碎头）。"""
    n = len(text)
    hh = n * size / 72 * 1.22      # 列高 = n 个字
    tb = add_text(slide, cx - VL_W / 2, cy - hh / 2, VL_W, hh,
                  [{"runs": [R(text, size, True, color)],
                    "align": PP_ALIGN.CENTER}],
                  anchor=MSO_ANCHOR.MIDDLE, wrap=False)
    bp = tb.text_frame._txBody.find(qn("a:bodyPr"))
    bp.set("vert", "eaVert")
    # bodyPr 默认 lIns/tIns=0.1in，eaVert 下会把竖排列顶偏约 0.1in，必须清零
    for ins in ("lIns", "tIns", "rIns", "bIns"):
        bp.set(ins, "0")
    tb.fill.solid(); tb.fill.fore_color.rgb = CARD
    tb.line.fill.background()
    return tb

def line_pill(slide, cx, cy, w, text, size, color=BLUE, h=0.20, rot=0.0):
    """横排穿线标签：白色圆角胶囊 + 与线同色 1pt 描边，文字色随线色。
    实线可整条贯通由胶囊压线；虚线画两段、端点切入胶囊 0.02in。
    rot：斜线标签沿走向顺时针旋转角（度），胶囊与文字框同角、绕共同中心旋转；
    旋转后线从短边穿出，断口按 t=w/2-0.02 沿射线收。"""
    pill = add_rect(slide, cx - w / 2, cy - h / 2, w, h,
                    fill=CARD, line=color, line_w=1.0, radius=0.5)
    pill.rotation = rot
    tw = w - 0.153
    tb = add_text(slide, cx - tw / 2, cy - 0.074, tw, 0.148,
                  [{"runs": [R(text, size, True, color)], "align": PP_ALIGN.CENTER}],
                  anchor=MSO_ANCHOR.MIDDLE)
    tb.rotation = rot
    return pill

# ---------------- composite ----------------
def new_deck():
    prs = Presentation()
    prs.slide_width = Inches(W); prs.slide_height = Inches(H)
    # 自定义尺寸下删除模板残留的 4x3 类型标记，避免尺寸与类型矛盾
    sldsz = prs.part._element.find(qn("p:sldSz"))
    if sldsz is not None:
        del sldsz.attrib["type"]
    return prs

def new_page(prs, bg=BG, decor=True):
    """新页。bg 可换 CARD 做整页白底（表格/图墙类需要干净的底）。
    decor=False 关闭左下/右下两枚浅色圆，深色带或满版图页用。"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_rect(slide, 0, 0, W, H, fill=bg, shape=MSO_SHAPE.RECTANGLE)
    if decor:
        o1 = add_rect(slide, -1.25, 6.05, 2.9, 2.9, fill=TINT, shape=MSO_SHAPE.OVAL)
        fill_alpha(o1, 35)
        o2 = add_rect(slide, 12.15, 6.55, 2.2, 2.2, fill=TINT_OR, shape=MSO_SHAPE.OVAL)
        fill_alpha(o2, 38)
    return slide

def header(slide, title, kicker=None):
    # 2026-10-18 定稿：单根蓝→橙渐变细竖线贯穿主标题与副标题两行（封面/封底不调用本函数）
    bar = add_rect(slide, ML + 0.02, 0.40, 0.07, 0.72, fill=BLUE, radius=0.5)
    set_gradient(bar, BLUE, ORANGE, angle=90)
    add_text(slide, ML + 0.26, 0.36, 9.9, 0.52,
             [{"runs": [R(title, 26, True, NAVY)]}], anchor=MSO_ANCHOR.MIDDLE)
    if kicker:
        add_text(slide, ML + 0.26, 0.90, 9.0, 0.28,
                 [{"runs": [R(kicker, 10.5, False, MUTE)]}],
                 anchor=MSO_ANCHOR.MIDDLE)
    slide.shapes.add_picture(LOGO, Inches(W - MR - 1.92), Inches(0.40),
                             height=Inches(0.40))

def footer(slide, page=None, total=25):
    slide.shapes.add_picture(FOOTER, Inches(FBOX["x"]), Inches(FBOX["y"]),
                             width=Inches(FBOX["w"]), height=Inches(FBOX["h"]))
    if page is not None:
        add_text(slide, W - MR - 1.1, FBOX["y"] - 0.27, 1.1, 0.22,
                 [{"runs": [R(f"{page:02d} / {total:02d}", 8, False, MUTE)],
                   "align": PP_ALIGN.RIGHT}], anchor=MSO_ANCHOR.BOTTOM)

def card(slide, x, y, w, h, r=R_CARD):
    """外层卡片：白 + HAIR 边 + 绝对英寸圆角（默认 R_CARD=0.10）+ card_shadow 轻投影。
    卡内元素不要再加阴影。旧 radius=比例 关键字已停用，需要其他半径传 r=英寸值。"""
    sp = add_rect(slide, x, y, w, h, fill=CARD, line=HAIR, line_w=0.75,
                  radius=rr(w, h, r))
    card_shadow(sp)
    return sp

def card_title(slide, x, y, w, text, size=18, marker=ORANGE, icon=None):
    if icon:
        add_icon(slide, icon, x, y + 0.06, 0.26)
        tx = x + 0.38
    else:
        add_rect(slide, x, y + 0.10, 0.10, 0.10, fill=marker, radius=0.22)
        tx = x + 0.20
    add_text(slide, tx, y, w - (tx - x), 0.34,
             [{"runs": [R(text, size, True, NAVY)]}],
             anchor=MSO_ANCHOR.MIDDLE)

def icon_title(slide, x, y, w, text, icon, isize=0.28, size=18):
    add_icon(slide, icon, x, y + (0.34 - isize) / 2, isize)
    add_text(slide, x + isize + 0.10, y, w - isize - 0.1, 0.34,
             [{"runs": [R(text, size, True, NAVY)]}],
             anchor=MSO_ANCHOR.MIDDLE)

def badge(slide, x, y, d, num, fill=NAVY, tsize=15):
    add_rect(slide, x, y, d, d, fill=fill, shape=MSO_SHAPE.OVAL)
    add_text(slide, x, y - 0.01, d, d,
             [{"runs": [R(num, tsize, True, WHITE)], "align": PP_ALIGN.CENTER}],
             anchor=MSO_ANCHOR.MIDDLE)

def chip(slide, x, y, d, glyph, fill=BLUE, gsize=12):
    add_rect(slide, x, y, d, d, fill=fill, radius=0.22)
    add_text(slide, x, y - 0.01, d, d,
             [{"runs": [R(glyph, gsize, True, WHITE)], "align": PP_ALIGN.CENTER}],
             anchor=MSO_ANCHOR.MIDDLE)

def tag(slide, x, y, text, fill=TINT, color=BLUE, w=None, size=11):
    width = w if w else (tw(text, size, True) + 0.20)
    add_rect(slide, x, y, width, 0.26, fill=fill, radius=0.5)
    add_text(slide, x, y - 0.005, width, 0.26,
             [{"runs": [R(text, size, True, color)], "align": PP_ALIGN.CENTER}],
             anchor=MSO_ANCHOR.MIDDLE)
    return width

# ================= 版面骨架基元（2026-12-12 版式学习）=================
# 设计意图：把「页」从「一张卡」里解放出来。先选骨架（分栏/年表/阶梯/辐射/层带/
# 对比/矩阵/色带/大字），再决定要不要卡片。所有基元只做结构，不加多余装饰。
LOGO_W = os.path.join(_ASSETS, "logo-white.png")
_FONT_DIRS = [
    os.path.join(_ASSETS, "fonts"),
    os.path.expanduser("~/Library/Fonts"),
    "/Library/Fonts",
    "/System/Library/Fonts",
    os.path.expandvars(r"%WINDIR%\Fonts"),
    os.path.expanduser("~/.local/share/fonts"),
    "/usr/share/fonts/truetype",
]
_FONT_CACHE = {}
_FONT_WARNED = False


def _find_font(bold=False):
    """按候选目录找 MiSans；找不到返回 None（由 tw() 决定降级策略）。
    可用环境变量 CECPPT_FONT_REG / CECPPT_FONT_BOLD 直接指定字体文件。"""
    env = os.environ.get("CECPPT_FONT_BOLD" if bold else "CECPPT_FONT_REG")
    if env and os.path.exists(env):
        return env
    names = (["MiSans-Bold.ttf", "MiSans-Demibold.ttf", "MiSans-Semibold.ttf"]
             if bold else ["MiSans-Regular.ttf", "MiSans-Normal.ttf"])
    for d in _FONT_DIRS:
        for n in names:
            p = os.path.join(d, n)
            if os.path.exists(p):
                return p
    return None


def font_ready():
    """本机是否具备真实字重量宽能力。交付前自检用。"""
    return _find_font(False) is not None and _find_font(True) is not None


def _fallback_width(text, pt):
    """无字体时的保守估算：CJK/全角按 1.0em，ASCII 按各自经验值。
    比旧的 len(text)*pt/72 准得多——旧式把英文高估近一倍。"""
    # 纯数字串走等宽数字（tabular figures）：MiSans 里小数点与数字同宽，
    # 按窄标点估会低估约 13%，而大数字溢出正是最要命的方向。
    core = text.strip()
    if core and all(c.isdigit() or c in ".,%+-" for c in core):
        return sum(0.28 if c == " " else 0.60 for c in text) * pt / 72.0
    em = 0.0
    for ch in text:
        o = ord(ch)
        if o > 0x2E80:            # CJK / 全角标点 / 假名
            em += 1.0
        elif ch == " ":
            em += 0.28
        elif ch in "iljI.,:;'`|!":
            em += 0.28
        elif ch in "mwMW@":
            em += 0.88
        elif ch.isdigit():
            em += 0.60
        elif ch.isupper():
            em += 0.68
        else:
            em += 0.53
    return em * pt / 72.0


def tw(text, pt, bold=False):
    """真实字重量宽（in）。禁止用 int(round(pt)) 估算，13.5/14/14.5 会量出同值。
    找不到 MiSans 时降级为分类估算并**只警告一次**（不再静默）；
    严格场景先断言 font_ready()，或设 CECPPT_FONT_REG / CECPPT_FONT_BOLD。"""
    global _FONT_WARNED
    key = (bool(bold),)
    if key not in _FONT_CACHE:
        path = _find_font(bold)
        font = None
        if path:
            try:
                from PIL import ImageFont
                font = ImageFont.truetype(path, 200)
            except Exception:
                font = None
        _FONT_CACHE[key] = font
        if font is None and not _FONT_WARNED:
            _FONT_WARNED = True
            sys.stderr.write(
                "[cec_lib] 警告：未找到 MiSans，tw() 降级为估算值，量宽结果不可作终审。\n"
                "          装 MiSans 到 ~/Library/Fonts，或设 CECPPT_FONT_REG / CECPPT_FONT_BOLD 指向字体文件。\n")
    f = _FONT_CACHE[key]
    if f is None:
        return _fallback_width(text, pt)
    return f.getlength(text) / 200.0 * pt / 72.0


def full_band(slide, y, h, fill=NAVY, x=0, w=W):
    """满版色带：横贯整页的实色条，不圆角、不投影。"""
    return add_rect(slide, x, y, w, h, fill=fill, shape=MSO_SHAPE.RECTANGLE)


def band_header(slide, title, kicker=None, fill=NAVY, h=1.58):
    """顶带页头：深色整条压顶，白字标题 + 白色 logo。
    与 header() 二选一；同一本 deck 里顶带页不超过 1/5，避免每页都顶个蓝条。"""
    full_band(slide, 0, h, fill)
    add_text(slide, ML, 0.42, 10.0, 0.60,
             [{"runs": [R(title, 26, True, WHITE)]}], anchor=MSO_ANCHOR.MIDDLE)
    if kicker:
        add_text(slide, ML, 0.99, 9.4, 0.26,
                 [{"runs": [R(kicker, 10.5, False, RGBColor(0xC9, 0xDE, 0xF7))]}],
                 anchor=MSO_ANCHOR.MIDDLE)
    if os.path.exists(LOGO_W):
        slide.shapes.add_picture(LOGO_W, Inches(W - MR - 1.92), Inches(0.38),
                                 height=Inches(0.40))


def hrule(slide, x, y, w, color=HAIR, weight=0.75):
    return add_line(slide, x, y, w, color, weight)


def vrule(slide, x, y, h, color=HAIR, weight=0.75):
    return add_line_xy(slide, x, y, x, y + h, color, weight)


def eyebrow(slide, x, y, text, color=BLUE, size=9.5, w=None, rule=False):
    """小字眉标：字距略开，像报告章节的英文小标；不是卡片标题。"""
    tb = add_text(slide, x, y, w or 4.0, 0.24,
                  [{"runs": [R(text, size, True, color)]}],
                  anchor=MSO_ANCHOR.MIDDLE, wrap=False)
    try:
        tb.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr().set("spc", "120")
    except Exception:
        pass
    if rule:
        add_line(slide, x, y + 0.30, w or (tw(text, size) + 0.30), color, 1.0)
    return tb


def ghost_text(slide, x, y, w, h, text, size=200, color=NAVY, alpha=6,
               bold=True, anchor=MSO_ANCHOR.TOP):
    """幽灵大字：超出画布/压在内容后的超大字号，只做空间纹理，不参与阅读。
    alpha 为百分比（5–8）；同一页最多一处，且不得压正文。"""
    tb = add_text(slide, x, y, w, h,
                  [{"runs": [R(text, size, bold, color)]}],
                  anchor=anchor, wrap=False)
    try:
        r = tb.text_frame.paragraphs[0].runs[0]
        rPr = r._r.get_or_add_rPr()
        sf = rPr.find(qn("a:solidFill"))
        clr = sf.find(qn("a:srgbClr")) if sf is not None else None
        if clr is not None:
            for a in clr.findall(qn("a:alpha")):
                clr.remove(a)
            clr.append(clr.makeelement(qn("a:alpha"), {"val": str(int(alpha * 1000))}))
    except Exception:
        pass
    return tb


def img_cover(slide, path, x, y, w, h, focus=(0.5, 0.5)):
    """图片满铺裁切：按目标框比例居中裁切（focus 控制裁切重心），不变形。
    用于照片/截图的满版、半版、图片带；产品去底图请用 img_contain。"""
    from PIL import Image
    import tempfile, hashlib
    im = Image.open(path).convert("RGB")
    tw, th = im.size
    target = w / h
    if tw / th > target:
        nw = int(th * target)
        left = max(0, min(tw - nw, int((tw - nw) * focus[0])))
        im = im.crop((left, 0, left + nw, th))
    else:
        nh = int(tw / target)
        top = max(0, min(th - nh, int((th - nh) * focus[1])))
        im = im.crop((0, top, tw, top + nh))
    cache_dir = os.path.join(tempfile.gettempdir(), "cec_imgcache")
    os.makedirs(cache_dir, exist_ok=True)
    key = hashlib.md5(f"{path}|{w:.3f}|{h:.3f}|{focus}".encode("utf-8")).hexdigest()[:10]
    out = os.path.join(cache_dir, f"{key}.jpg")
    im.save(out, quality=93)
    return slide.shapes.add_picture(out, Inches(x), Inches(y), Inches(w), Inches(h))


def img_contain(slide, path, x, y, w, h, align="center"):
    """图片完整放入框内（不裁切），用于去底产品、证书、截图；透明底保留。"""
    from PIL import Image
    im = Image.open(path)
    iw, ih = im.size
    s = min(w / iw, h / ih)
    nw, nh = iw * s, ih * s
    nx = x + (w - nw) / 2 if align == "center" else x
    ny = y + (h - nh) / 2
    return slide.shapes.add_picture(path, Inches(nx), Inches(ny), Inches(nw), Inches(nh))


def columns(slide, x, y, w, h, n, gap=0.32, rule=True, color=HAIR):
    """无框分栏：返回 [(x, 列宽)]，用竖向发丝线分区，不画任何卡片。
    列内自己排「眉标/小标题/正文」，组内距必须小于列间距。"""
    cw = (w - gap * (n - 1)) / n
    xs = [x + i * (cw + gap) for i in range(n)]
    if rule:
        for i in range(1, n):
            vrule(slide, x + i * (cw + gap) - gap / 2, y, h, color)
    return list(zip(xs, [cw] * n))


def figure_band(slide, x, y, w, h, items, num_size=48, color=BLUE,
                label_color=SUB, rules=True, gap=0.26, unit_size=16, label_size=13):
    """数字带：3–5 个大数字横排 + 标签，细竖线分隔；骨架自身不生成卡片，页面用白卡承托。
    items = [(数字, 单位, 标签)]；数字与单位同基线，标签在下。"""
    n = len(items)
    cw = (w - gap * (n - 1)) / n
    for i, (num, unit, label) in enumerate(items):
        cx = x + i * (cw + gap)
        runs = [R(num, num_size, True, color)]
        if unit:
            runs.append(R(" " + unit, unit_size, True, color))
        add_text(slide, cx, y, cw, h - 0.38,
                 [{"runs": runs, "align": PP_ALIGN.CENTER}], anchor=MSO_ANCHOR.BOTTOM)
        add_text(slide, cx, y + h - 0.32, cw, 0.30,
                 [{"runs": [R(label, label_size, False, label_color)], "align": PP_ALIGN.CENTER}])
        if rules and i > 0:
            vrule(slide, cx - gap / 2, y + 0.12, h - 0.40)


def timeline_matrix(slide, x, y, w, h, rows, head_h=0.58, gap=0.26,
                    head_fill=TINT, head_color=NAVY, body=14):
    """年表矩阵：按期分列，年份做表头带，事件直接排在列里；骨架自身不生成卡片，页面用白卡承托。
    rows = [[(期次, [事件行...]), ...], ...]；支持 1–2 行（8 期用 2×4）。"""
    n = max(len(r) for r in rows)
    cw = (w - gap * (n - 1)) / n
    rh = (h - gap * (len(rows) - 1)) / len(rows)
    for i in range(1, n):
        vrule(slide, x + i * (cw + gap) - gap / 2, y, h, HAIR)
    for ri, row in enumerate(rows):
        ry = y + ri * (rh + gap)
        for ci, (period, events) in enumerate(row):
            cx = x + ci * (cw + gap)
            add_rect(slide, cx, ry, cw, head_h, fill=head_fill, shape=MSO_SHAPE.RECTANGLE)
            add_rect(slide, cx, ry + head_h - 0.035, cw, 0.035, fill=BLUE,
                     shape=MSO_SHAPE.RECTANGLE)
            add_text(slide, cx + 0.16, ry, cw - 0.24, head_h,
                     [{"runs": [R(period, 18, True, head_color)]}], anchor=MSO_ANCHOR.MIDDLE)
            paras = [{"runs": [R(e, body, False, SUB)], "space_after": 3,
                      "line_spacing": 1.2} for e in events]
            add_text(slide, cx + 0.16, ry + head_h + 0.14, cw - 0.26,
                     rh - head_h - 0.18, paras)
        hrule(slide, x, ry + rh, w, HAIR, 0.75)


def staircase(slide, x, y, w, h, steps, gap=0.16, min_h=0.60):
    """阶梯：从左到右抬升的实色块，共用一条基线；年份在块顶上方，标题在基线下方。
    steps = [dict(label, title, value, ratio, fill?)]；ratio 是高度比例（0–1）。
    高度比例若为示意（非严格线性），必须在页脚注说明「高度为示意」。"""
    n = len(steps)
    bw = (w - gap * (n - 1)) / n
    base = y + h
    for i, st in enumerate(steps):
        bh = max(min_h, h * st.get("ratio", (i + 1) / n))
        bx, by = x + i * (bw + gap), base - bh
        fill = st.get("fill") or (ORANGE if i == n - 1 else BLUE_SCALE[i % 3])
        add_rect(slide, bx, by, bw, bh, fill=fill, shape=MSO_SHAPE.RECTANGLE)
        if st.get("cap"):
            add_rect(slide, bx, by, bw, 0.09, fill=st["cap"], shape=MSO_SHAPE.RECTANGLE)
        add_text(slide, bx, by - 0.36, bw, 0.30,
                 [{"runs": [R(st["label"], 13, True, st.get("label_color", fill))],
                   "align": PP_ALIGN.CENTER}])
        if st.get("value"):
            add_text(slide, bx + 0.10, by + 0.16, bw - 0.20, 0.46,
                     [{"runs": [R(st["value"], 22 if bh > 1.15 else 15, True, WHITE)],
                       "align": PP_ALIGN.CENTER}])
        add_text(slide, bx, base + 0.10, bw, 0.32,
                 [{"runs": [R(st["title"], 15, True, NAVY)], "align": PP_ALIGN.CENTER}])
    add_line_xy(slide, x - 0.12, base, x + w + 0.12, base, SUB, 1.2)


def concentric(slide, cx, cy, center_d, mid_d, outer_d, center_title,
               center_sub=None, icon=None, items=None, item_color=BLUE):
    """同心环：中心实心圆 + 一圈浅色环 + 一圈虚线外环；能力项排在左右两侧，
    用「胶囊标题 + 说明」贴着环，不放卡片。items 顺序：左上、左下、右上、右下。"""
    add_rect(slide, cx - outer_d / 2, cy - outer_d / 2, outer_d, outer_d,
             fill=None, line=MIST, line_w=1.0, shape=MSO_SHAPE.OVAL)
    sp = add_rect(slide, cx - mid_d / 2, cy - mid_d / 2, mid_d, mid_d,
                  fill=TINT2, line=SKY, line_w=1.2, shape=MSO_SHAPE.OVAL)
    set_dash(sp, "sysDash")
    add_rect(slide, cx - center_d / 2, cy - center_d / 2, center_d, center_d,
             fill=NAVY, shape=MSO_SHAPE.OVAL)
    if icon:
        add_icon(slide, icon, cx - 0.34, cy - 0.62, 0.68, white=True)
        add_text(slide, cx - center_d / 2, cy + 0.06, center_d, 0.34,
                 [{"runs": [R(center_title, 15, True, WHITE)], "align": PP_ALIGN.CENTER}])
        if center_sub:
            add_text(slide, cx - center_d / 2, cy + 0.40, center_d, 0.26,
                     [{"runs": [R(center_sub, 11, False, RGBColor(0xCF, 0xE2, 0xF8))],
                       "align": PP_ALIGN.CENTER}])
    else:
        add_text(slide, cx - center_d / 2, cy - 0.30, center_d, 0.60,
                 [{"runs": [R(center_title, 16, True, WHITE)], "align": PP_ALIGN.CENTER}],
                 anchor=MSO_ANCHOR.MIDDLE)
    if not items:
        return
    left = [it for it in items if it.get("side") == "L"]
    right = [it for it in items if it.get("side") != "L"]
    for group, side in ((left, "L"), (right, "R")):
        for i, it in enumerate(group):
            iy = it.get("y", 1.72 + i * 2.16)
            pw = max(1.70, tw(it["title"], 17, True) + 0.48)
            px = (0.55 if side == "L" else W - 0.55 - 3.10)
            tx = px if side == "L" else px + 3.10 - pw
            add_rect(slide, tx, iy, pw, 0.46, fill=TINT, radius=0.5)
            add_text(slide, tx, iy, pw, 0.46,
                     [{"runs": [R(it["title"], 17, True, item_color)],
                       "align": PP_ALIGN.CENTER}], anchor=MSO_ANCHOR.MIDDLE)
            align = PP_ALIGN.LEFT if side == "L" else PP_ALIGN.RIGHT
            add_text(slide, px, iy + 0.54, 3.10, 0.86,
                     [{"runs": [R(it["desc"], 14, False, SUB)], "align": align,
                       "line_spacing": 1.2}])


def hub_spoke(slide, cx, cy, d, center_title, center_sub=None, icon=None, items=None):
    """中心辐射：中心圆 + 四角卫星圆，细引线折到四角文字块；骨架自身不生成卡片，页面用白卡承托。
    items = [dict(title, desc, icon, pos='NW'/'NE'/'SW'/'SE')]。"""
    r = d / 2
    add_rect(slide, cx - r, cy - r, d, d, fill=NAVY, shape=MSO_SHAPE.OVAL)
    if icon:
        add_icon(slide, icon, cx - 0.34, cy - 0.50, 0.68, white=True)
        add_text(slide, cx - r, cy + 0.16, d, 0.34,
                 [{"runs": [R(center_title, 14, True, WHITE)], "align": PP_ALIGN.CENTER}])
        if center_sub:
            add_text(slide, cx - r, cy + 0.48, d, 0.24,
                     [{"runs": [R(center_sub, 11, False, RGBColor(0xCF, 0xE2, 0xF8))],
                       "align": PP_ALIGN.CENTER}])
    else:
        add_text(slide, cx - r, cy - 0.28, d, 0.56,
                 [{"runs": [R(center_title, 15, True, WHITE)], "align": PP_ALIGN.CENTER}],
                 anchor=MSO_ANCHOR.MIDDLE)
    if not items:
        return
    pos_map = {"NW": (-1, -1), "NE": (1, -1), "SW": (-1, 1), "SE": (1, 1)}
    for it in items:
        sx, sy = pos_map[it["pos"]]
        sat_x, sat_y = cx + sx * 2.52, cy + sy * 1.50
        sat_d = 0.86
        add_rect(slide, sat_x - sat_d / 2, sat_y - sat_d / 2, sat_d, sat_d,
                 fill=CARD, line=BLUE, line_w=1.2, shape=MSO_SHAPE.OVAL)
        if it.get("icon"):
            add_icon(slide, it["icon"], sat_x - 0.22, sat_y - 0.22, 0.44)
        import math
        ang = math.atan2(sat_y - cy, sat_x - cx)
        add_line_xy(slide, cx + math.cos(ang) * r, cy + math.sin(ang) * r,
                    sat_x - sx * 0.43, sat_y - sy * 0.43, MIST, 1.0)
        bx = 0.55 if sx < 0 else 10.00
        add_line_xy(slide, sat_x + sx * 0.43, sat_y, bx + (3.08 if sx < 0 else 0),
                    sat_y, MIST, 1.0)
        add_text(slide, bx, sat_y - 0.58, 3.08, 0.34,
                 [{"runs": [R(it["title"], 18, True, NAVY)],
                   "align": PP_ALIGN.LEFT if sx < 0 else PP_ALIGN.RIGHT}])
        add_text(slide, bx, sat_y - 0.18, 3.08, 0.80,
                 [{"runs": [R(it["desc"], 14, False, SUB)],
                   "align": PP_ALIGN.LEFT if sx < 0 else PP_ALIGN.RIGHT,
                   "line_spacing": 1.2}])


def layer_bands(slide, x, y, w, h, layers, gap=0.10, tag_w=2.15):
    """分层体系：全宽横带纵向堆叠，左端实色标签块，右侧白底分栏。
    与「一叠卡片」的区别：带与带通栏、无圆角、无投影，读的是一套系统。
    layers = [dict(tag, sub, color, cells=[(小标题, 说明)])]。"""
    n = len(layers)
    bh = (h - gap * (n - 1)) / n
    for i, L in enumerate(layers):
        by = y + i * (bh + gap)
        add_rect(slide, x, by, tag_w, bh, fill=L["color"], shape=MSO_SHAPE.RECTANGLE)
        add_text(slide, x + 0.22, by, tag_w - 0.34, bh,
                 [{"runs": [R(L["tag"], 15, True, WHITE)]},
                  {"runs": [R(L.get("sub", ""), 10, False, RGBColor(0xDC, 0xEB, 0xFA))]}],
                 anchor=MSO_ANCHOR.MIDDLE)
        add_rect(slide, x + tag_w, by, w - tag_w, bh, fill=CARD, shape=MSO_SHAPE.RECTANGLE)
        cells = L["cells"]
        m = len(cells)
        inner_w = w - tag_w - 0.36
        cw = (inner_w - 0.26 * (m - 1)) / m
        for j, (ct, cd) in enumerate(cells):
            cx = x + tag_w + 0.18 + j * (cw + 0.26)
            # 顶对齐：同层带内各格标题必须共基线，不因说明行数不同而上下浮动
            add_text(slide, cx, by + 0.14, cw, bh - 0.24,
                     [{"runs": [R(ct, 16, True, NAVY)], "space_after": 3},
                      {"runs": [R(cd, 14, False, SUB)], "line_spacing": 1.15}],
                     anchor=MSO_ANCHOR.TOP)
            if j > 0:
                vrule(slide, cx - 0.13, by + 0.16, bh - 0.32)


def vs_split(slide, left, right, vs_text="VS", split_x=None, top=1.30, bottom=6.92):
    """分屏对比：左白右浅蓝两块通栏版面，中间一条发丝线 + 橙色 VS 圆。
    是两种立场各占半张纸的骨架，不是预设的两张卡；页面用白卡承托。left/right = dict(title, en, items=[(num,title,desc)])。"""
    sx = split_x if split_x is not None else W / 2
    add_rect(slide, sx, top, W - sx, bottom - top, fill=TINT, shape=MSO_SHAPE.RECTANGLE)
    vrule(slide, sx, top, bottom - top, HAIR, 1.0)
    add_rect(slide, sx - 0.46, (top + bottom) / 2 - 0.46, 0.92, 0.92,
             fill=ORANGE, shape=MSO_SHAPE.OVAL)
    add_text(slide, sx - 0.46, (top + bottom) / 2 - 0.46, 0.92, 0.92,
             [{"runs": [R(vs_text, 13, True, WHITE)], "align": PP_ALIGN.CENTER}],
             anchor=MSO_ANCHOR.MIDDLE)
    for i, d in enumerate((left, right)):
        x0 = 0.70 if i == 0 else sx + 0.55
        w0 = 5.55 if i == 0 else 5.75
        add_text(slide, x0, 1.42, w0, 0.44, [{"runs": [R(d["title"], 23, True, NAVY)]}])
        add_text(slide, x0, 1.88, w0, 0.24, [{"runs": [R(d.get("en", ""), 9, False, MUTE)]}])
        hrule(slide, x0, 2.18, w0, NAVY, 1.0)
        for j, (num, t, desc) in enumerate(d["items"]):
            iy = 2.30 + j * 1.16
            add_text(slide, x0, iy - 0.06, 0.56, 0.36,
                     [{"runs": [R(num, 20, True, MIST)]}])
            add_text(slide, x0 + 0.58, iy - 0.06, w0 - 0.58, 0.34,
                     [{"runs": [R(t, 18, True, NAVY)]}])
            add_text(slide, x0 + 0.58, iy + 0.30, w0 - 0.66, 0.66,
                     [{"runs": [R(desc, 14, False, SUB)], "line_spacing": 1.18}])


def matrix_table(slide, x, y, w, h, first_col, cols, rows, dim_w=2.05,
                 head_fill=NAVY, highlight=None):
    """矩阵表：实色表头 + 发丝行线 + 首列浅底；骨架自身不生成白卡，页面用白卡承托。
    rows = [(维度, [值...])]；highlight 为要高亮的列序号（浅橙底）。"""
    m = len(cols)
    cw = (w - dim_w) / m
    head_h = 0.60
    add_rect(slide, x, y, dim_w, head_h, fill=TINT, shape=MSO_SHAPE.RECTANGLE)
    add_text(slide, x + 0.16, y, dim_w - 0.24, head_h,
             [{"runs": [R(first_col, 13, True, SUB)]}], anchor=MSO_ANCHOR.MIDDLE)
    for j, c in enumerate(cols):
        cx = x + dim_w + j * cw
        add_rect(slide, cx, y, cw, head_h,
                 fill=(ORANGE if j == highlight else head_fill), shape=MSO_SHAPE.RECTANGLE)
        add_text(slide, cx, y, cw, head_h,
                 [{"runs": [R(c, 16, True, WHITE)], "align": PP_ALIGN.CENTER}],
                 anchor=MSO_ANCHOR.MIDDLE)
    rh = (h - head_h) / len(rows)
    for i, (dim, vals) in enumerate(rows):
        ry = y + head_h + i * rh
        add_rect(slide, x, ry, dim_w, rh, fill=TINT, shape=MSO_SHAPE.RECTANGLE)
        add_text(slide, x + 0.16, ry, dim_w - 0.26, rh,
                 [{"runs": [R(dim, 15, True, NAVY)]}], anchor=MSO_ANCHOR.MIDDLE)
        for j, v in enumerate(vals):
            cx = x + dim_w + j * cw
            add_rect(slide, cx, ry, cw, rh,
                     fill=(TINT_OR if j == highlight else CARD), shape=MSO_SHAPE.RECTANGLE)
            add_text(slide, cx + 0.14, ry, cw - 0.24, rh,
                     [{"runs": [R(v, 14, False, SUB)], "line_spacing": 1.18}],
                     anchor=MSO_ANCHOR.MIDDLE)
        hrule(slide, x, ry + rh, w, HAIR, 0.75)
    for j in range(1, m):
        vrule(slide, x + dim_w + j * cw, y + head_h, h - head_h, HAIR, 0.75)
    add_line_xy(slide, x, y + h, x + w, y + h, NAVY, 1.5)


def card_flat(slide, x, y, w, h, fill=CARD):
    """轻卡（L1）：无边框、无投影，只靠白底浮在浅灰页面上；用于「需要一点点容器感」的场合。"""
    return add_rect(slide, x, y, w, h, fill=fill, line=None, radius=rr(w, h, R_CARD))


def card_tab(slide, x, y, w, h, tab, fill=NAVY, tab_w=1.55, tab_h=0.34):
    """标签卡（L3）：卡片顶部长出一个实色标签，标签压在卡沿上；用于需要「档案/标签」语气的并列单元。"""
    add_rect(slide, x, y, w, h, fill=CARD, line=HAIR, line_w=0.75, radius=rr(w, h, R_CARD))
    add_rect(slide, x + 0.20, y - tab_h + 0.03, tab_w, tab_h, fill=fill,
             radius=rr(tab_w, tab_h, 0.05))
    add_text(slide, x + 0.20, y - tab_h + 0.02, tab_w, tab_h,
             [{"runs": [R(tab, 12, True, WHITE)], "align": PP_ALIGN.CENTER}],
             anchor=MSO_ANCHOR.MIDDLE)
    return y


def card_color(slide, x, y, w, h, fill=NAVY):
    """色卡（L4）：整块实色反白，一页最多一块，用来压住一个核心结论/主推方案。"""
    return add_rect(slide, x, y, w, h, fill=fill, line=None, radius=rr(w, h, R_CARD))


def card_num(slide, x, y, w, h, num, fill=BLUE, d=0.58):
    """外挂编号卡：白卡左沿挂一枚数字方块，方块压在卡边上；用于并列方案，制造层次。"""
    add_rect(slide, x, y, w, h, fill=CARD, line=HAIR, line_w=0.75, radius=rr(w, h, R_CARD))
    add_rect(slide, x - d / 2, y + 0.22, d, d, fill=fill, radius=rr(d, d, 0.08))
    add_text(slide, x - d / 2, y + 0.21, d, d,
             [{"runs": [R(num, 15, True, WHITE)], "align": PP_ALIGN.CENTER}],
             anchor=MSO_ANCHOR.MIDDLE)


# ---------- 分区衬底单元（V1.2：白卡是默认底 + 演变）----------
PAD_MIN = 0.26   # 白卡内边距**最小值**；文字少、卡大时取 2–3 倍


def card_in(x, y, w, h, k=1, pad=PAD_MIN):
    """白卡内容区：返回 (ix, iy, iw, ih)，四边同口径。
    0.26in 是最小值；k=2 / k=3 即 2 倍 / 3 倍边距（内容少、卡留白多时用）。
    卡内所有坐标一律从这里起算，不要手写 x+PAD。"""
    p = pad * k
    return x + p, y + p, w - 2 * p, h - 2 * p


def card_head(slide, x, y, w, h, title, fill=NAVY, head_h=0.52, tsize=14,
              r=R_CARD, pad=PAD_MIN, sub=None):
    """彩色头部白卡（白卡的演变）：顶部一条实色头部（白字标题）+ 下方白底内容区。
    头部上圆下直，与卡同圆角；返回内容区 (ix, iy, iw, ih)，内容一律从这个矩形里排。
    头部用蓝阶；橙头只在特别强调时用（一页最多一处）。"""
    card(slide, x, y, w, h, r=r)
    add_rect(slide, x, y, w, head_h, fill=fill, line=None,
             shape=MSO_SHAPE.ROUND_2_SAME_RECTANGLE, radius=rr(w, head_h, r))
    add_text(slide, x + pad, y, w - 2 * pad, head_h,
             [{"runs": [R(title, tsize, True, WHITE)]}], anchor=MSO_ANCHOR.MIDDLE)
    if sub:
        add_text(slide, x + pad, y, w - 2 * pad, head_h,
                 [{"runs": [R(sub, max(9, tsize - 3), False, WHITE)],
                   "align": PP_ALIGN.RIGHT}], anchor=MSO_ANCHOR.MIDDLE)
    return x + pad, y + head_h + pad, w - 2 * pad, h - head_h - 2 * pad


def _pic_round(pic, r, w, h):
    """把图片的裁切框换成圆角矩形（等同 PowerPoint「裁剪为形状 → 圆角矩形」）。"""
    spPr = pic._element.spPr
    for tag in ("a:prstGeom", "a:custGeom"):
        for e in spPr.findall(qn(tag)):
            spPr.remove(e)
    geom = spPr.makeelement(qn("a:prstGeom"), {"prst": "roundRect"})
    av = geom.makeelement(qn("a:avLst"), {})
    av.append(av.makeelement(qn("a:gd"), {
        "name": "adj", "fmla": "val %d" % int(round(r / min(w, h) * 100000))}))
    geom.append(av)
    xfrm = spPr.find(qn("a:xfrm"))
    if xfrm is not None:
        xfrm.addnext(geom)
    else:
        spPr.insert(0, geom)
    return pic


def img_card(slide, path, x, y, w, h, r=R_CARD, shadow=True, focus=(0.5, 0.5)):
    """图片卡：图片本身做成卡片——圆角 + 轻投影，与白卡同一套圆角/阴影语言。
    用于需要独立边界的纯图片（图带/图墙单格、单张主图、证书）。
    图片带说明文字或配套内容时（注释不算），不要用本函数，用 card() 垫白底再放图。"""
    pic = img_cover(slide, path, x, y, w, h, focus)
    _pic_round(pic, r, w, h)
    if shadow:
        card_shadow(pic)
    return pic


def card_bg_image(slide, path, x, y, w, h, r=R_CARD, alpha=0.22,
                  anchor="right", focus=(0.5, 0.5), dpi=200):
    """卡内渐变透明底图（文字少、卡内留白特别多时做空间纹理）：
    图片裁到卡内、四角倒圆，再叠一条线性渐变透明——anchor 指**不透明的那一侧**，
    向另一侧渐变到 0，文字落在透明一侧不受干扰。
    底图只做空间纹理，不承担内容表达；一页最多一处；**必须在文字之前绘制**。
    传的是**要铺底图的矩形**：普通白卡传卡矩形；`card_head` 彩色头部卡传它返回的内容区矩形，
    不要盖住头部色带。"""
    from PIL import Image, ImageDraw, ImageChops
    import tempfile, hashlib
    im = Image.open(path).convert("RGB")
    tw, th = im.size
    target = w / h
    if tw / th > target:
        nw = int(th * target)
        left = max(0, min(tw - nw, int((tw - nw) * focus[0])))
        im = im.crop((left, 0, left + nw, th))
    else:
        nh = int(tw / target)
        top = max(0, min(th - nh, int((th - nh) * focus[1])))
        im = im.crop((0, top, tw, top + nh))
    pw, ph = max(2, int(w * dpi)), max(2, int(h * dpi))
    im = im.resize((pw, ph), Image.LANCZOS)
    if anchor in ("top", "bottom"):
        g = Image.linear_gradient("L").resize((pw, ph), Image.BILINEAR)
        if anchor == "top":
            g = g.transpose(Image.FLIP_TOP_BOTTOM)
    else:
        g = Image.linear_gradient("L").resize((ph, pw), Image.BILINEAR)
        g = g.transpose(Image.ROTATE_90 if anchor == "right" else Image.ROTATE_270)
    g = g.point(lambda v: int(255 * alpha * (v / 255.0) ** 1.5))
    mask = Image.new("L", (pw, ph), 0)
    ImageDraw.Draw(mask).rounded_rectangle(
        [0, 0, pw - 1, ph - 1], radius=max(1, int(r * dpi)), fill=255)
    im.putalpha(ImageChops.multiply(g, mask))
    cache_dir = os.path.join(tempfile.gettempdir(), "cec_imgcache")
    os.makedirs(cache_dir, exist_ok=True)
    key = hashlib.md5(
        f"bg|{path}|{w:.3f}|{h:.3f}|{r}|{alpha}|{anchor}|{focus}".encode("utf-8")
    ).hexdigest()[:10]
    out = os.path.join(cache_dir, f"bg_{key}.png")
    im.save(out)
    return slide.shapes.add_picture(out, Inches(x), Inches(y), Inches(w), Inches(h))


# ================= 通用页面 helper（V1.1 收编，原先散落在各 build 脚本）=================
# 收编原则：逻辑只留一份，页面级默认值（note 的 y/高度、ghost 的补白）用参数表达。

WM = os.path.join(_ASSETS, "wm")


def txt(slide, x, y, w, h, text, size, color=INK, bold=False,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, wrap=True, spacing=1.0):
    """纯文本框：\n 自动拆段，省去手写 paras/R 的样板。"""
    paras = [{"runs": [R(line, size, bold, color)], "align": align,
              "line_spacing": spacing} for line in text.split("\n")]
    return add_text(slide, x, y, w, h, paras, anchor=anchor, wrap=wrap)


def vtxt(slide, cx, cy, text, size, color=NAVY, bold=True):
    """原生东亚竖排（eaVert），不旋转文本框；四边内边距清零。"""
    hh = len(text) * size / 72 * 1.24
    tb = add_text(slide, cx - 0.19, cy - hh / 2, 0.38, hh,
                  [{"runs": [R(text, size, bold, color)], "align": PP_ALIGN.CENTER}],
                  anchor=MSO_ANCHOR.MIDDLE, wrap=False)
    bp = tb.text_frame._txBody.find(qn("a:bodyPr"))
    bp.set("vert", "eaVert")
    for ins in ("lIns", "tIns", "rIns", "bIns"):
        bp.set(ins, "0")
    return tb


def poly(slide, pts, fill, line=None, lw=0.75, shadow=False):
    """任意多边形（自由形，原生可编辑）。fill=None 透明，line=None 无描边。"""
    fb = slide.shapes.build_freeform(Inches(pts[0][0]), Inches(pts[0][1]))
    fb.add_line_segments([(Inches(a), Inches(b)) for a, b in pts[1:]], close=True)
    sp = fb.convert_to_shape()
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid(); sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line; sp.line.width = Pt(lw)
    sp.shadow.inherit = False
    if shadow:
        card_shadow(sp)
    return sp


def rpoly(slide, pts, fill, line=None, lw=0.75, shadow=False, r=0.08, seg=4):
    """圆角多边形：逐顶点二次贝塞尔倒角，输出【单个】自由形，不会像折线弧那样断成多截。
    倒角距离自动收缩到相邻边长的 45%（尖角/短边不会过切），r 为理想圆角半径(in)。"""
    n = len(pts)
    out = []
    for i in range(n):
        x, y = pts[i]
        px, py = pts[i - 1]
        nx, ny = pts[(i + 1) % n]
        l1 = math.hypot(x - px, y - py) or 1e-6
        l2 = math.hypot(nx - x, ny - y) or 1e-6
        d = min(r, l1 * 0.45, l2 * 0.45)
        a = (x - (x - px) / l1 * d, y - (y - py) / l1 * d)
        b = (x + (nx - x) / l2 * d, y + (ny - y) / l2 * d)
        out.append(a)
        for k in range(1, seg):
            t = k / seg
            out.append(((1 - t) ** 2 * a[0] + 2 * (1 - t) * t * x + t * t * b[0],
                        (1 - t) ** 2 * a[1] + 2 * (1 - t) * t * y + t * t * b[1]))
        out.append(b)
    clean = [out[0]]
    for q in out[1:]:
        if abs(q[0] - clean[-1][0]) > 1e-4 or abs(q[1] - clean[-1][1]) > 1e-4:
            clean.append(q)
    if len(clean) > 3 and abs(clean[0][0] - clean[-1][0]) < 1e-4 \
            and abs(clean[0][1] - clean[-1][1]) < 1e-4:
        clean.pop()
    return poly(slide, clean, fill, line=line, lw=lw, shadow=shadow)


def trap(slide, cx, y, w_top, w_bot, h, fill):
    """梯形：沙漏层、金字塔层、漏斗层共用。"""
    return poly(slide, [(cx - w_top / 2, y), (cx + w_top / 2, y),
                        (cx + w_bot / 2, y + h), (cx - w_bot / 2, y + h)], fill)


def ring(slide, cx, cy, d, thick, fill):
    """环形轨道。∞ 双环务必让圆心距 < 外径，否则读成两个分离的圆。"""
    sp = add_rect(slide, cx - d / 2, cy - d / 2, d, d, fill=fill, shape=MSO_SHAPE.DONUT)
    sp.adjustments[0] = thick / d
    return sp


def node(slide, cx, cy, d, text, size=15, fill=CARD, edge=BLUE, tcolor=NAVY):
    """圆形编号节点。"""
    add_rect(slide, cx - d / 2, cy - d / 2, d, d, fill=fill, line=edge, line_w=1.2,
             shape=MSO_SHAPE.OVAL)
    txt(slide, cx - d / 2, cy - d / 2 - 0.01, d, d, text, size, tcolor, True,
        PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, wrap=False)


def pill(slide, cx, cy, w, text, size=14, fill=CARD, edge=BLUE, tcolor=NAVY, h=0.44):
    """胶囊标签。源稿里绝大多数圆角矩形是它，不是卡片。"""
    add_rect(slide, cx - w / 2, cy - h / 2, w, h, fill=fill, line=edge, line_w=1.0, radius=0.5)
    txt(slide, cx - w / 2, cy - h / 2 - 0.01, w, h, text, size, tcolor, True,
        PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, wrap=False)


def ghost_c(slide, cx, y, text, size, color=NAVY, alpha=5, h=None, pad=0.30):
    """居中幽灵巨字。垫底时至少露出 70% 字高，且不得压正文。"""
    w = tw(text, size, True) + pad
    hh = h or size / 72 * 1.30
    return ghost_text(slide, cx - w / 2, y, w, hh, text, size, color, alpha)


def note(slide, text, y=6.72, size=10.5, max_h=0.26, spacing=1.15, x=ML, w=CW):
    """页脚上方的来源/口径注。高度自动避让页脚线（y+h ≤ 7.00）。"""
    return txt(slide, x, y, w, min(max_h, 7.00 - y), text, size, MUTE, False,
               spacing=spacing)


def demo_tag(slide, y=1.24):
    """「版式示意」角标：数据为示意而非真实值时必须挂。"""
    add_rect(slide, 11.15, y, 1.63, 0.34, fill=TINT_OR, radius=0.5)
    txt(slide, 11.15, y - 0.01, 1.63, 0.34, "版式示意", 11, ORANGE2, True,
        PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, wrap=False)


def wm_icon(slide, name, x, y, d, color):
    """浅色水印图标：按 alpha 重染线性图标，补卡片底部留白。结果缓存到 assets/wm。"""
    from PIL import Image
    os.makedirs(WM, exist_ok=True)
    dst = os.path.join(WM, "%s_%02X%02X%02X.png" % (name, color[0], color[1], color[2]))
    if not os.path.exists(dst):
        im = Image.open(os.path.join(ICONS, name + ".png")).convert("RGBA")
        px = im.load()
        for j in range(im.height):
            for i in range(im.width):
                px[i, j] = (color[0], color[1], color[2], px[i, j][3])
        im.save(dst)
    return slide.shapes.add_picture(dst, Inches(x), Inches(y), Inches(d), Inches(d))


def outline_numeral(slide, cx, cy, ch, height_in, levels, colors, lw=1.5, px=900):
    """等距空心巨字：字形掩膜 → 距离场 → 逐级等值轮廓 → 原生自由形描边。
    缩放副本做不出平行轮廓（笔画粗细随缩放、碗部挤在一起），必须走距离场。
    levels 为英寸偏移，如 [0, 0.09, 0.18, 0.27]；colors 建议 NAVY/BLUE/SKY/MIST。
    依赖 cv2 + numpy + PIL。"""
    import cv2, numpy as np
    from PIL import Image, ImageDraw, ImageFont
    fp = _find_font(True) or _find_font(False)
    if not fp:
        raise FileNotFoundError(
            "outline_numeral: 未找到 MiSans 字体，请安装字体或设置 CECPPT_FONT_REG / CECPPT_FONT_BOLD")
    img = Image.new("L", (px * 2, px * 2), 0)
    ImageDraw.Draw(img).text((px // 2, px // 2), ch,
                             font=ImageFont.truetype(fp, px), fill=255)
    a = np.array(img)
    ys, xs = np.nonzero(a > 128)
    glyph = (a[ys.min():ys.max() + 1, xs.min():xs.max() + 1] > 128).astype("uint8")
    gh, gw = glyph.shape
    sc = height_in / gh
    dist = cv2.distanceTransform(glyph, cv2.DIST_L2, 5)
    made = []
    for lv, col in zip(levels, colors):
        m = (dist >= max(1, int(round(lv / sc)))).astype("uint8")
        if not m.any():
            continue
        res = cv2.findContours(m, cv2.RETR_CCOMP, cv2.CHAIN_APPROX_SIMPLE)
        cnts = res[0] if len(res) == 2 else res[1]
        for c in cnts:
            c = cv2.approxPolyDP(c, 1.2, True).reshape(-1, 2)
            if len(c) < 3:
                continue
            pts = [(cx + (float(a_) - gw / 2) * sc, cy + (float(b_) - gh / 2) * sc)
                   for a_, b_ in c]
            made.append(poly(slide, pts, None, col, lw))
    return made


# ---------------- 原生表格（V1.1-R7，2026-12-13） ----------------
# 用户拍板：「只有大量数据表单的时候优先用原生表格。表头深蓝，
# 下面是浅蓝和白色交替的底纹。」产出 a:tbl 真表格，双击可改行改列、可粘数据。
# 表格没有圆角属性，圆角外观由外层白卡提供；不要再用形状拼表。
def _tbl_borders(cell, sides, color=HAIR, pt=0.75):
    """重写单元格的四条边：sides 取 'LRTB' 的子集，其余边显式 noFill。
    必须按 schema 顺序（L→R→T→B）插在 fill 之前，否则 PowerPoint 判文件异常。
    2026-12-14 用户拍板：表格左右外侧不要黑线——未设置的边若不写 noFill，
    会继承主题默认黑边（去掉 tableStyleId 后尤其明显），因此一律显式置空。"""
    tcPr = cell._tc.get_or_add_tcPr()
    for e in list(tcPr):
        if e.tag in (qn('a:lnL'), qn('a:lnR'), qn('a:lnT'), qn('a:lnB')):
            tcPr.remove(e)
    idx = len(tcPr)
    for i, ch in enumerate(list(tcPr)):
        if ch.tag in (qn('a:solidFill'), qn('a:noFill')):
            idx = i
            break
    for edge in 'LRTB':
        ln = tcPr.makeelement(qn('a:ln' + edge),
                              {'w': str(int(pt * 12700)), 'cap': 'flat',
                               'cmpd': 'sng', 'algn': 'ctr'})
        if edge in sides:
            sf = ln.makeelement(qn('a:solidFill'), {})
            sf.append(sf.makeelement(qn('a:srgbClr'), {'val': str(color)}))
            ln.append(sf)
            ln.append(ln.makeelement(qn('a:prstDash'), {'val': 'solid'}))
        else:
            ln.append(ln.makeelement(qn('a:noFill'), {}))
        tcPr.insert(idx, ln)
        idx += 1


def table(slide, x, y, colw, rows, head=True, rh=0.44, hh=0.52, fs=13, hfs=13,
          aligns=None, head_align=None, head_fill=NAVY, band=None,
          line=HAIR, pad=0.10, bold_col0=True, first_col_color=INK,
          name=None):
    """原生表格。colw=列宽（英寸）列表；rows=行列表，首行为表头；
    aligns：每列对齐 'l'/'c'/'r'，默认首列左、其余左；band=(浅蓝, 白) 交替底。
    行高只为下限——PowerPoint 会按字号自动撑高，页面排布要按 hh+rh*(n-1) 预留。"""
    n_r, n_c = len(rows), len(colw)
    if any(len(r) != n_c for r in rows):
        raise ValueError("table: 每行列数必须等于 len(colw)")
    band = band or (TINT, WHITE)
    total_h = (hh if head else rh) + rh * (n_r - 1 if head else n_r)
    gf = slide.shapes.add_table(n_r, n_c, Inches(x), Inches(y),
                                Inches(sum(colw)), Inches(total_h))
    gf.name = name or "Table"
    tbl = gf.table
    tbl.first_row = False
    tbl.horz_banding = False
    tblPr = tbl._tbl.tblPr
    for e in tblPr.findall(qn('a:tableStyleId')):
        tblPr.remove(e)          # 去掉主题表样式，避免自带边框/底纹盖住品牌色
    for j, w in enumerate(colw):
        tbl.columns[j].width = Inches(w)
    for i in range(n_r):
        tbl.rows[i].height = Inches(hh if (head and i == 0) else rh)
    AMAP = {'l': PP_ALIGN.LEFT, 'c': PP_ALIGN.CENTER, 'r': PP_ALIGN.RIGHT}
    aligns = aligns or ['l'] * n_c
    for i, row in enumerate(rows):
        is_head = head and i == 0
        for j, val in enumerate(row):
            cell = tbl.cell(i, j)
            cell.margin_left = Inches(pad)
            cell.margin_right = Inches(pad)
            cell.margin_top = Inches(0.02)
            cell.margin_bottom = Inches(0.02)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if is_head:
                cell.fill.fore_color.rgb = head_fill
            else:
                cell.fill.fore_color.rgb = band[(i - (1 if head else 0)) % 2]
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            al = (head_align or aligns)[j] if is_head else aligns[j]
            p.alignment = AMAP[al]
            r = p.add_run()
            r.text = str(val)
            if is_head:
                set_font(r, hfs, True, WHITE)
            elif bold_col0 and j == 0:
                set_font(r, fs, True, first_col_color)
            else:
                set_font(r, fs, False, SUB)
            if is_head:
                # 表头补竖边（同色 0.9pt）：相邻深色填充在 1400px 渲染下会留 1px 抗锯齿缝
                _tbl_borders(cell, 'RBT' if j < n_c - 1 else 'BT', head_fill, 0.9)
            else:
                _tbl_borders(cell, 'RB' if j < n_c - 1 else 'B', line, 0.75)
    return gf
