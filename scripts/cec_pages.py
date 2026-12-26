#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""cec_pages · 高保真复刻骨架库（V1.1-R5，2026-12-13）

来源：《版式学习4》P47/P27/P33/P50/P32/P34/P42/P44 逐形状量取后复刻。
口径：几何/比例/层级/装饰贴原稿；色彩/字体/白卡底/圆角/保护区守中电港硬规范。
每个函数 = 一个整页骨架：内容以参数传入，几何为模块内常量。
调用前由调用方保证 sys.path（先技能 scripts/ 后工程目录），本模块直接 import cec_lib。

页型清单：
  strategy_house   战略屋（屋顶+檐口+希腊柱+地基+左竖标签）   原 P47
  formula_tree     公式拆解树（药丸公式+折线+双容器+圆节点）  原 P27
  kiss_review      KISS 复盘（四瓣凹口圆+十字轴+八卡+总结）   原 P33
  pillar_peaks     三尖顶柱（五边形尖顶+加深标题条+透视底座） 原 P50
  fishbone_dual    双向鱼骨（上橙下蓝双半箭+六骨+总结列）     原 P32
  behavior_formula 行为公式（五圆+运算符+胶囊框+装饰弧）     原 P34
  gantt_arrows     箭头甘特（时间轴带+刻度+泳道箭段+幽灵编号）原 P42
  kpi_breakdown    KPI 拆解（KPI 带三指标+四列记录卡）        原 P44

V2.1 收编（2026-12-26，来源 examples/replica3_study/build_replica3.py）：
  dashboard_grid   数据看板（KPI 带 + 2–6 图表卡栅格）        A9
  donut_split      占比页（左 N 条解读 + 右环形占比）        A6 变体
  hex_ecosystem    六边形蜂窝生态（正六边形栅格 + 中心块）    F6
  group_rail       分组轨归并（组名 + 圆角竖轨 + 编号条目）  B7
  radar_profile    雷达画像（顶部指标 + 雷达 + 阶梯）        C12
  calendar_plan    日历排期（月列栅格 + 项目条 + 规划卡）    B12

收编口径（**不是整页模版**）：固定的是「用什么组织结构承载这类关系」；
数据全部参数化，几何按可用区现算，条数变化时栅格/轨高/行距自动重排；
不写死任何示例文案与示例条数。配套图表/单形小件：chart_donut / chart_column /
chart_bar / chart_area / legend_chips / legend_row / hexagon / hex_metrics / radar。

约定：
- 颜色参数用字符串键 'navy'/'blue'/'sky'/'ink'/'orange'，内部 dict 映射，
  禁止对 RGBColor 做 is/== 身份分支。
- 幽灵编号/数字允许按列多处（复刻骨架惯例），但不得压正文阅读区。
- 正文多行文案由调用方按语义手动断行（\\n），避免自动换行断在词中间。
"""
import math
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.oxml.ns import qn
from lxml import etree
from cec_lib import (header, footer, card, card_title, txt, add_text, R, tw, mark_y,
                     add_rect, poly, rpoly, add_icon, add_line_xy, vrule, hrule,
                     ghost_text, set_dash, card_shadow, fill_alpha,
                     CW, ML, W, INK, SUB, MUTE, NAVY, BLUE, SKY,
                     MIST, ORANGE, ORANGE2, TINT, TINT2, TINT_OR, HAIR, WHITE, CARD,
                     rr, R_BOX)

CK = {'navy': NAVY, 'blue': BLUE, 'sky': SKY, 'mist': MIST, 'ink': INK,
      'orange': ORANGE, 'orange2': ORANGE2, 'mute': MUTE, 'sub': SUB,
      'tint': TINT, 'tint2': TINT2, 'tint_or': TINT_OR, 'hair': HAIR,
      'white': WHITE, 'card': CARD}

# 收编页型用的补充纯色（都在蓝阶/灰阶内，不新增色相）
SOFT = RGBColor(0xD5, 0xE5, 0xF8)      # 内圈六边形：蓝阶浅底
PALE = RGBColor(0xED, 0xF1, 0xF6)      # 浅网格线
GRIDC = RGBColor(0xDD, 0xE5, 0xEF)     # 雷达网格（在白卡上要看得见）
RING_BG = RGBColor(0xE6, 0xEC, 0xF3)   # 环形「未完成」段


# ── 共享 helper ─────────────────────────────────────────────
def _rp(s, pts, fill, r=0.08):
    """圆角多边形薄封装。全局规则：图形不得出现尖角，凡 poly 出的尖角形状一律改这里。
    例外：希腊柱（45° 切角轮廓，逐点倒圆会糊成气泡）、扇形圆心支点。"""
    return rpoly(s, pts, fill, r=r)


def _rect(s, x, y, w, h, fill, r=None):
    if r is None:
        return add_rect(s, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE)
    return add_rect(s, x, y, w, h, fill, radius=rr(w, h, r))


def _pill(s, x, y, w, h, fill, text, size=18, tcolor=WHITE):
    add_rect(s, x, y, w, h, fill, radius=0.5)
    txt(s, x, y, w, h, text, size, tcolor, True,
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def _op(s, cx, cy, kind, d=0.40, color=MUTE, weight=4.0):
    """运算符 = − × + ，线段画法，避免符号字体差异。"""
    t = 0.055
    if kind == '=':
        for dy in (-0.075, 0.075):
            _rect(s, cx - d / 2, cy + dy - t / 2, d, t, color)
    elif kind in ('-', '+'):
        _rect(s, cx - d / 2, cy - t / 2, d, t, color)
        if kind == '+':
            _rect(s, cx - t / 2, cy - d / 2, t, d, color)
    else:
        L = d * 0.92
        for ang in (45, -45):
            a = math.radians(ang)
            add_line_xy(s, cx - L / 2 * math.cos(a), cy - L / 2 * math.sin(a),
                        cx + L / 2 * math.cos(a), cy + L / 2 * math.sin(a),
                        color=color, weight=weight)


def _arc_line(s, cx, cy, r, a0, a1, color, lw=1.0, n=28):
    """【已废弃】折线近似弧：28 段会变成 28 个独立形状，在 PPT 里看着断成多截。
    画弧一律用 _arc_shape。保留此函数只为不再依赖它的老脚本不报错。"""
    prev = None
    for i in range(n + 1):
        a = math.radians(a0 + (a1 - a0) * i / n)
        p = (cx + r * math.cos(a), cy + r * math.sin(a))
        if prev:
            add_line_xy(s, prev[0], prev[1], p[0], p[1], color=color, weight=lw)
        prev = p


def _arc_shape(s, cx, cy, r, a0, a1, color, lw=1.0, ry=None):
    """真圆弧：单个 ARC 预设形状，可在 PPT 里直接拖拽改，不会断成多截。
    角度用屏幕度数（0=右、90=下）。adjustments 归一化系数＝60000/100000=0.6，
    且终止角必须落在 0–360，超过 360 会被截成 359.99° 导致只画 90°。"""
    sp = s.shapes.add_shape(MSO_SHAPE.ARC, Inches(cx - r), Inches(cy - r),
                            Inches(2 * r), Inches(2 * (ry if ry else r)))
    sp.adjustments[0] = a0 * 0.6
    sp.adjustments[1] = (a1 % 360) * 0.6
    sp.fill.background()
    sp.line.color.rgb = color
    sp.line.width = Pt(lw)
    sp.shadow.inherit = False
    return sp


def _arrow_band(s, x, y, w, h, fill, kind='home', adj=0.24, r=0.07):
    """箭带（homePlate / chevron），用圆角多边形自绘：预设形状的尖端是尖角，不符规范。
    adj = 箭头进深占带宽比例；kind='home' 平尾尖头，'chevron' 凹尾尖头。"""
    hd = h * adj   # 与预设形状的 adj 语义一致：箭尖进深 = adj × 带宽
    if kind == 'home':
        pts = [(x, y), (x + w - hd, y), (x + w, y + h / 2),
               (x + w - hd, y + h), (x, y + h)]
    else:
        pts = [(x, y), (x + w - hd, y), (x + w, y + h / 2),
               (x + w - hd, y + h), (x, y + h), (x + hd, y + h / 2)]
    return _rp(s, pts, fill, r=r)


def _bullet(s, x, y, col, d=0.055):
    _rect(s, x, y, d, d, col)


def _tint_bottom(s, x, y, w, h, tint, r=0.10):
    """卡内下半浅底：下两角随外卡圆角、上两角直角。
    坑：直角矩形盖住卡底会露白边；ROUND_2_SAME_RECTANGLE + rot180 解决。"""
    sp = s.shapes.add_shape(MSO_SHAPE.ROUND_2_SAME_RECTANGLE,
                            Inches(x), Inches(y), Inches(w), Inches(h))
    sp.fill.solid(); sp.fill.fore_color.rgb = tint
    sp.line.fill.background(); sp.shadow.inherit = False
    try:
        sp.adjustments[0] = rr(w, h, r); sp.adjustments[1] = 0.0
    except Exception:
        pass
    sp.rotation = 180
    return sp


def _tint_top(s, x, y, w, h, tint, r=0.10):
    """卡内上半色条：上两角随外卡圆角、下两角直角。"""
    sp = s.shapes.add_shape(MSO_SHAPE.ROUND_2_SAME_RECTANGLE,
                            Inches(x), Inches(y), Inches(w), Inches(h))
    sp.fill.solid(); sp.fill.fore_color.rgb = tint
    sp.line.fill.background(); sp.shadow.inherit = False
    try:
        sp.adjustments[0] = rr(w, h, r); sp.adjustments[1] = 0.0
    except Exception:
        pass
    return sp


def _sector(s, cx, cy, R, a0, a1, fill, inset=1.2):
    """象限扇形，角度内缩造白缝；屏幕坐标 y 向下。"""
    a0, a1 = math.radians(a0 + inset), math.radians(a1 - inset)
    pts = [(cx, cy)]
    n = 26
    for i in range(n + 1):
        a = a0 + (a1 - a0) * i / n
        pts.append((cx + R * math.cos(a), cy + R * math.sin(a)))
    return _rp(s, pts, fill, r=0.05)


def _axis_arrow(s, x1, y1, x2, y2, color, thick=0.075, head=0.17, arrow=True):
    """细长五边形轴箭头；arrow=False 只画杆（整轴只允许一端有头）。"""
    dx, dy = x2 - x1, y2 - y1
    L = math.hypot(dx, dy)
    ux, uy = dx / L, dy / L
    px, py = -uy, ux
    if not arrow:
        return _rp(s, [(x1 + px * thick / 2, y1 + py * thick / 2),
                       (x2 + px * thick / 2, y2 + py * thick / 2),
                       (x2 - px * thick / 2, y2 - py * thick / 2),
                       (x1 - px * thick / 2, y1 - py * thick / 2)], color, r=0.05)
    bx, by = x2 - ux * head, y2 - uy * head
    return _rp(s, [(x1 + px * thick / 2, y1 + py * thick / 2),
                   (bx + px * thick / 2, by + py * thick / 2),
                   (bx + px * head * 0.62, by + py * head * 0.62),
                   (x2, y2),
                   (bx - px * head * 0.62, by - py * head * 0.62),
                   (bx - px * thick / 2, by - py * thick / 2),
                   (x1 - px * thick / 2, y1 - py * thick / 2)], color, r=0.05)


# ── P47 战略屋 ──────────────────────────────────────────────
def strategy_house(s, title, kicker, roof, eaves, cols, base, labels,
                   page=None, total=None):
    """roof=(两行文字)；eaves=[(主,副)×2]；cols=[(icon,名,[4条])×3]；
    base=(主,副)；labels=[(数字,词)×3] 对应檐口/柱/地基。"""
    header(s, title, kicker)
    card(s, ML, 1.30, CW, 5.62)
    LX, LW = 0.78, 1.20
    BX, BW = 2.10, 10.42
    ROOF_Y, ROOF_H = 1.50, 0.82
    EAVE_Y, EAVE_H = 2.36, 0.60
    COL_Y, COL_H = 3.02, 2.98
    BASE_Y, BASE_H = 6.06, 0.60

    _rp(s, [(BX, ROOF_Y + ROOF_H), (BX + BW / 2, ROOF_Y),
            (BX + BW, ROOF_Y + ROOF_H)], NAVY, r=0.12)
    txt(s, BX + 2.9, ROOF_Y + 0.30, BW - 5.8, 0.48, '\n'.join(roof), 13, WHITE,
        True, align=PP_ALIGN.CENTER, spacing=1.14)

    GAP = 0.10
    EW = (BW - GAP) / 2
    for i, (t1, t2) in enumerate(eaves):
        ex = BX + i * (EW + GAP)
        _rect(s, ex, EAVE_Y, EW, EAVE_H, BLUE)
        txt(s, ex + 0.2, EAVE_Y + 0.08, EW - 0.4, 0.24, t1, 13, WHITE, True,
            align=PP_ALIGN.CENTER)
        txt(s, ex + 0.2, EAVE_Y + 0.33, EW - 0.4, 0.22, t2, 9.5, WHITE,
            align=PP_ALIGN.CENTER)

    COLW, INSET, HH, CUT = 3.28, 0.223, 0.44, 0.13
    CGAP = (BW - 3 * COLW) / 2
    for i, (ic, name, items) in enumerate(cols):
        cx = BX + i * (COLW + CGAP)
        Wc, Hc, s_, hh, c, c2 = COLW, COL_H, INSET, HH, CUT, 0.09
        # 希腊柱：外凸角切 c、内凹角切 c2，不留直角硬边
        rel = [(0, 0), (Wc, 0), (Wc, hh - c), (Wc - c, hh),
               (Wc - s_ + c2, hh), (Wc - s_, hh + c2),
               (Wc - s_, Hc - hh - c2), (Wc - s_ + c2, Hc - hh),
               (Wc - c, Hc - hh), (Wc, Hc - hh + c), (Wc, Hc),
               (0, Hc), (0, Hc - hh + c), (c, Hc - hh),
               (s_ - c2, Hc - hh), (s_, Hc - hh - c2),
               (s_, hh + c2), (s_ - c2, hh), (c, hh), (0, hh - c)]
        # 希腊柱保留 20 顶点 45° 切角轮廓：逐点倒圆会糊成气泡，切角本身即圆角过渡
        poly(s, [(cx + a, COL_Y + b) for a, b in rel], NAVY)
        add_icon(s, ic, cx + Wc / 2 - 0.19, COL_Y + 0.52, 0.38, white=True)
        txt(s, cx + INSET, COL_Y + 1.00, Wc - 2 * INSET, 0.28, name, 16, WHITE,
            True, align=PP_ALIGN.CENTER)
        for k, it in enumerate(items):
            txt(s, cx + INSET, COL_Y + 1.44 + k * 0.28, Wc - 2 * INSET, 0.24,
                it, 11, WHITE, align=PP_ALIGN.CENTER)

    _rect(s, BX, BASE_Y, BW, BASE_H, INK)
    txt(s, BX + 0.3, BASE_Y + 0.08, BW - 0.6, 0.24, base[0], 13, WHITE, True,
        align=PP_ALIGN.CENTER)
    txt(s, BX + 0.3, BASE_Y + 0.33, BW - 0.6, 0.22, base[1], 9.5, WHITE,
        align=PP_ALIGN.CENTER)

    for (num, word), ly, lh in zip(labels, (EAVE_Y, COL_Y, BASE_Y),
                                   (EAVE_H, COL_H, BASE_H)):
        _rect(s, LX, ly, LW, lh, TINT2, r=R_BOX)
        cy = ly + lh / 2
        txt(s, LX + 0.10, cy - 0.21, 0.34, 0.42, num, 24, ORANGE, True)
        txt(s, LX + 0.44, cy - 0.12, LW - 0.50, 0.28, word, 11.5, INK, True)
    if page is not None:
        footer(s, page, total)


# ── P27 公式拆解树 ──────────────────────────────────────────
def formula_tree(s, title, kicker, pills, left, right, page=None, total=None):
    """pills=[3 药丸文字]；left=(圆文字, 图标, 标题, [5条])；
    right=([3 圆文字], [(图标, 标题, [3-4条])×4])。"""
    header(s, title, kicker)
    card(s, ML, 1.30, CW, 1.16)
    PY, PH, PW = 1.50, 0.76, 2.642
    px = [1.383, 5.346, 9.308]
    for x0, t, col in zip(px, pills, (INK, ORANGE, NAVY)):
        _pill(s, x0, PY, PW, PH, col, t, 19)
    _op(s, (px[0] + PW + px[1]) / 2, PY + PH / 2, '=')
    _op(s, (px[1] + PW + px[2]) / 2, PY + PH / 2, '×')

    LY, LH = 2.72, 4.24
    LXC, LWC = ML, 2.60
    RXC, RWC = 3.99, 8.79
    SPLIT = 4.26
    card(s, LXC, LY, LWC, LH)
    card(s, RXC, LY, RWC, LH)
    for cx0, cw0, tint in ((LXC, LWC, TINT_OR), (RXC, RWC, TINT2)):
        _tint_bottom(s, cx0 + 0.012, SPLIT, cw0 - 0.024, LY + LH - SPLIT - 0.012, tint)
    for x_from, x_to, col in ((px[1] + PW / 2, LXC + LWC / 2, ORANGE),
                              (px[2] + PW / 2, RXC + RWC / 2, NAVY)):
        ymid = 2.59
        add_line_xy(s, x_from, PY + PH, x_from, ymid, color=col, weight=1.4)
        add_line_xy(s, x_from, ymid, x_to, ymid, color=col, weight=1.4)
        add_line_xy(s, x_to, ymid, x_to, LY, color=col, weight=1.4)

    D, NY = 1.17, 2.93
    lc = LXC + LWC / 2
    add_rect(s, lc - D / 2, NY, D, D, ORANGE, shape=MSO_SHAPE.OVAL)
    txt(s, lc - D / 2, NY, D, D, left[0], 15, WHITE, True,
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, spacing=1.10)
    rnodes, rcols = right
    rcenters = [5.643 + D / 2, 7.797 + D / 2, 9.95 + D / 2]
    for cc, lab in zip(rcenters, rnodes):
        add_rect(s, cc - D / 2, NY, D, D, NAVY, shape=MSO_SHAPE.OVAL)
        txt(s, cc - D / 2, NY, D, D, lab, 15, WHITE, True,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    mx = (LXC + LWC + RXC) / 2
    _op(s, mx, NY + D / 2, '×', d=0.34)
    _op(s, mx, 5.83, '×', d=0.34)

    add_icon(s, left[1], lc - 0.13, 4.58, 0.26)
    txt(s, LXC + 0.10, 5.02, LWC - 0.20, 0.30, left[2], 14, ORANGE2, True,
        align=PP_ALIGN.CENTER)
    for k, it in enumerate(left[3]):
        txt(s, LXC + 0.10, 5.42 + k * 0.28, LWC - 0.20, 0.24, it, 11, SUB,
            align=PP_ALIGN.CENTER)

    colw = RWC / 4
    for i, (ic, t, items) in enumerate(rcols):
        cc = RXC + colw * (i + 0.5)
        if i:
            vrule(s, RXC + colw * i, 4.56, 2.10, color=HAIR)
        add_icon(s, ic, cc - 0.13, 4.58, 0.26)
        txt(s, cc - colw / 2 + 0.08, 5.02, colw - 0.16, 0.30, t, 14, NAVY, True,
            align=PP_ALIGN.CENTER)
        for k, it in enumerate(items):
            txt(s, cc - colw / 2 + 0.08, 5.42 + k * 0.28, colw - 0.16, 0.24,
                it, 11, SUB, align=PP_ALIGN.CENTER)
    if page is not None:
        footer(s, page, total)


# ── P33 KISS 复盘 ───────────────────────────────────────────
def kiss_review(s, title, kicker, blocks, quads, corners, summary,
                page=None, total=None):
    """blocks=[(标题, 色键, [2 段手动断行文案])×8]，序：上排左→右、下排左→右；
    quads=[(大字母, 小字)×4] 序 K/I/S/S；corners=[4 角标签]；summary=[3 段]。"""
    header(s, title, kicker)
    TOP, BOT, CH, R2Y = 1.36, 6.08, 2.16, 3.92
    LWc = 2.05
    xs = [ML, 2.70, 8.52, 10.76]
    CXc, CWc = 4.88, 3.51
    cx, cy = CXc + CWc / 2, (TOP + BOT) / 2
    R = 1.31

    pos = [(xs[0], TOP), (xs[1], TOP), (xs[2], TOP), (xs[3], TOP),
           (xs[0], R2Y), (xs[1], R2Y), (xs[2], R2Y), (xs[3], R2Y)]
    for (bx, by), (t, ck, paras) in zip(pos, blocks):
        col = CK[ck]
        card(s, bx, by, LWc, CH)
        top_row = (by == TOP)
        ry = by + 0.14 if top_row else by + CH - 0.15
        _rect(s, bx + 0.16, ry, LWc - 0.32, 0.055, col)
        txt(s, bx + 0.16, by + 0.32, LWc - 0.32, 0.28, t, 14, INK, True)
        yy = by + 0.72
        for p in paras:
            txt(s, bx + 0.16, yy, LWc - 0.32, 0.62, p, 11, SUB, spacing=1.22)
            yy += 0.62

    card(s, CXc, TOP, CWc, BOT - TOP)
    _axis_arrow(s, ML, cy, cx - R - 0.10, cy, MUTE, arrow=False)
    _axis_arrow(s, cx + R + 0.10, cy, W - ML, cy, MUTE)
    _axis_arrow(s, cx, BOT - 0.14, cx, cy + R + 0.10, MUTE, arrow=False)
    _axis_arrow(s, cx, cy - R - 0.10, cx, TOP + 0.14, MUTE)
    add_rect(s, cx - 1.45, cy - 1.45, 2.90, 2.90, None, line=HAIR, line_w=1.0,
             shape=MSO_SHAPE.OVAL)
    qcols = (NAVY, BLUE, ORANGE, INK)
    qang = [(180, 270, -1, -1), (270, 360, 1, -1), (90, 180, -1, 1), (0, 90, 1, 1)]
    for (a0, a1, sx, sy), col in zip(qang, qcols):
        _sector(s, cx, cy, R, a0, a1, col)
    # 凹口：浅缺、圆心外移，避免咬到字母
    for ang in (45, 135, 225, 315):
        a = math.radians(ang)
        nx, ny = cx + (R + 0.07) * math.cos(a), cy + (R + 0.07) * math.sin(a)
        add_rect(s, nx - 0.17, ny - 0.17, 0.34, 0.34, CARD, shape=MSO_SHAPE.OVAL)
    for (big, small), (a0, a1, sx, sy) in zip(quads, qang):
        bx, by = cx + sx * 0.50, cy + sy * 0.50
        txt(s, bx - 0.42, by - 0.44, 0.60, 0.78, big, 42, WHITE, True,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        off = 0.04 if big == 'I' else 0.16
        txt(s, bx + off, by + 0.08, 0.86, 0.24, small, 12, WHITE, False)
    cpos = [(CXc + 0.17, TOP + 0.16), (CXc + CWc - 0.96, TOP + 0.16),
            (CXc + 0.17, BOT - 0.70), (CXc + CWc - 0.96, BOT - 0.70)]
    for (lx, ly), lab, col in zip(cpos, corners, qcols):
        txt(s, lx, ly, 0.79, 0.54, lab, 11.5, col, True, spacing=1.16)

    card(s, ML, 6.30, CW, 0.62)
    _rect(s, ML + 0.20, 6.44, 0.055, 0.34, ORANGE)
    txt(s, ML + 0.36, 6.44, 0.70, 0.34, '总结', 14, NAVY, True,
        anchor=MSO_ANCHOR.MIDDLE)
    sw = (CW - 1.30) / 3
    for i, t in enumerate(summary):
        sx0 = ML + 1.20 + i * sw
        if i:
            vrule(s, sx0 - 0.10, 6.44, 0.34, color=HAIR)
        txt(s, sx0, 6.42, sw - 0.20, 0.38, t, 10, SUB, anchor=MSO_ANCHOR.MIDDLE)
    if page is not None:
        footer(s, page, total)


# ── P50 三尖顶柱 ────────────────────────────────────────────
def pillar_peaks(s, title, kicker, metrics, pillars, page=None, total=None):
    """metrics=(头, [(标签, 值)×2])；
    pillars=[(icon, 名, 色键, (段1题, [2 行]), (段2题, [2 行]))×3]。"""
    header(s, title, kicker)
    card(s, ML, 1.30, CW, 5.72)
    APEX, SHOULDER, BAR_H, BODY_BOT = 1.46, 2.52, 0.52, 6.58
    PX0, PX1 = 3.40, 12.56
    CWc = (PX1 - PX0) / 3
    for i, (ic, name, ck, seg1, seg2) in enumerate(pillars):
        col = CK[ck]
        x0 = PX0 + i * CWc + 0.025
        x1 = x0 + CWc - 0.05
        cw = x1 - x0
        _rp(s, [(x0, SHOULDER), (x0 + cw / 2, APEX), (x1, SHOULDER),
                (x1, BODY_BOT), (x0, BODY_BOT)], col, r=0.10)
        add_icon(s, ic, x0 + cw / 2 - 0.24, APEX + 0.42, 0.48, white=True)
        bar = _rect(s, x0, SHOULDER, cw, BAR_H, INK)
        from cec_lib import fill_alpha
        fill_alpha(bar, 26)
        txt(s, x0, SHOULDER, cw, BAR_H, name, 20, WHITE, True,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        for k, (st, lines) in enumerate((seg1, seg2)):
            ty = 3.14 + k * 1.88
            txt(s, x0 + 0.20, ty, cw - 0.40, 0.30, st, 14, WHITE, True)
            yy = ty + 0.40
            for ln in lines:
                _rect(s, x0 + 0.22, yy + 0.09, 0.05, 0.05, WHITE)
                txt(s, x0 + 0.36, yy - 0.01, cw - 0.76, 0.60, ln, 11,
                    WHITE, spacing=1.32)
                yy += 0.60
        dl = add_line_xy(s, x0 + 0.22, 4.86, x1 - 0.22, 4.86, color=WHITE, weight=0.9)
        set_dash(dl, 'sysDot')
        off = 0.55
        _rp(s, [(x0, BODY_BOT), (x1, BODY_BOT),
                (x1 - off, 6.98), (x0 - off, 6.98)], col, r=0.10)
    txt(s, ML + 0.23, 2.44, 2.40, 0.34, metrics[0], 15, INK, True)
    for lab, val, y0 in [(m[0], m[1], y) for m, y in zip(metrics[1], (3.38, 4.88))]:
        txt(s, ML + 0.23, y0, 2.40, 0.32, lab, 13, SUB)
        txt(s, ML + 0.23, y0 + 0.38, 2.60, 0.52, val, 26, ORANGE, True)
        _rect(s, ML + 0.23, y0 + 1.00, 0.44, 0.045, ORANGE)
    if page is not None:
        footer(s, page, total)


# ── P32 双向鱼骨 ────────────────────────────────────────────
def fishbone_dual(s, title, kicker, top, bot, pills, sums, concl,
                  page=None, total=None):
    """top/bot=[(骨题, [3 条])×3]；pills=[3 脊标签]；sums=[2 总结文案]；concl=结论。
    几何贴参考稿：三条全高面板 + 右侧总结列 + 双色箭脊（上橙下蓝）。"""
    header(s, title, kicker)
    card(s, ML, 1.26, CW, 5.12)
    COLX, COLW = [0.63, 4.14, 7.65], 3.41
    SUMX, SUMW = 11.16, 1.56
    for cx0 in COLX:
        _rect(s, cx0, 1.34, COLW, 4.96, TINT2, r=0.06)
    _rect(s, SUMX, 1.34, SUMW, 4.96, TINT2, r=0.06)
    for i, cx0 in enumerate(COLX):
        ghost_text(s, cx0 + 1.46, 4.12, 1.66, 1.52, str(i + 1), 122, NAVY, 7)

    # 双色箭脊：左端为上扬/下垂的飘带尾，右端为直角大箭头（上橙下蓝）
    AX, TIPX = 11.50, 12.74
    _rp(s, [(0.63, 3.60), (AX, 3.60), (AX, 2.69),
            (TIPX, 3.79), (0.63, 3.79)], ORANGE, r=0.10)
    _rp(s, [(0.63, 4.04), (AX, 4.04), (AX, 4.95),
            (TIPX, 3.85), (0.63, 3.85)], NAVY, r=0.10)
    txt(s, AX + 0.06, 3.06, 0.52, 0.72, '内部\n原因', 12, WHITE, True, spacing=1.02)
    txt(s, AX + 0.06, 3.86, 0.52, 0.72, '外部\n原因', 12, WHITE, True, spacing=1.02)
    for i, lab in enumerate(pills):
        px = COLX[i] + COLW / 2
        _rect(s, px - 0.52, 3.775, 1.04, 0.18, CARD, r=0.09)
        txt(s, px - 0.52, 3.775, 1.04, 0.18, lab, 9, SUB, False,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    for i, cx0 in enumerate(COLX):
        t1, items = top[i]
        txt(s, cx0 + 0.24, 1.46, COLW - 0.4, 0.34, t1, 16, ORANGE2, True)
        add_line_xy(s, cx0 + 0.24, 2.14, cx0 + 2.14, 2.14, color=ORANGE, weight=1.25)
        add_line_xy(s, cx0 + 2.14, 2.14, cx0 + 3.38, 3.72, color=ORANGE, weight=1.25)
        for k, it in enumerate(items):
            _bullet(s, cx0 + 0.28, 2.34 + k * 0.36, ORANGE)
            txt(s, cx0 + 0.44, 2.26 + k * 0.36, COLW - 0.62, 0.32, it, 11, INK)
        t2, items2 = bot[i]
        add_line_xy(s, cx0 + 0.24, 5.56, cx0 + 2.14, 5.56, color=NAVY, weight=1.25)
        add_line_xy(s, cx0 + 2.14, 5.56, cx0 + 3.38, 4.00, color=NAVY, weight=1.25)
        for k, it in enumerate(items2):
            _bullet(s, cx0 + 0.28, 4.28 + k * 0.36, NAVY)
            txt(s, cx0 + 0.44, 4.20 + k * 0.36, COLW - 0.62, 0.32, it, 11, INK)
        txt(s, cx0 + 0.24, 5.72, COLW - 0.4, 0.34, t2, 16, NAVY, True)

    txt(s, SUMX + 0.10, 1.46, SUMW - 0.2, 0.24, '总结', 9.5, ORANGE2, True)
    txt(s, SUMX + 0.10, 1.66, SUMW - 0.2, 1.00, sums[0], 9.5, SUB, spacing=1.30)
    txt(s, SUMX + 0.10, 5.02, SUMW - 0.2, 0.24, '总结', 9.5, NAVY, True)
    txt(s, SUMX + 0.10, 5.22, SUMW - 0.2, 1.04, sums[1], 9.5, SUB, spacing=1.30)

    card(s, ML, 6.46, CW, 0.38)
    _rect(s, ML + 0.20, 6.53, 0.055, 0.24, ORANGE)
    txt(s, ML + 0.36, 6.46, CW - 0.6, 0.38, concl, 12.5, INK, True,
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    if page is not None:
        footer(s, page, total)


# ── P34 行为公式 ────────────────────────────────────────────
def behavior_formula(s, title, kicker, nodes, behavior_items, cols,
                     page=None, total=None):
    """nodes=[行为,动力,阻力,助推,奖励]；behavior_items=[4 子题]；
    cols=[[4 条手动断行文案]×4] 对应动力/阻力/助推/奖励。
    动力与阻力共用一条胶囊托底，胶囊左右两端各一条真弧（单个 ARC 形状）。"""
    header(s, title, kicker)
    card(s, ML, 1.28, CW, 5.58)
    CXS = [0.61, 3.10, 5.55, 8.00, 10.46]
    CWS = [2.42, 2.32, 2.32, 2.32, 2.27]
    CYC = [1.82, 4.26, 6.71, 9.16, 11.595]
    for cx0, cw0 in zip(CXS, CWS):
        _rect(s, cx0, 1.92, cw0, 4.86, TINT2, r=0.10)
    _rect(s, 3.20, 1.52, 4.48, 1.92, TINT2, r=0.96)
    _arc_shape(s, 4.16, 2.48, 1.04, 90, 270, MIST, 0.8, ry=0.96)
    _arc_shape(s, 6.72, 2.48, 1.04, 270, 90, MIST, 0.8, ry=0.96)
    cspec = [(1.88, INK, 20), (1.64, NAVY, 18), (1.64, ORANGE, 18),
             (1.64, BLUE, 18), (1.64, SUB, 18)]
    for cx1, (d, col, sz), lab in zip(CYC, cspec, nodes):
        add_rect(s, cx1 - d / 2, 2.44 - d / 2, d, d, col, shape=MSO_SHAPE.OVAL)
        txt(s, cx1 - d / 2, 2.44 - d / 2, d, d, lab, sz, WHITE, True,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    for cx, kind, d in [(3.08, '=', 0.34), (5.46, '-', 0.30),
                        (7.92, '×', 0.32), (10.36, '+', 0.32)]:
        _op(s, cx, 2.44, kind, d=d)
    for k, t in enumerate(behavior_items):
        yy = 3.58 + k * 0.82
        txt(s, CXS[0] + 0.18, yy, CWS[0] - 0.36, 0.30, t, 12.5, INK,
            True, align=PP_ALIGN.CENTER)
        if k < 3:
            hrule(s, CXS[0] + 0.34, yy + 0.64, CWS[0] - 0.68, color=HAIR)
    ccols = (NAVY, ORANGE, BLUE, SUB)
    for ci, (items, col) in enumerate(zip(cols, ccols), start=1):
        cx0, cw0 = CXS[ci], CWS[ci]
        for k, it in enumerate(items):
            yy = 3.54 + k * 0.86
            _bullet(s, cx0 + 0.14, yy + 0.07, col)
            txt(s, cx0 + 0.30, yy, cw0 - 0.44, 0.62, it, 11, SUB, spacing=1.24)
            if ci >= 3 and k < 3:
                hrule(s, cx0 + 0.14, yy + 0.70, cw0 - 0.28, color=HAIR)
    if page is not None:
        footer(s, page, total)


# ── P42 箭头甘特 ────────────────────────────────────────────
def gantt_arrows(s, title, kicker, marks, rows, page=None, total=None):
    """marks=[(刻度名, x)]；rows=[(icon, 左题, ry, [(sx, sw, kind, items)])]；
    kind='home'/'chev'；sw>8 时段内文字自动双列（前 3 左、后 3 右）。
    顶部深色箭带独立于白卡（避免箭尖被卡圆角截断），表体另起一张白卡。"""
    header(s, title, kicker)
    card(s, ML, 2.04, CW, 4.80)
    TY, TH = 1.28, 0.74
    _arrow_band(s, ML, TY, 12.41, TH, NAVY, 'home', adj=0.5)
    x = ML + 0.10
    while x < 12.50:
        add_line_xy(s, x, TY + TH - 0.12, x, TY + TH - 0.06, color=SKY, weight=0.6)
        x += 0.24
    for lab, mx in marks:
        add_line_xy(s, mx, TY + TH - 0.17, mx, TY + TH - 0.03, color=WHITE, weight=1.1)
        txt(s, mx - 0.45, TY + 0.12, 0.90, 0.34, lab, 11.5, WHITE, True,
            align=PP_ALIGN.CENTER)
    now = add_line_xy(s, marks[0][1], 2.04, marks[0][1], 6.80, color=ORANGE, weight=1.1)
    set_dash(now, 'sysDot')
    RYS = [2.10, 3.66, 5.22]
    NUM = 1
    for i, (ic, lab, ry, segs) in enumerate(rows):
        ry = RYS[i]
        add_icon(s, ic, 0.70, ry + 0.30, 0.30)
        txt(s, 0.66, ry + 0.72, 1.18, 0.60, lab, 11.5, ORANGE2, True, spacing=1.14)
        for j, (sx, sw, kind, items) in enumerate(segs):
            _arrow_band(s, sx, ry, sw, 1.46, TINT, kind, adj=0.26)
            ghost_text(s, sx + sw - 1.45, ry + 0.14, 0.95, 1.16,
                       str(NUM + j), 84, NAVY, 7)
        NUM += len(segs)
        for sx, sw, kind, items in segs:
            two_col = sw > 8
            base = sx + (0.52 if kind == 'chev' else 0.34)
            for k, it in enumerate(items):
                colx = base if (not two_col or k < 3) else base + 5.06
                yy = ry + 0.22 + (k % 3 if two_col else k) * 0.40
                _bullet(s, colx - 0.15, yy + 0.07, ORANGE)
                txt(s, colx, yy, 4.60 if two_col else (sw - 0.72), 0.34,
                    it, 10.5, INK)
    for y in (3.58, 5.14):
        dl = add_line_xy(s, 0.66, y, 12.68, y, color=HAIR, weight=0.9)
        set_dash(dl, 'dash')
    if page is not None:
        footer(s, page, total)


# ── P44 KPI 拆解 ────────────────────────────────────────────
def kpi_breakdown(s, title, kicker, kpis, cols, page=None, total=None):
    """kpis=[(icon, 标签, 值)×3]；cols=[(icon, 列名, 色键, [(项, 金额)×3])×4]。
    KPI 带上三格 + 四张描边列卡 + 三行斑马记录；卡底止于 6.84，给页脚页码让位。"""
    header(s, title, kicker)
    card(s, ML, 1.30, CW, 1.54)
    _tint_top(s, ML + 0.012, 1.312, CW - 0.024, 0.46, NAVY)
    txt(s, ML, 1.312, CW, 0.46, 'KPI', 15, WHITE, True,
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    for i, (ic, lab, val) in enumerate(kpis):
        kx = (0.72, 5.22, 9.72)[i]
        lx = kx + 0.52
        if i:
            vrule(s, (4.98, 9.46)[i - 1], 1.96, 0.64, color=HAIR)
        add_icon(s, ic, kx, 1.94, 0.44)
        txt(s, lx, 1.82, 3.6, 0.28, lab, 12, SUB)
        txt(s, lx, 2.12, 3.6, 0.44, val, 21, ORANGE, True)
    cw0 = (CW - 3 * 0.10) / 4
    for i, (ic, name, ck, recs) in enumerate(cols):
        cx0 = ML + i * (cw0 + 0.10)
        sp = add_rect(s, cx0, 2.94, cw0, 3.90, CARD, line=NAVY, line_w=0.9,
                      radius=rr(cw0, 3.90, 0.08))
        add_icon(s, ic, cx0 + cw0 / 2 - 0.23, 3.08, 0.46)
        txt(s, cx0, 3.64, cw0, 0.34, name, 17, INK, True, align=PP_ALIGN.CENTER)
        for k, (lab, amt) in enumerate(recs):
            ry = 4.10 + k * 0.90
            _rect(s, cx0 + 0.06, ry, cw0 - 0.12, 0.84, TINT2)
            txt(s, cx0 + 0.08, ry + 0.12, cw0 - 0.16, 0.28, lab, 12, INK,
                align=PP_ALIGN.CENTER)
            txt(s, cx0 + 0.08, ry + 0.44, cw0 - 0.16, 0.34, amt, 17, BLUE, True,
                align=PP_ALIGN.CENTER)
    if page is not None:
        footer(s, page, total)


# ══════════════════════════════════════════════════════════
#  V2.1 收编 · 第三批六页型（原 examples/replica3_study/build_replica3.py）
#  固定的是组织结构，不是坐标与文案：数据全参数化、几何按可用区现算、
#  条数变化时栅格/轨高/行距自动重排。色参走字符串键或直接传 RGBColor。
# ══════════════════════════════════════════════════════════
def _col(v):
    """色参统一入口：字符串键查 CK，其他（RGBColor）原样返回。"""
    return CK[v] if isinstance(v, str) else v


def _cols(seq):
    return [_col(c) for c in seq]


def _lum(rgb):
    """相对亮度（sRGB 近似）。条内值标靠它决定用白字还是深字，浅色条不再压白字。"""
    try:
        hx = str(rgb)
        def f(c):
            c = c / 255.0
            return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
        r, g, b = (f(int(hx[i:i + 2], 16)) for i in (0, 2, 4))
        return 0.2126 * r + 0.7152 * g + 0.0722 * b
    except Exception:
        return 0.0


# ── 原生图表公共样式 ───────────────────────────────────────
def _chart_base(ch, size=10):
    ch.has_title = False
    ch.has_legend = False
    ch.font.name = "MiSans"
    ch.font.size = Pt(size)
    ch.font.color.rgb = SUB
    try:
        ch.chart_style = 2
    except Exception:
        pass


def _axis_clean(ch, y_grid=False, size=9):
    va, ca = ch.value_axis, ch.category_axis
    va.has_major_gridlines = y_grid
    if y_grid:
        g = va.major_gridlines.format.line
        g.color.rgb = PALE
        g.width = Pt(0.6)
    va.format.line.fill.background()
    ca.format.line.color.rgb = HAIR
    ca.format.line.width = Pt(0.6)
    for ax, col in ((ca, SUB), (va, MUTE)):
        ax.tick_labels.font.size = Pt(size)
        ax.tick_labels.font.name = "MiSans"
        ax.tick_labels.font.color.rgb = col
    va.has_minor_tick_marks = False


def _solid(obj, rgb, alpha=None):
    obj.format.fill.solid()
    obj.format.fill.fore_color.rgb = _col(rgb)
    if alpha:
        srgb = obj.format.fill.fore_color._xFill.find(qn("a:srgbClr"))
        a = etree.SubElement(srgb, qn("a:alpha"))
        a.set("val", str(int(alpha * 1000)))


def _line_off(obj):
    obj.format.line.fill.background()


def _hole(ch, pct):
    dc = ch._chartSpace.find(qn("c:chart")).find(qn("c:plotArea")).find(qn("c:doughnutChart"))
    hs = dc.find(qn("c:holeSize"))
    if hs is None:
        hs = etree.SubElement(dc, qn("c:holeSize"))
    hs.set("val", str(int(pct)))


def chart_donut(s, x, y, w, h, labels, vals, colors, hole=62, size=10):
    """原生环形图：纯色分瓣 + 白描边，中心留洞给大数字。"""
    cd = CategoryChartData()
    cd.categories = labels
    cd.add_series("占比", tuple(vals), number_format="0")
    gf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(x), Inches(y),
                            Inches(w), Inches(h), cd)
    ch = gf.chart
    _chart_base(ch, size)
    _hole(ch, hole)
    plot = ch.plots[0]
    plot.vary_by_categories = False
    cols = _cols(colors)
    for i, pt in enumerate(plot.series[0].points):
        _solid(pt, cols[i % len(cols)])
        pt.format.line.color.rgb = WHITE
        pt.format.line.width = Pt(1.5)
    return ch


def chart_column(s, x, y, w, h, cats, series, colors, gap=55, label_ser=-1,
                 fmt="0.0", size=8.5, ymax=None):
    """簇状柱：只给 label_ser 指定的系列打值标（-1=最后一个），避免两排数字打架。
    值标一律 OUTSIDE_END（写 bestFit 会让 PowerPoint 判文件损坏）。"""
    cd = CategoryChartData()
    cd.categories = cats
    for nm, vals in series:
        cd.add_series(nm, tuple(vals), number_format=fmt)
    gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(x), Inches(y),
                            Inches(w), Inches(h), cd)
    ch = gf.chart
    _chart_base(ch, size)
    plot = ch.plots[0]
    plot.gap_width = gap
    plot.overlap = -10 if len(series) > 1 else 0
    plot.vary_by_categories = False
    cols = _cols(colors)
    for i, ser in enumerate(plot.series):
        _solid(ser, cols[i % len(cols)])
        _line_off(ser)
    if label_ser is not None and -len(series) <= label_ser:
        idx = label_ser if label_ser >= 0 else len(series) + label_ser
        ser = plot.series[idx]
        ser.data_labels.show_value = True
        dl = ser.data_labels
        dl.font.size = Pt(8)
        dl.font.name = "MiSans"
        dl.font.color.rgb = SUB
        dl.number_format = fmt
        dl.number_format_is_linked = False
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
    _axis_clean(ch)
    va = ch.value_axis
    va.minimum_scale = 0
    if ymax:
        va.maximum_scale = ymax
        va.major_unit = max(1, round(ymax / 4))
    return ch


def chart_bar(s, x, y, w, h, cats, series, colors, fmt="0", size=9):
    """横向条：按数据点着色，值标在条内（INSIDE_END）。
    值标颜色逐点按条色亮度取白字/深字——浅蓝条压白字对比度只有 2.3:1，必须换深字。"""
    cd = CategoryChartData()
    cd.categories = cats
    for nm, vals in series:
        cd.add_series(nm, tuple(vals), number_format=fmt)
    gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(x), Inches(y),
                            Inches(w), Inches(h), cd)
    ch = gf.chart
    _chart_base(ch, size)
    plot = ch.plots[0]
    plot.gap_width = 55
    plot.vary_by_categories = True
    cols = _cols(colors)
    ser = plot.series[0]
    for i, pt in enumerate(ser.points):
        col = cols[i % len(cols)]
        _solid(pt, col)
        _line_off(pt)
        try:
            dl = pt.data_label
            dl.font.size = Pt(9)
            dl.font.name = "MiSans"
            dl.font.bold = True
            dl.font.color.rgb = INK if _lum(col) > 0.20 else WHITE
            dl.number_format = fmt
            dl.number_format_is_linked = False
            dl.position = XL_LABEL_POSITION.INSIDE_END
        except Exception:
            pass
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.font.size = Pt(9)
    dl.font.name = "MiSans"
    dl.font.color.rgb = WHITE
    dl.font.bold = True
    dl.number_format = fmt
    dl.number_format_is_linked = False
    dl.position = XL_LABEL_POSITION.INSIDE_END
    _axis_clean(ch)
    ch.category_axis.reverse_order = True
    ch.value_axis.minimum_scale = 0
    return ch


def chart_area(s, x, y, w, h, cats, series, colors, alpha=26, size=9):
    """面积趋势：半透明纯色填充 + 同色描边，横向浅网格。"""
    cd = CategoryChartData()
    cd.categories = cats
    for nm, vals in series:
        cd.add_series(nm, tuple(vals), number_format="0")
    gf = s.shapes.add_chart(XL_CHART_TYPE.AREA, Inches(x), Inches(y),
                            Inches(w), Inches(h), cd)
    ch = gf.chart
    _chart_base(ch, size)
    plot = ch.plots[0]
    cols = _cols(colors)
    for i, ser in enumerate(plot.series):
        _solid(ser, cols[i % len(cols)], alpha)
        ser.format.line.color.rgb = cols[i % len(cols)]
        ser.format.line.width = Pt(1.75)
    _axis_clean(ch, y_grid=True)
    ch.value_axis.minimum_scale = 0
    return ch


def legend_chips(s, x, y, items, colors, size=10, pitch=0.30, w=1.50, dot=0.11):
    """竖排图例：色点 + 名称 + 右对齐数值。items=[(名, 值)]。
    色点纵向用 mark_y() 对齐文字首行墨迹中心，不写死偏移。"""
    cols = _cols(colors)
    my = mark_y(y, size, dot)
    for k, (nm, val) in enumerate(items):
        yy = y + k * pitch
        add_rect(s, x, my + k * pitch, dot, dot, cols[k % len(cols)], radius=0.5)
        txt(s, x + dot + 0.10, yy, w, 0.22, nm, size, INK)
        if val:
            txt(s, x + dot + 0.10 + w, yy, 0.60, 0.22, val, size, SUB, True,
                align=PP_ALIGN.RIGHT)


def legend_row_w(items, size=9.5, gap=0.55, dot=0.10):
    """横排图例总宽（供右对齐定位，不写死坐标）。"""
    if not items:
        return 0.0
    return sum(dot + 0.07 + tw(nm, size) + gap for nm in items) - gap


def legend_row(s, x, y, items, colors, size=9.5, gap=0.55, dot=0.10):
    """横排图例：色点 + 名称，依次向右（宽度按 tw() 实测，色点用 mark_y() 对齐）。"""
    cols = _cols(colors)
    my = mark_y(y, size, dot)
    cx = x
    for k, nm in enumerate(items):
        add_rect(s, cx, my, dot, dot, cols[k % len(cols)], radius=0.5)
        txt(s, cx + dot + 0.07, y, tw(nm, size) + 0.10, 0.22, nm, size, SUB)
        cx += dot + 0.07 + tw(nm, size) + gap


# ── 单形：正六边形 / 雷达 ──────────────────────────────────
def hexagon(s, x, y, w, h, fill, r=0.11):
    """平顶正六边形：上下边水平、左右为顶点，逐顶点倒圆（禁尖角）。
    宽高必须满足 w : h = 2 : √3 —— 用 hex_metrics() 反算尺寸，不要拉伸。"""
    q = w / 4.0
    pts = [(x + q, y), (x + w - q, y), (x + w, y + h / 2),
           (x + w - q, y + h), (x + q, y + h), (x, y + h / 2)]
    return _rp(s, pts, _col(fill), r=r)


def hex_metrics(cols, rows, avail_w, avail_h):
    """按可用区反算正六边形栅格：返回 (R, w, h, dx, dy, off, total_w, total_h)。
    平顶六边形 w=2R、h=√3R、dx=1.5R、dy=h、奇数列下移 h/2；宽高同时受限取小者。"""
    has_odd = any(c % 2 for c in range(cols))
    R = min(avail_w / (1.5 * (cols - 1) + 2.0),
            avail_h / (math.sqrt(3) * (rows + (0.5 if has_odd else 0.0))))
    w, h = 2 * R, math.sqrt(3) * R
    dx, dy, off = 1.5 * R, h, h / 2
    total_w = dx * (cols - 1) + w
    total_h = dy * (rows - 1) + h + (off if has_odd else 0.0)
    return R, w, h, dx, dy, off, total_w, total_h


def radar(s, cx, cy, R, cats, series, colors, rings=4, vmax=5.0):
    """手摆雷达（不用原生 radar：轴标签必撞）。值按 vmax 归一；只画环，不画刻度数字。"""
    n = len(cats)
    if n < 3:
        raise ValueError("雷达至少 3 个维度")
    ang = [math.radians(-90 + 360.0 / n * k) for k in range(n)]
    for k in range(1, rings + 1):
        d = R * 2 * k / rings
        el = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - d / 2), Inches(cy - d / 2),
                                Inches(d), Inches(d))
        el.fill.background()
        el.line.color.rgb = GRIDC
        el.line.width = Pt(0.75)
        el.shadow.inherit = False
    for a in ang:
        add_line_xy(s, cx, cy, cx + R * math.cos(a), cy + R * math.sin(a), GRIDC, 0.75)
    cols = _cols(colors)
    for i, (nm, vals) in enumerate(series):
        pts = []
        for k, v in enumerate(vals):
            rr_ = R * max(v, 0) / float(vmax)
            pts.append((cx + rr_ * math.cos(ang[k]), cy + rr_ * math.sin(ang[k])))
        col = cols[i % len(cols)]
        sp = rpoly(s, pts, col, r=0.10)
        fill_alpha(sp, 10 if i == 0 else 4)
        sp.line.color.rgb = col
        sp.line.width = Pt(2.0 if i == 0 else 1.25)
        sp.shadow.inherit = False
    for k, nm in enumerate(cats):
        a = ang[k]
        lx = cx + (R + 0.30) * math.cos(a)
        ly = cy + (R + 0.26) * math.sin(a)
        txt(s, lx - 0.62, ly - 0.11, 1.24, 0.22, nm, 10, SUB, True,
            align=PP_ALIGN.CENTER)


# ── A9 数据看板 ────────────────────────────────────────────
def dashboard_grid(s, title, kicker, kpis, panels, note=None, page=None, total=None):
    """A9 看板栅格：顶部 KPI 带 + 2–6 个图表卡，栅格按可用区现算。

    kpis   = [(标签, 数值, 单位, 变化, 色键)]，1–5 个；变化可给空串。
    panels = [dict]，每个 dict：
        kind   'column' | 'donut' | 'area' | 'bar'
        title  小标题（12pt）
        cats   类别（column/area/bar 必填）
        series [(系列名, [值])]（column/area/bar 必填）
        vals   [值]（donut 单系列用）
        colors [色键]（系列色；bar 按数据点着色）
        legend_names [名]（column/area 右上角图例）
        legend [(名, 值)]（donut 右侧图例）
        fmt / ymax / gap / hole / alpha / label_ser / size 透传给图表函数
    """
    header(s, title, kicker)
    n_k = max(1, len(kpis))
    step = CW / n_k
    y0 = 1.22
    usable = step - 0.30                       # 右侧要给分隔竖线留位

    def _kpi_w(k, size, with_delta):
        w = tw(k[1], size, True) + tw(" " + k[2], 13)
        if with_delta and k[3]:
            w += tw("   " + k[3], 10, True)
        return w

    # 整带统一字号：按最挤的那个 KPI 定；行内放不下涨跌就整带挪到标签行右侧，
    # 绝不靠 wrap=False 硬溢出到隔壁 KPI（单框内溢出审计抓不到，必须这里挡住）
    size = 44
    while size > 34 and any(_kpi_w(k, size, True) > usable for k in kpis):
        size -= 2
    inline = all(_kpi_w(k, size, True) <= usable for k in kpis)
    if not inline:
        while size > 22 and any(_kpi_w(k, size, False) > usable for k in kpis):
            size -= 2
    for i, (lab, num, unit, delta, dcol) in enumerate(kpis):
        x = ML + i * step
        txt(s, x, y0, step - 0.30, 0.24, lab, 11.5, SUB)
        runs = [R(num, size, True, INK), R(" " + unit, 13, False, SUB)]
        if delta and inline:
            runs.append(R("   " + delta, 10, True, _col(dcol)))
        add_text(s, x, y0 + 0.26, step - 0.10, 0.70, [{"runs": runs}], wrap=False)
        if delta and not inline:
            txt(s, x, y0, step - 0.30, 0.24, delta, 10, _col(dcol), True,
                align=PP_ALIGN.RIGHT)
        if i:
            vrule(s, x - 0.30, y0 + 0.12, 0.80, HAIR, 0.75)
    hrule(s, ML, y0 + 1.10, CW, HAIR, 0.75)

    n = max(1, len(panels))
    cols = 1 if n == 1 else (2 if n <= 4 else 3)
    rows = math.ceil(n / cols)
    top, bot = 2.42, (6.60 if note else 6.86)
    gap_x, gap_y = 0.27, 0.16
    cw = (CW - (cols - 1) * gap_x) / cols
    chh = (bot - top - (rows - 1) * gap_y) / rows
    for i, p in enumerate(panels):
        px = ML + (i % cols) * (cw + gap_x)
        py = top + (i // cols) * (chh + gap_y)
        card(s, px, py, cw, chh)
        kind = p.get("kind", "column")
        lg_names = p.get("legend_names") or []
        lg_w = legend_row_w(lg_names, size=9) if (lg_names and kind != "donut") else 0.0
        card_title(s, px + 0.28, py + 0.28,
                   cw - 0.56 - (lg_w + 0.24 if lg_w else 0.0), p["title"], 12)
        if lg_w:
            legend_row(s, px + cw - 0.28 - lg_w, py + 0.28, lg_names, p["colors"], size=9)
        if kind == "donut":
            dw = min(2.20, cw * 0.38)
            chart_donut(s, px + 0.10, py + 0.62, dw, chh - 0.84,
                        p["cats"], p["vals"], p["colors"],
                        hole=p.get("hole", 60), size=p.get("size", 10))
            lg = p.get("legend") or []
            legend_chips(s, px + dw + 0.40, py + 0.72, lg, p["colors"],
                         size=10 if cw >= 4.6 else 9,
                         pitch=0.40 if len(lg) <= 3 else 0.32,
                         w=min(1.60, max(0.80, cw - dw - 1.60)))
        elif kind == "bar":
            chart_bar(s, px + 0.12, py + 0.62, cw - 0.24, chh - 0.84,
                      p["cats"], p["series"], p["colors"],
                      fmt=p.get("fmt", "0"), size=p.get("size", 9))
        elif kind == "area":
            chart_area(s, px + 0.12, py + 0.62, cw - 0.28, chh - 0.84,
                       p["cats"], p["series"], p["colors"],
                       alpha=p.get("alpha", 22), size=p.get("size", 9))
        else:
            chart_column(s, px + 0.12, py + 0.62, cw - 0.28, chh - 0.84,
                         p["cats"], p["series"], p["colors"],
                         gap=p.get("gap", 58), label_ser=p.get("label_ser", -1),
                         fmt=p.get("fmt", "0.0"), size=p.get("size", 8.5),
                         ymax=p.get("ymax"))
    if note:
        txt(s, ML, 6.66, CW, 0.22, note, 9, MUTE)
    if page is not None:
        footer(s, page, total)


# ── A6 变体：左解读 + 右环形占比 ───────────────────────────
def donut_split(s, title, kicker, rows, donut, note=None, page=None, total=None):
    """占比页：左 N 条解读 + 右白卡环形占比。

    rows  = [(序号, 标题, 说明)]，2–4 条；行距按条数现算。
    donut = dict(title, unit, cats, vals, colors, hole,
                 center=(值, 标签), legend=[(名, 值, 色键)])
    """
    header(s, title, kicker)
    LX, LW = ML, 5.55
    CX, CWD, CY, CHT = 6.30, 6.12, 1.40, 5.10
    n = max(1, len(rows))
    pitch = min(1.76, CHT / n)
    for i, (idx, t1, t2) in enumerate(rows):
        yy = CY + i * pitch
        txt(s, LX, yy, 0.42, 0.28, idx, 12, MIST, True)
        add_rect(s, LX + 0.44, mark_y(yy, 16, 0.26), 0.05, 0.26, ORANGE, radius=0.5)
        txt(s, LX + 0.62, yy, LW - 0.62, 0.30, t1, 16, INK, True)
        txt(s, LX + 0.62, yy + 0.40, LW - 0.65, 0.66, t2, 11.5, SUB, spacing=1.40)
        if i < n - 1:
            hrule(s, LX, yy + pitch - 0.30, LW, HAIR, 0.5)

    card(s, CX, CY, CWD, CHT)
    txt(s, CX + 0.28, CY + 0.28, CWD - 0.56, 0.28, donut["title"], 12, INK, True)
    if donut.get("unit"):
        txt(s, CX + 0.28, CY + 0.60, CWD - 0.56, 0.24, donut["unit"], 9.5, MUTE)
    lg = donut.get("legend") or []
    half = math.ceil(len(lg) / 2)
    lp = 0.32
    leg_h = (half - 1) * lp + 0.22 if lg else 0.0
    leg_y = CY + CHT - 0.28 - leg_h          # 图例贴卡底留 0.28，行数再多也不出血
    top = CY + (0.94 if donut.get("unit") else 0.70)
    dh = min(2.86, max(1.20, leg_y - 0.20 - top))
    dw = min(4.30, CWD - 1.80)
    dx, dy = CX + (CWD - dw) / 2, top
    chart_donut(s, dx, dy, dw, dh, donut["cats"], donut["vals"], donut["colors"],
                hole=donut.get("hole", 58), size=10)
    if donut.get("center"):
        val, lab = donut["center"]
        txt(s, dx + dw / 2 - 0.70, dy + dh / 2 - 0.24, 1.40, 0.40, val, 26, INK, True,
            align=PP_ALIGN.CENTER)
        txt(s, dx + dw / 2 - 0.70, dy + dh / 2 + 0.18, 1.40, 0.22, lab, 9.5, SUB,
            align=PP_ALIGN.CENTER)
    for ci, chunk in enumerate((lg[:half], lg[half:])):
        if chunk:
            legend_chips(s, CX + 0.38 + ci * 2.62, leg_y,
                         [(nm, val) for nm, val, _ in chunk],
                         [ck for _, _, ck in chunk], pitch=lp, w=1.25)
    if note:
        txt(s, ML, 6.62, CW, 0.24, note, 9, MUTE)
    if page is not None:
        footer(s, page, total)


# ── F6 六边形蜂窝生态 ──────────────────────────────────────
def hex_ecosystem(s, title, kicker, cells, center, note=None, inner_r=1.35,
                  page=None, total=None):
    """蜂窝墙：cells={(列, 行): 名称}，center=(列, 行, 主名, 副名)。

    栅格尺寸由 cells / center 推断；六边形边长按可用区反算，**始终正六边形**，
    不随外框拉伸。距中心 inner_r（按行高归一）以内算内圈，用 SOFT 强调。
    """
    header(s, title, kicker)
    card(s, ML, 1.32, CW, 5.42)
    cc, cr = center[0], center[1]
    cols = max([c for c, _ in cells] + [cc]) + 1
    rows = max([r for _, r in cells] + [cr]) + 1
    avail_w, avail_h = CW - 0.60, 5.42 - 0.60 - (0.34 if note else 0.0)
    R, w, h, dx, dy, off, tw_, th_ = hex_metrics(cols, rows, avail_w, avail_h)
    X0 = ML + (CW - tw_) / 2.0
    Y0 = 1.32 + 0.14 + (avail_h - th_) / 2.0
    cxs = X0 + cc * dx + w / 2
    cys = Y0 + cr * dy + (off if cc % 2 else 0.0) + h / 2
    fs = max(8.5, min(12.0, 10.5 * w / 1.56))
    for c in range(cols):
        for r in range(rows):
            x = X0 + c * dx
            y = Y0 + r * dy + (off if c % 2 else 0.0)
            if (c, r) == (cc, cr):
                hexagon(s, x, y, w, h, NAVY, r=0.13)
                txt(s, x + 0.06, y + h * 0.30, w - 0.12, 0.40, center[2],
                    max(14, min(22, 21 * w / 1.56)), WHITE, True,
                    align=PP_ALIGN.CENTER)
                if len(center) > 3 and center[3]:
                    txt(s, x + 0.06, y + h * 0.58, w - 0.12, 0.24, center[3],
                        9.5, WHITE, align=PP_ALIGN.CENTER)
                continue
            d = math.hypot(x + w / 2 - cxs, y + h / 2 - cys) / dy
            inner = d < inner_r
            inset = 0.05
            hexagon(s, x + inset, y + inset, w - 2 * inset, h - 2 * inset,
                    SOFT if inner else TINT, r=0.12)
            nm = cells.get((c, r), "")
            if nm:
                txt(s, x + 0.12, y + 0.10, w - 0.24, h - 0.20, nm,
                    fs if inner else fs - 0.5, INK if inner else SUB, inner,
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    if note:
        txt(s, ML + 0.30, 1.32 + 5.42 - 0.28 - 0.24, CW - 0.60, 0.24, note, 9, MUTE)
    if page is not None:
        footer(s, page, total)


# ── B7 分组轨归并 ──────────────────────────────────────────
def _rail_block(s, x, w_left, w_right, y, gname, gdesc, items, col, pitch, num0):
    """画一组：左标题块 + 右圆角竖轨与编号条目。返回 (本组高度, 下一个编号)。"""
    nl = gdesc.count("\n") + 1
    gh = max(0.36 + 0.06 + nl * 0.22, len(items) * pitch + 0.06)
    txt(s, x, y, w_left, 0.36, gname, 18, INK, True)
    txt(s, x, y + 0.40, w_left, nl * 0.22 + 0.06, gdesc, 11, SUB, spacing=1.40)
    rx = x + w_left + 0.35
    rail_h = (len(items) - 1) * pitch + 0.34 if items else 0.34
    add_rect(s, rx - 0.10, y + 0.04, 0.05, rail_h, col, radius=0.5)
    num = num0
    for k, it in enumerate(items):
        num += 1
        iy = y + 0.04 + k * pitch
        add_rect(s, rx, iy, w_right, 0.34, TINT, radius=rr(w_right, 0.34))
        add_rect(s, rx + 0.10, iy + 0.05, 0.24, 0.24, col, radius=0.5)
        txt(s, rx + 0.10, iy + 0.05, 0.24, 0.24, str(num), 9.5, WHITE, True,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        txt(s, rx + 0.44, iy, w_right - 0.54, 0.34, it, 11.5, INK,
            anchor=MSO_ANCHOR.MIDDLE)
    return gh, num


def _rail_need(groups, pitch, gap):
    """一组序列的总高：每组取「标题块」与「条目区」较大者，组间加 gap。"""
    tot = 0.0
    for i, g in enumerate(groups):
        nl = g[1].count("\n") + 1
        tot += max(0.36 + 0.06 + nl * 0.22, len(g[2]) * pitch + 0.06)
        if i < len(groups) - 1:
            tot += gap
    return tot


def group_rail(s, title, kicker, groups, side=None, note=None, page=None, total=None):
    """分组轨归并：左组名 + 说明，右圆角竖轨 + 编号条目；可选右侧卡片列。

    groups = [(组名, 组说明, [条目], 色键)]，1–5 组，各组条目数可不同。
    side   = [dict(title=, body=, items=[...])]，0–2 张卡；body 与 items 二选一。
    自适应：先压行距（0.41→0.36）与组间距（0.26→0.14）；仍放不下且没有侧栏时
    自动改成两栏排布；两栏仍放不下就抛错提示拆页——**绝不静默出血**。
    反过来放得下但太空时，会把行距/组距放大撑满版面（行距上限 0.50），
    无侧栏时整块垂直居中，避免下半页大片空白。
    竖轨高度与条目区等高（原稿轨比条目短一截，已修）。
    """
    header(s, title, kicker)
    if not groups:
        raise ValueError("group_rail 至少需要 1 组")
    gy0 = 1.40
    bot = 6.60 if note else 6.86
    avail = bot - gy0
    pitch, gap = 0.41, 0.26
    if _rail_need(groups, pitch, gap) > avail:
        pitch, gap = 0.36, 0.14
    halves = [list(groups)]
    if _rail_need(groups, pitch, gap) > avail:
        if side:
            raise ValueError(
                "group_rail 放不下：%d 组共 %d 条目 + 右侧卡，单栏超出可用高度 %.2fin；"
                "请拆成两页、减少条目或去掉 side"
                % (len(groups), sum(len(g[2]) for g in groups), avail))
        if len(groups) < 2:
            raise ValueError("group_rail 放不下：单组条目过多，请拆页或减少条目")
        h = math.ceil(len(groups) / 2)
        halves = [list(groups[:h]), list(groups[h:])]
        for sub in halves:
            if _rail_need(sub, pitch, gap) > avail:
                raise ValueError(
                    "group_rail 两栏仍放不下：%d 组共 %d 条目，超出可用高度 %.2fin；"
                    "请拆成两页或减少条目"
                    % (len(groups), sum(len(g[2]) for g in groups), avail))
    two = len(halves) == 2
    if two:
        col_w = (CW - 0.60) / 2
        w_left, w_right = 1.90, col_w - 1.90 - 0.37
        col_x = [ML, ML + col_w + 0.60]
    else:
        w_left = 2.34
        w_right = 4.52 if side else CW - (2.34 + 0.35)
        col_x = [ML]
    # 放得下但太空 → 反向放大行距/组距把版面撑起来（行距上限 0.50，组距随行距等比）
    while pitch + 0.02 <= 0.50:
        np_ = round(pitch + 0.02, 2)
        ng = min(0.40, round(0.26 * np_ / 0.41, 2))
        if all(_rail_need(sub, np_, ng) <= avail for sub in halves):
            pitch, gap = np_, ng
        else:
            break
    need_max = max(_rail_need(sub, pitch, gap) for sub in halves)
    y_top = gy0 if side else gy0 + max(0.0, (avail - need_max) / 2)
    num = 0
    for ci, sub in enumerate(halves):
        yy = y_top
        for gname, gdesc, items, ck in sub:
            gh, num = _rail_block(s, col_x[ci], w_left, w_right, yy, gname, gdesc,
                                  items, _col(ck), pitch, num)
            yy += gh + gap
    if side:
        SX, SW = 8.32, 4.46
        sy = gy0
        for cd in side:
            body, items = cd.get("body"), cd.get("items")
            if items:
                ch_ = 0.66 + (len(items) - 1) * 0.62 + 0.24 + 0.28
            else:
                ch_ = 0.58 + ((body or "").count("\n") + 1) * 0.30 + 0.28
            card(s, SX, sy, SW, ch_)
            txt(s, SX + 0.28, sy + 0.28, SW - 0.56, 0.26, cd["title"], 12, NAVY, True)
            if items:
                for k, t in enumerate(items):
                    iy = sy + 0.66 + k * 0.62
                    if k:
                        hrule(s, SX + 0.28, iy - 0.14, SW - 0.56, HAIR, 0.5)
                    add_rect(s, SX + 0.28, mark_y(iy, 10.5, 0.10), 0.10, 0.10,
                             ORANGE, radius=0.5)
                    txt(s, SX + 0.50, iy, SW - 0.78, 0.24, t, 10.5, SUB)
            else:
                txt(s, SX + 0.28, sy + 0.58, SW - 0.56, ch_ - 0.86, body, 10.5, SUB,
                    spacing=1.45)
            sy += ch_ + 0.14
        if sy - 0.14 > bot:
            raise ValueError("group_rail 右侧卡超出可用高度 %.2fin，请减少卡片或条目" % bot)
    if note:
        txt(s, ML, 6.66, CW, 0.22, note, 9, MUTE)
    if page is not None:
        footer(s, page, total)


# ── C12 雷达画像 ───────────────────────────────────────────
def radar_profile(s, title, kicker, kpis, radar_spec, steps=None, steps_title=None,
                  note=None, page=None, total=None):
    """雷达画像：顶部指标 + 雷达卡 + 可选右侧阶梯。

    kpis       = [(数值, 标签)]，1–4 个。
    radar_spec = dict(title, cats, series=[(名, [值])], colors=[色键], rings=4,
                      vmax=5.0, legend=[(名, 值)], insight=str)
    steps      = [(阶段名, 说明, 色键)]，可选 3–6 步；给了 steps 才占右栏。
    """
    header(s, title, kicker)
    n_k = max(1, len(kpis))
    step_k = CW / n_k
    for i, (num, lab) in enumerate(kpis):
        x = ML + i * step_k
        txt(s, x, 1.24, step_k - 0.30, 0.50, num, 30, NAVY, True)
        txt(s, x, 1.78, step_k - 0.30, 0.24, lab, 10.5, SUB)
        if i:
            vrule(s, x - 0.30, 1.30, 0.66, HAIR, 0.5)

    CY, CHT = 2.18, 4.56
    CWD = 7.30 if steps else CW
    card(s, ML, CY, CWD, CHT)
    txt(s, ML + 0.28, CY + 0.28, CWD - 0.56, 0.26, radar_spec["title"], 12, INK, True)
    R = min(CWD * 0.21, CHT * 0.33)
    cx = ML + (CWD * 0.377 if steps else CWD * 0.30)
    cy = CY + CHT * 0.53
    radar(s, cx, cy, R, radar_spec["cats"], radar_spec["series"],
          radar_spec["colors"], rings=radar_spec.get("rings", 4),
          vmax=radar_spec.get("vmax", 5.0))
    lx = ML + (CWD * 0.65 if steps else CWD * 0.58)
    lg = radar_spec.get("legend") or []
    if lg:
        legend_chips(s, lx, CY + 0.30, lg, radar_spec["colors"],
                     size=10, pitch=0.32, w=0.95)
    if radar_spec.get("insight"):
        txt(s, lx - 0.02, CY + 1.02, CWD - (lx - ML) - 0.30, 2.10,
            radar_spec["insight"], 10, SUB, spacing=1.40)

    if steps:
        SX = ML + CWD + 0.37
        SW = W - 0.55 - SX
        y0 = CY
        if steps_title:
            txt(s, SX, CY, SW, 0.26, steps_title, 12, INK, True)
            y0 = CY + 0.40
        pitch = min(0.80, (6.86 - y0) / max(1, len(steps)))
        for i, (t1, t2, ck) in enumerate(steps):
            y = y0 + i * pitch
            w = min(SW, 3.10 + i * 0.30)
            add_rect(s, SX, y, w, 0.62, _col(ck), radius=rr(w, 0.62, 0.10))
            txt(s, SX + 0.20, y + 0.09, 0.50, 0.24, f"{i+1:02d}", 9.5, WHITE, True)
            txt(s, SX + 0.64, y + 0.06, w - 1.0, 0.26, t1, 12, WHITE, True)
            txt(s, SX + 0.64, y + 0.32, w - 1.0, 0.22, t2, 9.5, WHITE)
    if note:
        txt(s, ML, 6.66, CW, 0.22, note, 9, MUTE)
    if page is not None:
        footer(s, page, total)


# ── B12 日历排期 ───────────────────────────────────────────
def calendar_plan(s, title, kicker, months, tasks, plans=None, note=None,
                  page=None, total=None):
    """日历排期：月列栅格 + 项目条 + 可选右侧规划卡。

    months = [str]，3–8 个；列宽按月数现算。
    tasks  = [(起始列, 跨列数, 名称, 色键)]；行距按条数现算。
    plans  = [(标签, 副标, 数值, 单位, 百分比)]，可选；给了才占右栏。
    """
    header(s, title, kicker)
    card(s, ML, 1.28, CW, 5.24)
    gx0, gy0 = 0.82, 1.56                    # 月标签距卡顶 0.28
    if plans:
        grid_w, PX, PW = 7.32, 8.40, 4.20
    else:
        grid_w, PX, PW = ML + CW - 0.27 - gx0, None, None
    n_m = max(1, len(months))
    colw = grid_w / n_m
    n_t = max(1, len(tasks))
    pitch = min(0.56, (6.40 - 2.16) / n_t)
    vh = min(4.28, n_t * pitch + 0.10)
    for i, m in enumerate(months):
        x = gx0 + i * colw
        txt(s, x, gy0, colw, 0.28, m, 12, NAVY, True, align=PP_ALIGN.CENTER)
        vrule(s, x, gy0 + 0.42, vh, PALE, 0.6)
    vrule(s, gx0 + colw * n_m, gy0 + 0.42, vh, PALE, 0.6)
    hrule(s, gx0, gy0 + 0.40, colw * n_m, HAIR, 0.75)
    for k, (s0, span, name, ck) in enumerate(tasks):
        y = 2.16 + k * pitch
        x = gx0 + s0 * colw + 0.03
        w = span * colw - 0.06
        add_rect(s, x, y, w, 0.44, TINT, radius=rr(w, 0.44, 0.10))
        add_rect(s, x + 0.06, y + 0.06, 0.06, 0.32, _col(ck), radius=0.5)
        txt(s, x + 0.20, y, w - 0.30, 0.44, name, 10.5, INK,
            anchor=MSO_ANCHOR.MIDDLE)
    if plans:
        n_p = len(plans)
        if n_p > 3:
            raise ValueError("calendar_plan 规划卡最多 3 张（当前 %d 张），请合并或拆页" % n_p)
        pp = 1.68 if n_p == 1 else min(1.68, (6.36 - 1.48 - 1.66) / (n_p - 1))
        for i, (tagt, sub, num, unit, pct) in enumerate(plans):
            y = 1.48 + i * pp
            card(s, PX, y, PW, 1.66)
            txt(s, PX + 0.28, y + 0.28, 1.6, 0.22, tagt, 9.5, MUTE)
            txt(s, PX + 0.28, y + 0.54, 2.2, 0.26, sub, 12, INK, True)
            add_text(s, PX + 0.28, y + 0.90, 1.6, 0.46,
                     [{"runs": [R(num, 24, True, NAVY), R(" " + unit, 12, False, SUB)]}],
                     wrap=False)
            chart_donut(s, PX + 2.98, y + 0.36, 0.96, 0.96, ["已完成", "待完成"],
                        (pct, 100 - pct), [ORANGE, RING_BG], hole=64, size=8)
            txt(s, PX + 2.98, y + 0.70, 0.96, 0.26, f"{pct}%", 10, INK, True,
                align=PP_ALIGN.CENTER)
    if note:
        txt(s, ML, 6.66, CW, 0.22, note, 9, MUTE)
    if page is not None:
        footer(s, page, total)
