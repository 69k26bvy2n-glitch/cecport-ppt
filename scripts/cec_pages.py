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

约定：
- 颜色参数用字符串键 'navy'/'blue'/'sky'/'ink'/'orange'，内部 dict 映射，
  禁止对 RGBColor 做 is/== 身份分支。
- 幽灵编号/数字允许按列多处（复刻骨架惯例），但不得压正文阅读区。
- 正文多行文案由调用方按语义手动断行（\\n），避免自动换行断在词中间。
"""
import math
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from cec_lib import (header, footer, card, txt, add_rect, poly, rpoly, add_icon,
                     add_line_xy, vrule, hrule, ghost_text, set_dash,
                     card_shadow, CW, ML, W, INK, SUB, MUTE, NAVY, BLUE, SKY,
                     MIST, ORANGE, ORANGE2, TINT, TINT2, TINT_OR, HAIR, WHITE, CARD,
                     rr, R_BOX)

CK = {'navy': NAVY, 'blue': BLUE, 'sky': SKY, 'ink': INK, 'orange': ORANGE,
      'orange2': ORANGE2, 'mute': MUTE, 'sub': SUB}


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
