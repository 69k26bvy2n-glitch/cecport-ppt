#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""cec_diagram_svg.py — 有机形态图型的 SVG 生成器（CECport V1.1）

坐标约定（重要）：
  viewBox 用「点」为单位：viewBox = 0 0 w_in*72 h_in*72
  这样 SVG 里的 font-size 数值 == 最终 PPT 字号(pt)，坐标 1 单位 == 1pt。
  设计师按 pt 思考，不用换算。

覆盖手摆形状摆不好的四类：
  fishbone  鱼骨/因果    flywheel 飞轮/闭环
  sankey    流向/分流    funnel   漏斗/转化
所有产出交给 cec_svg.svg_draw() 落成原生 prstGeom / custGeom + 可编辑文本框。
"""
import math

NAVY = '#0057C8'; BLUE = '#1478E0'; SKY = '#4599F0'; MIST = '#6AAEF3'
ORANGE = '#E86F0B'; TINT = '#E7F0F8'; TINT2 = '#F2F7FC'; TINT_OR = '#FBEFE3'
INK = '#202936'; SUB = '#5C6675'; MUTE = '#93A0AF'; HAIR = '#E2E8F0'
CARD = '#FFFFFF'; PALE = '#DCEBFA'
SCALE = [NAVY, BLUE, SKY, MIST]


def _open(w_in, h_in, extra=''):
    return (f'<svg xmlns="http://www.w3.org/2000/svg" '
            f'viewBox="0 0 {w_in*72:.2f} {h_in*72:.2f}" {extra}>')


def _t(x, y, s, size=14, color=INK, bold=False, anchor='start'):
    b = ' font-weight="700"' if bold else ''
    return (f'<text x="{x:.2f}" y="{y:.2f}" font-size="{size}" fill="{color}"'
            f'{b} text-anchor="{anchor}">{s}</text>')


def _rr(x, y, w, h, r, fill, stroke=None, sw=1):
    s = f' stroke="{stroke}" stroke-width="{sw}"' if stroke else ''
    return f'<rect x="{x:.2f}" y="{y:.2f}" width="{w:.2f}" height="{h:.2f}" rx="{r:.2f}" fill="{fill}"{s}/>'


def _polar(cx, cy, r, deg):
    """0° 指向正上方，顺时针为正"""
    a = math.radians(deg - 90)
    return cx + r * math.cos(a), cy + r * math.sin(a)


# ══════════════════════════════════════════════════════════
# 1. 鱼骨图
# ══════════════════════════════════════════════════════════
def fishbone(w_in, h_in, head, cats, spine_color=NAVY):
    """cats: [(名称, 色, [原因1, 原因2]), ...] 前一半向上、后一半向下。
    三级线宽：主骨 3.2 / 大骨 2.2 / 小刺 1.3"""
    W, H = w_in * 72, h_in * 72
    sy = H * 0.50
    head_w = W * 0.175
    sx0, sx1 = W * 0.045, W - head_w - 14
    o = [_open(w_in, h_in)]
    n = len(cats)
    half = (n + 1) // 2
    up, dn = cats[:half], cats[half:]
    # 主骨
    o.append(f'<path d="M {sx0:.1f} {sy:.1f} L {sx1:.1f} {sy:.1f}" '
             f'stroke="{spine_color}" stroke-width="3.2" fill="none" stroke-linecap="round"/>')
    # 尾鳍
    # 尾鳍改成圆头尾钮：去掉尖角多边形，符合全局禁尖角规
    o.append(f'<ellipse cx="{sx0 - 4:.1f}" cy="{sy:.1f}" rx="10" ry="18" '
             f'fill="{spine_color}"/>')
    # 结果头
    hx = sx1 + 6
    o.append(_rr(hx, sy - 30, head_w, 60, 7, spine_color))
    lines = head if isinstance(head, (list, tuple)) else [head]
    for i, ln in enumerate(lines):
        ty = sy - 30 + 30 - (len(lines) - 1) * 9 + i * 18 + 5
        o.append(_t(hx + head_w / 2, ty, ln, 15, '#FFFFFF', True, 'middle'))

    def bones(group, direction):
        k = len(group)
        if k == 0: return
        span = sx1 - sx0 - 40
        for i, (name, col, reasons) in enumerate(group):
            ax = sx0 + 62 + span * (i + 0.62) / k          # 挂点
            tipx = ax - 66
            tipy = sy + direction * (H * 0.375)
            o.append(f'<path d="M {ax:.1f} {sy:.1f} L {tipx:.1f} {tipy:.1f}" '
                     f'stroke="{col}" stroke-width="2.2" fill="none" stroke-linecap="round"/>')
            # 类别胶囊压在骨端
            pw = max(56, len(name) * 14 + 20)
            px = tipx - pw / 2
            py = tipy - (11 if direction < 0 else -11) - 11
            o.append(_rr(px, py, pw, 22, 11, col))
            o.append(_t(tipx, py + 15.5, name, 14, '#FFFFFF', True, 'middle'))
            # 小刺：k=0 贴近主骨
            for j, rs in enumerate(reasons):
                f = (0.34 + j * 0.28) if direction < 0 else (0.34 + j * 0.28)
                bx = ax + (tipx - ax) * f
                by = sy + (tipy - sy) * f
                ex = bx - 52
                o.append(f'<path d="M {bx:.1f} {by:.1f} L {ex:.1f} {by:.1f}" '
                         f'stroke="{col}" stroke-width="1.3" fill="none" '
                         f'stroke-linecap="round" opacity="0.72"/>')
                o.append(f'<circle cx="{bx:.1f}" cy="{by:.1f}" r="2.4" fill="{col}"/>')
                o.append(_t(ex - 9, by + 4.6, rs, 13, SUB, False, 'end'))
    bones(up, -1); bones(dn, 1)
    o.append('</svg>')
    return ''.join(o)


# ══════════════════════════════════════════════════════════
# 2. 飞轮 / 闭环
# ══════════════════════════════════════════════════════════
def flywheel(w_in, h_in, center, center_sub, nodes, ring_color=BLUE):
    """nodes: [(标题, 说明, 色)] 顺时针布置。环形粗弧 + 切向箭头。"""
    W, H = w_in * 72, h_in * 72
    cx, cy = W / 2, H / 2
    nr = min(W, H) * 0.115                     # 节点半径
    R = min(W, H) / 2 - nr - 28                # 留出外圈说明的位置
    o = [_open(w_in, h_in)]
    n = len(nodes)
    step = 360 / n
    half = math.degrees(math.asin(min(0.95, nr / R))) + 3.2
    # 底环（极淡）
    o.append(f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{R:.1f}" fill="none" '
             f'stroke="{TINT}" stroke-width="13"/>')
    for i in range(n):
        a0 = i * step + half
        a1 = (i + 1) * step - half - 3.0
        col = nodes[i][2]
        x0, y0 = _polar(cx, cy, R, a0)
        x1, y1 = _polar(cx, cy, R, a1)
        large = 1 if (a1 - a0) > 180 else 0
        o.append(f'<path d="M {x0:.2f} {y0:.2f} A {R:.2f} {R:.2f} 0 {large} 1 {x1:.2f} {y1:.2f}" '
                 f'stroke="{col}" stroke-width="13" fill="none" stroke-linecap="butt"/>')
        # 切向箭头
        ax, ay = _polar(cx, cy, R, a1 + 4.6)
        tx, ty = -math.sin(math.radians(a1)), math.cos(math.radians(a1))
        tx, ty = math.cos(math.radians(a1)), math.sin(math.radians(a1))
        nx, ny = -ty, tx
        L, Wd = 17, 12
        p1 = (ax + tx * L * 0.55, ay + ty * L * 0.55)
        p2 = (ax - tx * L * 0.45 + nx * Wd, ay - ty * L * 0.45 + ny * Wd)
        p3 = (ax - tx * L * 0.45 - nx * Wd, ay - ty * L * 0.45 - ny * Wd)
        o.append(f'<path d="M {p1[0]:.2f} {p1[1]:.2f} L {p2[0]:.2f} {p2[1]:.2f} '
                 f'L {p3[0]:.2f} {p3[1]:.2f} Z" fill="{col}"/>')
    # 中心
    cr = R * 0.50
    o.append(f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{cr:.1f}" fill="{NAVY}"/>')
    o.append(_t(cx, cy - 2, center, 19, '#FFFFFF', True, 'middle'))
    if center_sub:
        o.append(_t(cx, cy + 17, center_sub, 12, PALE, False, 'middle'))
    # 节点
    for i, (title, sub, col) in enumerate(nodes):
        nx_, ny_ = _polar(cx, cy, R, i * step)
        o.append(f'<circle cx="{nx_:.1f}" cy="{ny_:.1f}" r="{nr:.1f}" fill="{CARD}" '
                 f'stroke="{col}" stroke-width="2.6"/>')
        tl = title if isinstance(title, (list, tuple)) else [title]
        for k, ln in enumerate(tl):
            o.append(_t(nx_, ny_ - (len(tl) - 1) * 8 + k * 16 + 5, ln, 15, col, True, 'middle'))
        if sub:
            outward = R + nr + 15
            sx, syy = _polar(cx, cy, outward, i * step)
            deg = (i * step) % 360
            anch = 'middle' if (deg < 40 or deg > 320 or 140 < deg < 220) else ('start' if deg < 180 else 'end')
            dy = 5 if (deg < 40 or deg > 320) else (-8 if 140 < deg < 220 else 4)
            if 140 < deg < 220: syy += 12
            if deg < 40 or deg > 320: syy -= 4
            o.append(_t(sx, syy + dy, sub, 13, SUB, False, anch))
    o.append('</svg>')
    return ''.join(o)


# ══════════════════════════════════════════════════════════
# 3. 桑基流向
# ══════════════════════════════════════════════════════════
def sankey(w_in, h_in, sources, targets, flows, opacity=0.52):
    """sources/targets: [(名称, 数值label, 色)]  flows: [(src_i, tgt_i, 权重)]
    带宽按权重比例分配，两端各自堆叠。"""
    W, H = w_in * 72, h_in * 72
    bw = 15                                     # 端柱宽
    lx = W * 0.155; rx = W * 0.845 - bw
    top = H * 0.06; bot = H * 0.94
    gap = 9
    o = [_open(w_in, h_in)]

    def stack(items, idx_list):
        tot = {i: 0.0 for i in range(len(items))}
        for s, t, wgt in flows:
            tot[s if idx_list == 's' else t] += wgt
        avail = (bot - top) - gap * (len(items) - 1)
        grand = sum(tot.values()) or 1
        pos = {}; y = top
        for i, it in enumerate(items):
            hh = avail * tot[i] / grand
            pos[i] = [y, y + hh]; y += hh + gap
        return pos, tot

    sp, stot = stack(sources, 's')
    tp, ttot = stack(targets, 't')
    scur = {i: sp[i][0] for i in sp}
    tcur = {i: tp[i][0] for i in tp}
    savail = (bot - top) - gap * (len(sources) - 1)
    tavail = (bot - top) - gap * (len(targets) - 1)
    sg = sum(stot.values()) or 1; tg = sum(ttot.values()) or 1
    for s, t, wgt in flows:
        sh = savail * wgt / sg; th = tavail * wgt / tg
        sy0 = scur[s]; sy1 = sy0 + sh; scur[s] = sy1
        ty0 = tcur[t]; ty1 = ty0 + th; tcur[t] = ty1
        x0 = lx + bw; x1 = rx
        c1 = x0 + (x1 - x0) * 0.46; c2 = x0 + (x1 - x0) * 0.54
        col = sources[s][2]
        o.append(f'<path d="M {x0:.2f} {sy0:.2f} C {c1:.2f} {sy0:.2f} {c2:.2f} {ty0:.2f} {x1:.2f} {ty0:.2f} '
                 f'L {x1:.2f} {ty1:.2f} C {c2:.2f} {ty1:.2f} {c1:.2f} {sy1:.2f} {x0:.2f} {sy1:.2f} Z" '
                 f'fill="{col}" opacity="{opacity}"/>')
    for i, (nm, lb, col) in enumerate(sources):
        y0, y1 = sp[i]
        o.append(_rr(lx, y0, bw, y1 - y0, 3, col))
        o.append(_t(lx - 9, (y0 + y1) / 2 - 1, nm, 15, INK, True, 'end'))
        if lb: o.append(_t(lx - 9, (y0 + y1) / 2 + 16, lb, 13, col, False, 'end'))
    for i, (nm, lb, col) in enumerate(targets):
        y0, y1 = tp[i]
        o.append(_rr(rx, y0, bw, y1 - y0, 3, col))
        o.append(_t(rx + bw + 9, (y0 + y1) / 2 - 1, nm, 15, INK, True, 'start'))
        if lb: o.append(_t(rx + bw + 9, (y0 + y1) / 2 + 16, lb, 13, col, False, 'start'))
    o.append('</svg>')
    return ''.join(o)


# ══════════════════════════════════════════════════════════
# 4. 漏斗（曲边）
# ══════════════════════════════════════════════════════════
def funnel(w_in, h_in, stages, curve=0.30):
    """stages: [(名称, 数值, 说明, 色)] 自上而下收窄，侧边用三次曲线过渡。"""
    W, H = w_in * 72, h_in * 72
    cx = W * 0.40
    top_w = W * 0.62
    bot_w = W * 0.20
    n = len(stages)
    gap = 5
    sh = (H - gap * (n - 1)) / n
    o = [_open(w_in, h_in)]
    o.append(f'<path d="M {W*0.755:.2f} 4 L {W*0.755:.2f} {H-4:.2f}" '
             f'stroke="{HAIR}" stroke-width="1" fill="none"/>')
    for i, (nm, val, sub, col) in enumerate(stages):
        f0 = i / n; f1 = (i + 1) / n
        # 侧边按 smoothstep 收窄，得到有机腰身
        def wof(f):
            t = f * f * (3 - 2 * f)
            return top_w + (bot_w - top_w) * t
        w0, w1 = wof(f0), wof(f1)
        y0 = i * (sh + gap); y1 = y0 + sh
        x0l, x0r = cx - w0 / 2, cx + w0 / 2
        x1l, x1r = cx - w1 / 2, cx + w1 / 2
        k = sh * curve
        o.append(f'<path d="M {x0l:.2f} {y0:.2f} L {x0r:.2f} {y0:.2f} '
                 f'C {x0r:.2f} {y0+k:.2f} {x1r:.2f} {y1-k:.2f} {x1r:.2f} {y1:.2f} '
                 f'L {x1l:.2f} {y1:.2f} '
                 f'C {x1l:.2f} {y1-k:.2f} {x0l:.2f} {y0+k:.2f} {x0l:.2f} {y0:.2f} Z" '
                 f'fill="{col}"/>')
        o.append(_t(cx, y0 + sh / 2 + 2, nm, 16, '#FFFFFF', True, 'middle'))
        if sub:
            o.append(_t(cx, y0 + sh / 2 + 19, sub, 12, '#FFFFFF', False, 'middle'))
        o.append(_t(W * 0.80, y0 + sh / 2 + 7, val, 22, col, True, 'start'))
    o.append('</svg>')
    return ''.join(o)
