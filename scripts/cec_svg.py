#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""cec_svg.py — SVG → PPT 原生可编辑形状（CECport V1.1）

为什么有这个模块：
  手摆 MSO_SHAPE 在规整几何（卡片/条带/矩阵）上够用，但鱼骨、飞轮环形箭头、
  桑基流带、漏斗这类有机形态摆不好。专业图形工具都能导出 SVG，而
  PowerPoint 16.115 for Mac 实测支持「图形格式 → 转换为形状」，
  转出来是真正的 prstGeom / custGeom，颜色逐个保留。
  本模块把那一步在代码里做掉，免去人工点击，且不依赖 GUI。

能力：
  rect(含 rx) / circle / ellipse / line / polyline / polygon / path / g(transform) / text
  fill / stroke / stroke-width / opacity / fill-opacity / stroke-opacity
  transform: translate / scale / rotate / matrix（含嵌套）
  path 指令: M L H V C S Q T A Z（大小写皆可，A 走 svgpathtools 转贝塞尔）
  <text> → 真正的 PPT 文本框（文字保持可编辑，不转曲）

用法：
  from cec_svg import svg_draw
  svg_draw(slide, svg_text, x=0.7, y=1.7, w=8.0, h=4.5)
"""
import re, math
from lxml import etree
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from svgpathtools import parse_path

SVG_NS = 'http://www.w3.org/2000/svg'
EMU_IN = 914400


# ---------- 颜色 ----------
_NAMED = {'black': '000000', 'white': 'FFFFFF', 'red': 'FF0000', 'none': None,
          'transparent': None, 'currentColor': '202936'}


def _color(v):
    if v is None: return None
    v = str(v).strip()          # 兼容 cec_lib 的 RGBColor（str() 得裸 hex）
    if v in _NAMED: return _NAMED[v]
    if v.startswith('#'):
        h = v[1:]
        if len(h) == 3: h = ''.join(c * 2 for c in h)
        return h.upper()[:6]
    if re.fullmatch(r'[0-9a-fA-F]{6}', v): return v.upper()
    if re.fullmatch(r'[0-9a-fA-F]{3}', v): return ''.join(c * 2 for c in v).upper()
    m = re.match(r'rgba?\(([^)]+)\)', v)
    if m:
        p = [float(t.strip()) for t in m.group(1).split(',')]
        return '%02X%02X%02X' % tuple(int(round(x)) for x in p[:3])
    return None


def _num(v, d=0.0):
    if v is None: return d
    m = re.match(r'\s*(-?[\d.]+)', str(v))
    return float(m.group(1)) if m else d


# ---------- 变换矩阵（a b c d e f）----------
def _mat_mul(m1, m2):
    a1, b1, c1, d1, e1, f1 = m1
    a2, b2, c2, d2, e2, f2 = m2
    return (a1 * a2 + c1 * b2, b1 * a2 + d1 * b2,
            a1 * c2 + c1 * d2, b1 * c2 + d1 * d2,
            a1 * e2 + c1 * f2 + e1, b1 * e2 + d1 * f2 + f1)


def _parse_transform(s):
    m = (1, 0, 0, 1, 0, 0)
    if not s: return m
    for name, args in re.findall(r'(\w+)\s*\(([^)]*)\)', s):
        v = [float(t) for t in re.split(r'[,\s]+', args.strip()) if t]
        if name == 'translate':
            t = (1, 0, 0, 1, v[0], v[1] if len(v) > 1 else 0)
        elif name == 'scale':
            sx = v[0]; sy = v[1] if len(v) > 1 else sx
            t = (sx, 0, 0, sy, 0, 0)
        elif name == 'rotate':
            a = math.radians(v[0]); ca, sa = math.cos(a), math.sin(a)
            t = (ca, sa, -sa, ca, 0, 0)
            if len(v) == 3:
                cx, cy = v[1], v[2]
                t = _mat_mul((1, 0, 0, 1, cx, cy), _mat_mul(t, (1, 0, 0, 1, -cx, -cy)))
        elif name == 'matrix' and len(v) == 6:
            t = tuple(v)
        elif name in ('skewX', 'skewY'):
            a = math.tan(math.radians(v[0]))
            t = (1, 0, a, 1, 0, 0) if name == 'skewX' else (1, a, 0, 1, 0, 0)
        else:
            continue
        m = _mat_mul(m, t)
    return m


def _apply(m, x, y):
    a, b, c, d, e, f = m
    return (a * x + c * y + e, b * x + d * y + f)


# ---------- 样式继承 ----------
_STYLE_KEYS = ('fill', 'stroke', 'stroke-width', 'opacity', 'fill-opacity',
               'stroke-opacity', 'font-size', 'font-weight', 'font-family',
               'text-anchor', 'stroke-linecap', 'stroke-linejoin', 'stroke-dasharray',
               'clip-path')


def _style(el, parent):
    st = dict(parent)
    for k in _STYLE_KEYS:
        v = el.get(k)
        if v is not None: st[k] = v
    css = el.get('style')
    if css:
        for decl in css.split(';'):
            if ':' in decl:
                k, v = decl.split(':', 1)
                k = k.strip()
                if k in _STYLE_KEYS: st[k] = v.strip()
    return st


def _alpha(st, which):
    """返回 (color, alpha_pct) 或 (None, None)"""
    c = _color(st.get(which))
    if c is None: return None, None
    a = _num(st.get('opacity'), 1.0) * _num(st.get(which + '-opacity'), 1.0)
    return c, max(0.0, min(1.0, a))


# ---------- 路径 → 归一化子路径 ----------
def _path_subpaths(d):
    """返回 [[('M',x,y) | ('L',x,y) | ('C',x1,y1,x2,y2,x,y), ...], ...]
    闭合子路径末尾补 ('Z',)。A/T/S 等由 svgpathtools 展开为 C/L。"""
    if not d or not d.strip(): return []
    try:
        p = parse_path(d)
    except Exception:
        return []
    out = []
    for sub in p.continuous_subpaths():
        segs = []
        if len(sub) == 0: continue
        s0 = sub[0]
        segs.append(('M', s0.start.real, s0.start.imag))
        for sg in sub:
            nm = type(sg).__name__
            if nm == 'Line':
                segs.append(('L', sg.end.real, sg.end.imag))
            elif nm == 'CubicBezier':
                segs.append(('C', sg.control1.real, sg.control1.imag,
                             sg.control2.real, sg.control2.imag,
                             sg.end.real, sg.end.imag))
            elif nm == 'QuadraticBezier':
                # 升阶为三次
                p0, p1, p2 = sg.start, sg.control, sg.end
                c1 = p0 + (p1 - p0) * (2 / 3)
                c2 = p2 + (p1 - p2) * (2 / 3)
                segs.append(('C', c1.real, c1.imag, c2.real, c2.imag, p2.real, p2.imag))
            elif nm == 'Arc':
                for cb in _arc_to_cubic(sg):
                    segs.append(cb)
            else:
                segs.append(('L', sg.end.real, sg.end.imag))
        if sub.isclosed():
            segs.append(('Z',))
        out.append(segs)
    return out


def _arc_to_cubic(arc, n=None):
    """用采样 + 三次拟合近似圆弧（对图表用途足够）"""
    n = n or max(4, int(abs(arc.delta) / 15) + 2)
    segs = []
    for i in range(n):
        t0, t1 = i / n, (i + 1) / n
        p0, p3 = arc.point(t0), arc.point(t1)
        d0 = arc.derivative(t0) if hasattr(arc, 'derivative') else None
        d1 = arc.derivative(t1) if hasattr(arc, 'derivative') else None
        if d0 is None or d1 is None or abs(d0) < 1e-9 or abs(d1) < 1e-9:
            segs.append(('L', p3.real, p3.imag)); continue
        k = (t1 - t0) / 3.0
        c1 = p0 + d0 * k
        c2 = p3 - d1 * k
        segs.append(('C', c1.real, c1.imag, c2.real, c2.imag, p3.real, p3.imag))
    return segs


def _shape_subpaths(el):
    """基本图形统一转成子路径表示"""
    t = etree.QName(el).localname
    if t == 'rect':
        x, y = _num(el.get('x')), _num(el.get('y'))
        w, h = _num(el.get('width')), _num(el.get('height'))
        if w <= 0 or h <= 0: return []
        return [[('M', x, y), ('L', x + w, y), ('L', x + w, y + h), ('L', x, y + h), ('Z',)]]
    if t == 'circle':
        cx, cy, r = _num(el.get('cx')), _num(el.get('cy')), _num(el.get('r'))
        if r <= 0: return []
        return _ellipse_sub(cx, cy, r, r)
    if t == 'ellipse':
        cx, cy = _num(el.get('cx')), _num(el.get('cy'))
        rx, ry = _num(el.get('rx')), _num(el.get('ry'))
        if rx <= 0 or ry <= 0: return []
        return _ellipse_sub(cx, cy, rx, ry)
    if t in ('polygon', 'polyline'):
        v = [float(a) for a in re.split(r'[,\s]+', (el.get('points') or '').strip()) if a]
        pts = list(zip(v[0::2], v[1::2]))
        if len(pts) < 2: return []
        segs = [('M', *pts[0])] + [('L', *p) for p in pts[1:]]
        if t == 'polygon': segs.append(('Z',))
        return [segs]
    if t == 'line':
        return [[('M', _num(el.get('x1')), _num(el.get('y1'))),
                 ('L', _num(el.get('x2')), _num(el.get('y2')))]]
    if t == 'path':
        return _path_subpaths(el.get('d'))
    return []


def _ellipse_sub(cx, cy, rx, ry):
    k = 0.5522847498
    return [[('M', cx - rx, cy),
             ('C', cx - rx, cy - ry * k, cx - rx * k, cy - ry, cx, cy - ry),
             ('C', cx + rx * k, cy - ry, cx + rx, cy - ry * k, cx + rx, cy),
             ('C', cx + rx, cy + ry * k, cx + rx * k, cy + ry, cx, cy + ry),
             ('C', cx - rx * k, cy + ry, cx - rx, cy + ry * k, cx - rx, cy),
             ('Z',)]]



# ---------- marker（箭头）展开 ----------
def _ref_id(v):
    m = re.search(r'url\(#([^)]+)\)', v or '')
    return m.group(1) if m else None


def _end_tangent(el, at_end):
    """返回 (点, 单位切向量)，取自路径首/末段"""
    subs = _shape_subpaths(el)
    if not subs: return None
    segs = subs[0] if not at_end else subs[-1]
    pts = [s for s in segs if s[0] != 'Z']
    if len(pts) < 2: return None
    if at_end:
        a, b = pts[-2], pts[-1]
        p = (b[-2], b[-1])
        # 三次曲线取末端控制点方向
        q = (b[-4], b[-3]) if b[0] == 'C' else (a[-2], a[-1])
    else:
        a, b = pts[0], pts[1]
        p = (a[1], a[2])
        q = (b[1], b[2]) if b[0] != 'C' else (b[1], b[2])
        q = (2 * p[0] - q[0], 2 * p[1] - q[1])
    dx, dy = p[0] - q[0], p[1] - q[1]
    n = math.hypot(dx, dy)
    if n < 1e-9: return None
    return p, (dx / n, dy / n)


def _expand_marker(el, m, st, ref, at_end, idmap, out):
    mk = idmap.get(_ref_id(ref))
    if mk is None: return
    et = _end_tangent(el, at_end)
    if et is None: return
    (px, py), (ux, uy) = et
    vb = mk.get('viewBox')
    if vb:
        v = [float(t) for t in re.split(r'[,\s]+', vb.strip()) if t]
        vx, vy, vw, vh = v
    else:
        vx = vy = 0.0
        vw = _num(mk.get('markerWidth'), 10); vh = _num(mk.get('markerHeight'), 10)
    mw = _num(mk.get('markerWidth'), vw); mh = _num(mk.get('markerHeight'), vh)
    sx = mw / vw if vw else 1.0
    sy = mh / vh if vh else 1.0
    if mk.get('markerUnits', 'strokeWidth') == 'strokeWidth':
        sw = _num(st.get('stroke-width'), 1.0)
        sx *= sw; sy *= sw
    rx, ry = _num(mk.get('refX'), 0.0), _num(mk.get('refY'), 0.0)
    ang = math.atan2(uy, ux)
    ca, sa = math.cos(ang), math.sin(ang)
    mm = (ca, sa, -sa, ca, px, py)
    mm = _mat_mul(mm, (sx, 0, 0, sy, 0, 0))
    mm = _mat_mul(mm, (1, 0, 0, 1, -rx - vx, -ry - vy))
    mm = _mat_mul(m, mm)
    mst = dict(st)
    mst.pop('stroke', None); mst.pop('stroke-width', None)
    for ch in mk:
        if not isinstance(ch.tag, str): continue
        t = etree.QName(ch).localname
        if t in ('polygon', 'path', 'rect', 'circle', 'ellipse', 'polyline'):
            cst = _style(ch, mst)
            if 'fill' not in cst: cst['fill'] = st.get('stroke') or '#000000'
            out.append(('geom', ch, mm, cst))


def _is_bg(el, vw, vh, vx, vy):
    """D2 等工具会铺一张覆盖全画布的白底 rect，进白卡后必须剔除"""
    if etree.QName(el).localname != 'rect': return False
    w, h = _num(el.get('width')), _num(el.get('height'))
    if vw * vh <= 0: return False
    if w * h < 0.90 * vw * vh: return False
    c = _color(el.get('fill'))
    return c in ('FFFFFF', 'F3F5F8', None)



# ---------- 渐变降级 / clipPath 裁剪 ----------
def _resolve_paint(v, idmap):
    """url(#grad) → 首个 stop 颜色。SVG 侧不渲染渐变（技术限制），一律降级纯色；
    需要同色明度渐变请改用 PPT 原生形状 + cec_lib.tone_gradient。"""
    if not v or 'url(' not in v: return v
    g = idmap.get(_ref_id(v))
    if g is None: return None
    stops = [c for c in g.iter() if isinstance(c.tag, str)
             and etree.QName(c).localname == 'stop']
    if not stops: return None
    return stops[0].get('stop-color') or '#000000'


def _bez(p0, p1, p2, p3, n=14):
    out = []
    for i in range(1, n + 1):
        t = i / n; u = 1 - t
        out.append((u*u*u*p0[0] + 3*u*u*t*p1[0] + 3*u*t*t*p2[0] + t*t*t*p3[0],
                    u*u*u*p0[1] + 3*u*u*t*p1[1] + 3*u*t*t*p2[1] + t*t*t*p3[1]))
    return out


def _polys(el, m):
    """图元 → 变换后的折线子路径 [(closed, [(x,y)...]), ...]，曲线离散"""
    res = []
    for segs in _shape_subpaths(el):
        pts, cur, closed = [], None, False
        for sg in segs:
            k = sg[0]
            if k == 'Z': closed = True; continue
            v = sg[1:]
            pp = [_apply(m, v[j], v[j+1]) for j in range(0, len(v), 2)]
            if k == 'M':
                if pts: res.append((False, pts)); pts = []
                cur = pp[0]; pts.append(cur)
            elif k == 'C':
                pts += _bez(cur, pp[0], pp[1], pp[2]); cur = pp[2]
            else:
                pts += pp; cur = pp[-1]
        if pts: res.append((closed, pts))
    return res


def _inside(p, r):
    return r[0] - 1e-9 <= p[0] <= r[2] + 1e-9 and r[1] - 1e-9 <= p[1] <= r[3] + 1e-9


def _clip_seg(a, b, r):
    """Liang-Barsky 线段裁矩形"""
    dx, dy = b[0]-a[0], b[1]-a[1]
    t0, t1 = 0.0, 1.0
    for pp, qq in ((-dx, a[0]-r[0]), (dx, r[2]-a[0]),
                   (-dy, a[1]-r[1]), (dy, r[3]-a[1])):
        if abs(pp) < 1e-12:
            if qq < 0: return None
            continue
        t = qq / pp
        if pp < 0:
            if t > t1: return None
            t0 = max(t0, t)
        else:
            if t < t0: return None
            t1 = min(t1, t)
    return ((a[0]+t0*dx, a[1]+t0*dy), (a[0]+t1*dx, a[1]+t1*dy))


def _clip_poly(pts, closed, r):
    """全在内→原样；全在外→丢；部分相交→逐段裁"""
    ins = [_inside(p, r) for p in pts]
    if all(ins): return [(closed, pts)]
    if not any(ins):
        # 端点都在外但穿越矩形的情形，仍逐段试
        if not any(_clip_seg(pts[i], pts[i+1], r) for i in range(len(pts)-1)):
            return []
    seq = list(pts) + ([pts[0]] if closed else [])
    runs, cur = [], []
    for i in range(len(seq)-1):
        sg = _clip_seg(seq[i], seq[i+1], r)
        if sg is None:
            if len(cur) > 1: runs.append(cur)
            cur = []
            continue
        if not cur: cur = [sg[0]]
        elif abs(cur[-1][0]-sg[0][0]) > 1e-6 or abs(cur[-1][1]-sg[0][1]) > 1e-6:
            if len(cur) > 1: runs.append(cur)
            cur = [sg[0]]
        if abs(cur[-1][0]-sg[1][0]) > 1e-6 or abs(cur[-1][1]-sg[1][1]) > 1e-6:
            cur.append(sg[1])
    if len(cur) > 1: runs.append(cur)
    return [(closed, rr) for rr in runs]


def _clip_rect_of(ref, idmap, m):
    c = idmap.get(_ref_id(ref))
    if c is None: return None
    xs, ys = [], []
    for e in c.iter():
        if not isinstance(e.tag, str): continue
        t = etree.QName(e).localname
        if t == 'rect':
            for cx, cy in ((_num(e.get('x')), _num(e.get('y'))),
                           (_num(e.get('x'))+_num(e.get('width')),
                            _num(e.get('y'))+_num(e.get('height')))):
                p = _apply(m, cx, cy); xs.append(p[0]); ys.append(p[1])
        elif t in ('polygon', 'polyline', 'path', 'circle', 'ellipse'):
            for _, pts in _polys(e, m):
                for p in pts: xs.append(p[0]); ys.append(p[1])
    if not xs: return None
    return (min(xs), min(ys), max(xs), max(ys))


def _to_path(runs):
    """裁剪结果 → 新的 path 元素（已是绝对用户坐标，矩阵用单位阵）"""
    ds = []
    for closed, pts in runs:
        ds.append('M ' + ' L '.join(f'{x:.4f} {y:.4f}' for x, y in pts)
                  + (' Z' if closed else ''))
    e = etree.Element('path'); e.set('d', ' '.join(ds))
    return e


def _preprocess(items, idmap):
    """渐变降级 + clipPath 裁剪。被裁图元换成合成 path，其余原样保真。"""
    out = []
    for kind, el, m, st in items:
        st = dict(st)
        for k in ('fill', 'stroke'):
            if k in st and 'url(' in str(st[k]):
                st[k] = _resolve_paint(st[k], idmap)
        ref = st.get('clip-path')
        if kind != 'geom' or not ref or 'url(' not in str(ref):
            out.append((kind, el, m, st)); continue
        r = _clip_rect_of(ref, idmap, m)
        if r is None:
            out.append((kind, el, m, st)); continue
        runs = []
        for closed, pts in _polys(el, m):
            runs += _clip_poly(pts, closed, r)
        if not runs: continue
        ins = all(_inside(p, r) for _, ps in _polys(el, m) for p in ps)
        if ins:
            out.append((kind, el, m, st))       # 完全在内，保贝塞尔原形
        else:
            st.pop('clip-path', None)
            out.append(('geom', _to_path(runs), (1, 0, 0, 1, 0, 0), st))
    return out


# ---------- 收集图元 ----------
def _svg_viewport(el):
    """嵌套 <svg> 的视口矩阵：translate(x,y) * scale(w/vbw,h/vbh) * translate(-vx,-vy)。"""
    x, y = _num(el.get('x')), _num(el.get('y'))
    vb = el.get('viewBox')
    if vb:
        v = [float(t) for t in re.split(r'[,\s]+', vb.strip()) if t]
        vx, vy, vw, vh = v
        w = _num(el.get('width'), vw)
        h = _num(el.get('height'), vh)
        sx = w / vw if vw else 1.0
        sy = h / vh if vh else 1.0
        return _mat_mul((1, 0, 0, 1, x, y),
                        _mat_mul((sx, 0, 0, sy, 0, 0), (1, 0, 0, 1, -vx, -vy)))
    return (1, 0, 0, 1, x, y)


def _walk(el, mat, st, out, idmap=None):
    tag = etree.QName(el).localname
    m = _mat_mul(mat, _parse_transform(el.get('transform')))
    if tag == 'svg':
        # 嵌套 svg：x/y + viewBox 偏移与缩放
        m = _mat_mul(m, _svg_viewport(el))
    s = _style(el, st)
    if tag == 'g' or tag == 'svg':
        for ch in el:
            if isinstance(ch.tag, str): _walk(ch, m, s, out, idmap)
        return
    if tag in ('defs', 'style', 'title', 'desc', 'metadata', 'clipPath', 'mask', 'pattern'):
        return
    if tag == 'text':
        out.append(('text', el, m, s)); return
    if tag in ('rect', 'circle', 'ellipse', 'line', 'polyline', 'polygon', 'path'):
        out.append(('geom', el, m, s))
        if idmap:
            for which, at_end in (('marker-end', True), ('marker-start', False)):
                ref = el.get(which)
                if ref: _expand_marker(el, m, s, ref, at_end, idmap, out)
        return
    if tag == 'use':
        if not idmap: return
        ref = el.get('href') or el.get('{http://www.w3.org/1999/xlink}href')
        tgt = idmap.get(_ref_id(ref) or (ref or '').lstrip('#'))
        if tgt is None: return
        ux, uy = _num(el.get('x')), _num(el.get('y'))
        um = _mat_mul(m, (1, 0, 0, 1, ux, uy))
        _walk(tgt, um, s, out, idmap)   # 递归深度由 SVG 自身保证无环
        return


# ---------- 写 DrawingML ----------
def _set_fill(spPr, col, alpha):
    for t in ('a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill'):
        for e in spPr.findall(qn(t)): spPr.remove(e)
    if col is None:
        spPr.append(etree.SubElement(spPr, qn('a:noFill')))
        return
    sf = etree.SubElement(spPr, qn('a:solidFill'))
    c = etree.SubElement(sf, qn('a:srgbClr')); c.set('val', col)
    if alpha is not None and alpha < 0.999:
        a = etree.SubElement(c, qn('a:alpha')); a.set('val', str(int(alpha * 100000)))


def _set_line(spPr, col, alpha, w_pt, cap=None, dash=None):
    for e in spPr.findall(qn('a:ln')): spPr.remove(e)
    ln = etree.SubElement(spPr, qn('a:ln'))
    if w_pt: ln.set('w', str(int(w_pt * 12700)))
    if cap in ('round', 'square'): ln.set('cap', 'rnd' if cap == 'round' else 'sq')
    if col is None:
        etree.SubElement(ln, qn('a:noFill'))
    else:
        sf = etree.SubElement(ln, qn('a:solidFill'))
        c = etree.SubElement(sf, qn('a:srgbClr')); c.set('val', col)
        if alpha is not None and alpha < 0.999:
            a = etree.SubElement(c, qn('a:alpha')); a.set('val', str(int(alpha * 100000)))
    if dash:
        d = etree.SubElement(ln, qn('a:prstDash')); d.set('val', 'dash')
    etree.SubElement(ln, qn('a:round'))


def _shape_alpha(shape, fill_alpha=None, line_alpha=None):
    """给 prstGeom 分支补上 SVG 的 fill-opacity / stroke-opacity。"""
    spPr = shape._element.spPr

    def put(sf, a):
        if sf is None or a is None or a >= 0.999:
            return
        clr = sf.find(qn('a:srgbClr'))
        if clr is None:
            return
        for e in clr.findall(qn('a:alpha')):
            clr.remove(e)
        clr.append(clr.makeelement(
            qn('a:alpha'), {'val': str(int(max(0.0, min(1.0, a)) * 100000))}))

    put(spPr.find(qn('a:solidFill')), fill_alpha)
    ln = spPr.find(qn('a:ln'))
    if ln is not None:
        put(ln.find(qn('a:solidFill')), line_alpha)


def _freeform_xml(slide, subs, ox, oy, sx, sy, name):
    """subs 已变换到英寸坐标；ox/oy 为包围盒左上，sx/sy 为英寸→EMU"""
    xs, ys = [], []
    for segs in subs:
        for s in segs:
            if s[0] == 'Z': continue
            v = s[1:]
            xs += v[0::2]; ys += v[1::2]
    if not xs: return None
    x0, y0, x1, y1 = min(xs), min(ys), max(xs), max(ys)
    W = max(x1 - x0, 1e-4); H = max(y1 - y0, 1e-4)
    PW = int(round(W * EMU_IN)); PH = int(round(H * EMU_IN))
    # 路径坐标系：以包围盒为 path w/h，整数 EMU
    sp = etree.SubElement(slide.shapes._spTree, qn('p:sp'))
    nv = etree.SubElement(sp, qn('p:nvSpPr'))
    c = etree.SubElement(nv, qn('p:cNvPr')); c.set('id', str(slide.shapes._next_shape_id)); c.set('name', name)
    etree.SubElement(nv, qn('p:cNvSpPr'))
    etree.SubElement(nv, qn('p:nvPr'))
    spPr = etree.SubElement(sp, qn('p:spPr'))
    xfrm = etree.SubElement(spPr, qn('a:xfrm'))
    off = etree.SubElement(xfrm, qn('a:off')); off.set('x', str(int(round(x0 * EMU_IN)))); off.set('y', str(int(round(y0 * EMU_IN))))
    ext = etree.SubElement(xfrm, qn('a:ext')); ext.set('cx', str(PW)); ext.set('cy', str(PH))
    cg = etree.SubElement(spPr, qn('a:custGeom'))
    etree.SubElement(cg, qn('a:avLst'))
    etree.SubElement(cg, qn('a:gdLst'))
    etree.SubElement(cg, qn('a:ahLst'))
    etree.SubElement(cg, qn('a:cxnLst'))
    rc = etree.SubElement(cg, qn('a:rect'))
    for k in ('l', 't', 'r', 'b'): rc.set(k, k)
    pl = etree.SubElement(cg, qn('a:pathLst'))

    def P(vx, vy):
        return (str(int(round((vx - x0) / W * PW))), str(int(round((vy - y0) / H * PH))))

    for segs in subs:
        closed = segs and segs[-1][0] == 'Z'
        p = etree.SubElement(pl, qn('a:path'))
        p.set('w', str(PW)); p.set('h', str(PH))
        if not closed and _has_fill: p.set('fill', 'none')
        for s in segs:
            if s[0] == 'M':
                e = etree.SubElement(p, qn('a:moveTo')); pt = etree.SubElement(e, qn('a:pt'))
                pt.set('x', P(s[1], s[2])[0]); pt.set('y', P(s[1], s[2])[1])
            elif s[0] == 'L':
                e = etree.SubElement(p, qn('a:lnTo')); pt = etree.SubElement(e, qn('a:pt'))
                pt.set('x', P(s[1], s[2])[0]); pt.set('y', P(s[1], s[2])[1])
            elif s[0] == 'C':
                e = etree.SubElement(p, qn('a:cubicBezTo'))
                for i in (1, 3, 5):
                    pt = etree.SubElement(e, qn('a:pt'))
                    xx, yy = P(s[i], s[i + 1]); pt.set('x', xx); pt.set('y', yy)
            elif s[0] == 'Z':
                etree.SubElement(p, qn('a:close'))
    tx = etree.SubElement(sp, qn('p:txBody'))
    etree.SubElement(tx, qn('a:bodyPr'))
    etree.SubElement(tx, qn('a:lstStyle'))
    etree.SubElement(tx, qn('a:p'))
    return sp, spPr


_has_fill = False



def _rect_boxes(items):
    """收集所有闭合图形的外接框（SVG 坐标系），用于文字自适应。"""
    boxes = []
    for kind, el, m, st in items:
        if kind != 'geom':
            continue
        for closed, pts in _polys(el, m):
            if not closed or len(pts) < 3:
                continue
            xs = [p[0] for p in pts]
            ys = [p[1] for p in pts]
            boxes.append((min(xs), min(ys), max(xs), max(ys)))
    return boxes


def _fit_box(boxes, px, py, fs):
    """找包含该文字锚点的最小矩形；返回可用内宽（SVG 单位）"""
    best = None
    for bx0, by0, bx1, by1 in boxes:
        if bx0 - 0.5 <= px <= bx1 + 0.5 and by0 - fs <= py <= by1 + fs * 0.4:
            a = (bx1 - bx0) * (by1 - by0)
            if best is None or a < best[0]: best = (a, bx1 - bx0)
    return best[1] if best else None


def svg_draw(slide, svg_text, x, y, w, h=None, name_prefix='SVG', text_font='MiSans',
             drop_bg=True, autofit_text=True):
    """把 SVG 画成原生形状。x/y/w/h 单位英寸；h=None 时按 viewBox 比例。
    返回创建的 shape 列表（text 返回 python-pptx 形状，几何返回 lxml 元素）。"""
    root = etree.fromstring(svg_text.encode('utf-8') if isinstance(svg_text, str) else svg_text)
    vb = root.get('viewBox')
    if vb:
        v = [float(t) for t in re.split(r'[,\s]+', vb.strip()) if t]
        vx, vy, vw, vh = v
    else:
        vx = vy = 0.0
        vw = _num(root.get('width'), 100); vh = _num(root.get('height'), 100)
    if h is None: h = w * vh / vw
    kx = w / vw; ky = h / vh
    idmap = {}
    for e in root.iter():
        if isinstance(e.tag, str) and e.get('id'): idmap[e.get('id')] = e
    items = []
    base = _style(root, {})
    for ch in root:
        if isinstance(ch.tag, str):
            _walk(ch, (1, 0, 0, 1, -vx, -vy), base, items, idmap)
    if drop_bg:
        items = [it for it in items
                 if not (it[0] == 'geom' and _is_bg(it[1], vw, vh, vx, vy))]
    items = _preprocess(items, idmap)
    boxes = _rect_boxes(items) if autofit_text else []
    made = []
    global _has_fill
    for i, (kind, el, m, st) in enumerate(items):
        if kind == 'text':
            tx = _num(el.get('x')); ty = _num(el.get('y'))
            px, py = _apply(m, tx, ty)
            fs = _num(st.get('font-size'), 14)
            content = ''.join(el.itertext()).strip()
            if not content: continue
            anchor = st.get('text-anchor', 'start')
            col, al = _alpha(st, 'fill')
            bold = (str(st.get('font-weight', '')) in ('bold', '700', '800', '900')
                    or 'text-bold' in (el.get('class') or ''))
            # 用估宽给文本框，靠对齐实现 anchor
            from cec_lib import tw, set_font
            pt = fs * kx * 72          # SVG 单位→英寸→pt
            # D2 等工具按自带字体算框宽，换 MiSans 后可能撑破：按最小外接矩形收字号
            if boxes:
                bw = _fit_box(boxes, px, py, fs)
                if bw:
                    avail = bw * kx - 0.10
                    t0 = tw(content, pt, bold)
                    if t0 > avail > 0:
                        pt = max(pt * avail / t0, pt * 0.72)
            tw_in = tw(content, pt, bold)
            if anchor == 'middle': bx = x + px * kx - tw_in / 2 - 0.05
            elif anchor == 'end':  bx = x + px * kx - tw_in - 0.10
            else:                  bx = x + px * kx - 0.05
            bw_in, bh_in = tw_in + 0.20, pt / 72 * 1.5
            by = y + py * ky - pt / 72 * 0.86
            # SVG 绕锚点旋转，PowerPoint 绕框中心旋转：先按锚点补偿中心位置
            ang = math.degrees(math.atan2(m[1], m[0]))
            if abs(ang) > 0.01:
                ax, ay = x + px * kx, y + py * ky
                cx0, cy0 = bx + bw_in / 2, by + bh_in / 2
                vx, vy = cx0 - ax, cy0 - ay
                ca, sa = math.cos(math.radians(ang)), math.sin(math.radians(ang))
                cx, cy = ax + vx * ca - vy * sa, ay + vx * sa + vy * ca
                bx, by = cx - bw_in / 2, cy - bh_in / 2
            tb = slide.shapes.add_textbox(Inches(bx), Inches(by),
                                          Inches(bw_in), Inches(bh_in))
            if abs(ang) > 0.01: tb.rotation = ang
            tf = tb.text_frame; tf.word_wrap = False
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.TOP
            p = tf.paragraphs[0]
            p.alignment = {'start': PP_ALIGN.LEFT, 'middle': PP_ALIGN.CENTER,
                           'end': PP_ALIGN.RIGHT}.get(anchor, PP_ALIGN.LEFT)
            r = p.add_run(); r.text = content
            set_font(r, round(pt, 1), bold, RGBColor.from_string(col or '202936'),
                     latin=text_font, ea=text_font)
            made.append(tb)
            continue

        subs = _shape_subpaths(el)
        if not subs: continue
        tsubs = []
        for segs in subs:
            ts = []
            for s in segs:
                if s[0] == 'Z': ts.append(s); continue
                v = s[1:]
                pts = [_apply(m, v[j], v[j + 1]) for j in range(0, len(v), 2)]
                flat = [c for p in pts for c in (x + p[0] * kx, y + p[1] * ky)]
                ts.append((s[0], *flat))
            tsubs.append(ts)
        fc, fa = _alpha(st, 'fill')
        lc, la = _alpha(st, 'stroke')
        # SVG 默认 fill 黑；显式 none 才无填充
        if 'fill' not in st and fc is None: fc, fa = '000000', 1.0
        lw = _num(st.get('stroke-width'), 1.0) * kx * 72 if lc else 0
        _has_fill = fc is not None
        tag = etree.QName(el).localname
        # 规则图形走 prstGeom，保持可拖拽调整
        prim = None
        if tag == 'rect' and not el.get('rx') and not el.get('ry') and _is_axis_aligned(m):
            prim = MSO_SHAPE.RECTANGLE
        elif tag in ('circle', 'ellipse') and _is_axis_aligned(m):
            prim = MSO_SHAPE.OVAL
        if prim is not None:
            xs = [c for segs in tsubs for s in segs if s[0] != 'Z' for c in s[1::2]]
            ys = [c for segs in tsubs for s in segs if s[0] != 'Z' for c in s[2::2]]
            bx, by = min(xs), min(ys)
            bw, bh = max(xs) - bx, max(ys) - by
            sh = slide.shapes.add_shape(prim, Inches(bx), Inches(by),
                                        Inches(max(bw, 1e-3)), Inches(max(bh, 1e-3)))
            sh.shadow.inherit = False
            if fc: sh.fill.solid(); sh.fill.fore_color.rgb = RGBColor.from_string(fc)
            else: sh.fill.background()
            if lc:
                sh.line.color.rgb = RGBColor.from_string(lc); sh.line.width = Pt(lw)
            else: sh.line.fill.background()
            _shape_alpha(sh, fa, la)
            made.append(sh); continue
        if tag == 'rect' and (el.get('rx') or el.get('ry')) and _is_axis_aligned(m):
            xs = [c for segs in tsubs for s in segs if s[0] != 'Z' for c in s[1::2]]
            ys = [c for segs in tsubs for s in segs if s[0] != 'Z' for c in s[2::2]]
            bx, by = min(xs), min(ys)
            bw, bh = max(xs) - bx, max(ys) - by
            sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bx), Inches(by),
                                        Inches(max(bw, 1e-3)), Inches(max(bh, 1e-3)))
            r_in = _num(el.get('rx') or el.get('ry')) * kx
            try: sh.adjustments[0] = max(0.0, min(0.5, r_in / min(bw, bh)))
            except Exception: pass
            sh.shadow.inherit = False
            if fc: sh.fill.solid(); sh.fill.fore_color.rgb = RGBColor.from_string(fc)
            else: sh.fill.background()
            if lc:
                sh.line.color.rgb = RGBColor.from_string(lc); sh.line.width = Pt(lw)
            else: sh.line.fill.background()
            _shape_alpha(sh, fa, la)
            made.append(sh); continue

        res = _freeform_xml(slide, tsubs, x, y, kx, ky, f'{name_prefix} {i+1}')
        if res is None: continue
        sp, spPr = res
        _set_fill(spPr, fc, fa)
        _set_line(spPr, lc, la, lw, st.get('stroke-linecap'), st.get('stroke-dasharray'))
        made.append(sp)
    return made


def _is_axis_aligned(m):
    a, b, c, d, e, f = m
    return abs(b) < 1e-9 and abs(c) < 1e-9
