#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""复杂版面机械预检 —— AI 视觉评审的前置步骤（V1.2；V2.1 增 H 项组织层候选粗筛；V2.2 补竖轨与嵌入视频信号）。

用法:
    python3 audit_layout.py deck.pptx [--min-body 14] [--min-cap 9]
                              [--pad 0.26] [--marker 0.03] [--no-marker] [--no-structure]

检查项（**只报候选，结论靠看图**）:
  A 文字越界     文字墨迹越出画布 / 压页脚带（y>7.02）
  B 文字重叠     两个文本框墨迹区相交（≥30% 小者面积）
  C 文字被遮挡   后绘制（z-order 更靠前）的实心形状/图片盖住文字墨迹区 ≥40%
  D 字号过小     run 字号 < --min-cap（文本框 + 原生表格 run）；正文档（< --min-body）单独计数
  E 白卡内边距   白卡内内容距卡边 < --pad（0.26 是最小值）；另查中心在卡内却越出卡边的溢出
  F 行首标记对齐 标记中心 vs 文字首行/整块墨迹中心，两者都偏 > --marker
  G 字号分布     全本 run 字号直方图（含表格 run；人工判断「同一份 PPT 同正文字号」）
  H 组织层候选   V2.1：粗筛「只有白卡+标题+段落」的组织层缺位候选页，并给出占非豁免页比例（参考上限 10%）。
                 只看几何信号（内容大图/表格/原生图、大数字、正文轴线、彩色块组、圆/自由节点组），
                 封面/章节等少字大字页豁免；识别不了的手工排版请按页序表与看图判断。

已知假阳性（都是标准写法，不要为消警改组件）:
  - header() 标题框 w9.90 → x+w=10.71 触发 logo 区告警
  - 页码框 y6.89 h0.22 → 7.11 触发压页脚告警
  - 整页 BG 矩形同时触发 logo 区与页脚带告警

H 项已知盲区（V2.2 收编六页型时发现，已补 rails / MEDIA 信号）:
  - 分组轨（B7 group_rail）的圆角竖轨宽 0.05in，原 is_line 只认 ≤0.035 的发丝线，
    会把「左组名 + 右编号条目」这种结构明显的页误报成「缺组织层」。现已补
    「细长竖轨」信号（0.035 < 宽 ≤ 0.12 且高 ≥ 0.8，≥2 条即算有组织层）。
  - 编号小方块组（0.24 见方、彩色）面积总和常 < 1.5，cblocks 判不出来，同样靠 rails 兜底。
  - 嵌入视频（MEDIA）原先不算内容图，会把「视频 + 白卡 + 标记」页误报成候选；现已计入 content_pics。
"""
import argparse
import os
import sys
from collections import Counter

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR

E = 914400.0
CW, CH = 13.333, 7.5          # 画布（in）
FOOT_Y = 7.02                 # 页脚带上缘
LOGO_X, LOGO_Y = 10.55, 1.00  # logo 保护区 x≥10.55, y≤1.00

# ---- 可选：借用 cec_lib 的真实字重量宽 ----
try:
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import cec_lib as _C
    TW = _C.tw
except Exception:                                    # 没有 cec_lib 也能跑
    TW = None


def tw(text, pt, bold=False):
    if TW is not None:
        try:
            return TW(text, pt, bold)
        except Exception:
            pass
    w = 0.0
    for ch in text:
        if ord(ch) > 0x2E80:
            w += 1.0
        elif ch.isdigit():
            w += 0.60
        elif ch.isupper():
            w += 0.68
        elif ch == " ":
            w += 0.30
        else:
            w += 0.55
    return w * pt / 72.0


def inch(v):
    return v / E


def _emu(v, default):
    return inch(v) if v is not None else default


def para_size(p):
    sizes = [r.font.size.pt for r in p.runs if r.font.size]
    return max(sizes) if sizes else 18.0


def para_spacing(p):
    sp = p.line_spacing
    return float(sp) if isinstance(sp, (int, float)) else 1.0


def para_width(p):
    return sum(tw(r.text, r.font.size.pt if r.font.size else 18.0,
                  bool(r.font.bold)) for r in p.runs)


def text_info(sh):
    """返回文本框的墨迹框估算。None = 不是有字的文本框。"""
    if not sh.has_text_frame:
        return None
    tf = sh.text_frame
    if not tf.text.strip():
        return None
    try:
        x, y = inch(sh.left), inch(sh.top)
        w, h = inch(sh.width), inch(sh.height)
    except Exception:
        return None
    il = _emu(tf.margin_left, 0.05)
    ir = _emu(tf.margin_right, 0.05)
    it = _emu(tf.margin_top, 0.025)
    ib = _emu(tf.margin_bottom, 0.025)
    aw = max(0.05, w - il - ir)
    wrap = tf.word_wrap is not False
    n, maxw = 0, 0.0
    for p in tf.paragraphs:
        t = "".join(r.text for r in p.runs)
        pw = para_width(p)
        maxw = max(maxw, pw)
        if not t:
            n += 1
        elif wrap and pw > aw:
            n += int(pw / aw) + (1 if pw % aw else 0)
        else:
            n += 1
    n = max(n, 1)
    size = para_size(tf.paragraphs[0])
    lh = para_spacing(tf.paragraphs[0]) * 1.2 * size / 72.0
    anchor = tf.vertical_anchor
    if anchor == MSO_ANCHOR.MIDDLE:
        top = y + (h - n * lh) / 2.0
    elif anchor == MSO_ANCHOR.BOTTOM:
        top = y + h - ib - n * lh
    else:
        top = y + it
    if (not wrap) or maxw <= aw:
        iw = max(0.02, min(aw, maxw))
        al = tf.paragraphs[0].alignment
        if al is not None and "CENTER" in str(al):
            ix = x + il + (aw - iw) / 2.0
        elif al is not None and "RIGHT" in str(al):
            ix = x + w - ir - iw
        else:
            ix = x + il
    else:
        iw, ix = aw, x + il
    ih = min(max(0.02, h - it - ib), n * lh)
    return dict(sh=sh, x=x, y=y, w=w, h=h, ix=ix, iy=top, iw=iw, ih=ih,
                size=size, n=n, lh=lh, text=tf.text.replace("\n", "/")[:22])


def shape_runs(sh):
    """遍历文本框和原生表格里的 run；表格没有 has_text_frame，旧版审计会漏掉。"""
    if sh.has_text_frame:
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                yield r
    elif getattr(sh, "has_table", False) and sh.has_table:
        for row in sh.table.rows:
            for cell in row.cells:
                for p in cell.text_frame.paragraphs:
                    for r in p.runs:
                        yield r


def _is_pageno(txt):
    """页码（'02 / 21'）压页脚带是标准写法，不报"""
    import re
    return bool(re.fullmatch(r"\s*\d+\s*/\s*\d+\s*", txt.replace("/", " / ")))


def fill_hexes(sh):
    """(是否不透明填充, 颜色 hex 列表)。实底返回 1 个；渐变返回全部 stop。
    V2.2 起允许同色系明度渐变 —— 渐变块对审计不能隐形：遮挡判定、彩块信号、卡片识别都要认它，
    否则渐变页会被误报成「缺组织层」，渐变卡也会漏掉内边距检查。"""
    try:
        ft = sh.fill.type
    except Exception:
        return False, []
    if ft == 1:                                    # MSO_FILL.SOLID
        try:
            return True, [str(sh.fill.fore_color.rgb)]
        except Exception:
            return True, []
    if ft == 3:                                    # MSO_FILL.GRADIENT
        out = []
        try:
            for st in sh.fill.gradient_stops:
                try:
                    out.append(str(st.color.rgb))
                except Exception:
                    pass
        except Exception:
            pass
        return True, out
    return False, []


def _hue_sat(hx):
    """(色相 0–360, HSV 饱和度 0–1)，输入 6 位 hex。"""
    try:
        r, g, b = (int(hx[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
    except Exception:
        return 0.0, 0.0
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


def is_decor_gradient(hxs):
    """跨色相渐变（蓝→橙官方装饰线）不承担内容组织，不计入 H 项组织层信号 ——
    否则一页只有几根装饰渐变线，就会把「缺组织层」的真问题盖掉。
    同色系明度渐变（V2.2 允许的内容块）照常计入。"""
    if len(hxs) < 2:
        return False
    chroma = [(h, s) for h, s in (_hue_sat(x) for x in hxs) if s >= 0.08]
    for i in range(len(chroma) - 1):
        dh = abs(chroma[i][0] - chroma[i + 1][0]); dh = min(dh, 360 - dh)
        if dh > 12:
            return True
    return False


def is_filled(sh):
    """实底或渐变 —— 都是不透明填充，都会遮挡文字（V2.2 起渐变也算）。"""
    return fill_hexes(sh)[0]


def is_white_card(sh):
    if sh.shape_type != MSO_SHAPE_TYPE.AUTO_SHAPE:
        return False
    ok, hxs = fill_hexes(sh)
    if not ok or "FFFFFF" not in hxs:      # 白→浅蓝这类渐变卡仍按白卡查内边距
        return False
    w, h = inch(sh.width), inch(sh.height)
    return w > 1.2 and h > 0.7


def structure_signals(shapes):
    """V2.1 H 项：返回 (是否有组织层信号, 指标 dict, 豁免原因 or None)。只作粗筛候选，不判死刑。"""
    content_pics = 0
    has_tbl_chart = False
    big_num_runs = 0
    max_pt = 0.0
    axis_lines = 0
    rails = 0
    node_shapes = 0
    cblocks = 0
    carea = 0.0
    max_area_block = 0.0
    total_chars = 0
    for sh in shapes:
        try:
            x, y = inch(sh.left), inch(sh.top)
            w, h = inch(sh.width), inch(sh.height)
        except Exception:
            continue
        if w >= 12.5 and h >= 7.0:          # 整页背景不计
            continue
        st = sh.shape_type
        if st in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.MEDIA) \
                and w >= 1.2 and h >= 0.8 and y < 7.0:
            content_pics += 1
        if (getattr(sh, "has_table", False) and sh.has_table) or getattr(sh, "has_chart", False):
            has_tbl_chart = True
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    t = r.text.strip()
                    total_chars += len(t)
                    if r.font.size and t:
                        pt = r.font.size.pt
                        max_pt = max(max_pt, pt)
                        if pt >= 32 and any(ch.isdigit() for ch in r.text):
                            big_num_runs += 1
        if 1.10 < y < 6.95:                 # 正文区，排除页眉页脚带
            is_line = (st == MSO_SHAPE_TYPE.LINE) or (h <= 0.035 and w >= 0.8) or (w <= 0.035 and h >= 0.8)
            if is_line and max(w, h) >= 0.5:
                axis_lines += 1
            auto_nm = str(sh.auto_shape_type) if st == MSO_SHAPE_TYPE.AUTO_SHAPE else ""
            in_bounds = not (x < -0.01 or y < -0.01 or x + w > CW + 0.01 or y + h > FOOT_Y)
            # V2.2 补：细长竖轨（分组轨 / 时间轨）。is_line 只认 ≤0.035 的发丝线，
            # 0.05 宽的圆角竖轨会被漏判 —— 这是已知盲区，不是「缺组织层」。
            if in_bounds and 0.035 < w <= 0.12 and h >= 0.8:
                rails += 1
            if in_bounds and (st == MSO_SHAPE_TYPE.FREEFORM or "OVAL" in auto_nm):
                if max(w, h) >= 0.12:
                    node_shapes += 1
            try:
                ok, hxs = fill_hexes(sh)
                if ok and hxs and not is_decor_gradient(hxs) \
                        and any(hx not in ("FFFFFF", "F3F5F8", "F2F7FC", "E7F0F8") for hx in hxs) \
                        and w > 0.08 and h > 0.06 and w * h >= 0.05:
                    # 排除：跨出画布/页脚边界的装饰圆、页眉官方竖条、白卡上的左上角小方块标题记号（≤0.14 见方）
                    bleed_bg = (x < -0.01 or y < -0.01 or x + w > CW + 0.01 or y + h > FOOT_Y)
                    corner_dot = (w <= 0.14 and h <= 0.14)
                    if not (bleed_bg or corner_dot or (x < 0.85 and w < 0.14 and h < 0.85)):
                        cblocks += 1
                        carea += w * h
                        max_area_block = max(max_area_block, w * h)
            except Exception:
                pass
    org = (content_pics >= 1 or has_tbl_chart or big_num_runs >= 1 or max_pt >= 48
           or axis_lines >= 3
           or rails >= 2
           or ((cblocks >= 3 and carea >= 1.5) or max_area_block >= 4.0)
           or node_shapes >= 3)
    exempt = None
    if total_chars < 45 and max_pt >= 40:
        exempt = "少字大字页"
    elif total_chars < 12:
        exempt = "近空白页"
    m = dict(pics=content_pics, tbl=has_tbl_chart, bignum=big_num_runs, maxpt=max_pt,
             lines=axis_lines, rails=rails, nodes=node_shapes, cblocks=cblocks,
             carea=carea, chars=total_chars)
    return org, m, exempt


def inter(a, b):
    """两墨迹框的交集面积与各自面积"""
    ox = min(a["ix"] + a["iw"], b["ix"] + b["iw"]) - max(a["ix"], b["ix"])
    oy = min(a["iy"] + a["ih"], b["iy"] + b["ih"]) - max(a["iy"], b["iy"])
    if ox <= 0 or oy <= 0:
        return 0.0, 0.0, 0.0
    ar = ox * oy
    return ar, a["iw"] * a["ih"], b["iw"] * b["ih"]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--min-body", type=float, default=14.0)
    ap.add_argument("--min-cap", type=float, default=9.0)
    ap.add_argument("--pad", type=float, default=0.26)
    ap.add_argument("--marker", type=float, default=0.03)
    ap.add_argument("--no-marker", action="store_true")
    ap.add_argument("--no-structure", action="store_true",
                    help="关闭 V2.1 H 项组织层候选粗筛")
    a = ap.parse_args()

    prs = Presentation(a.pptx)
    cnt = Counter()
    sizes = Counter()
    tiny, bodyish = [], []
    h_cands, h_exempt = [], []
    n_slides = len(prs.slides)

    for si, slide in enumerate(prs.slides, 1):
        shapes = list(slide.shapes)
        texts = [(i, t) for i, sh in enumerate(shapes)
                 if (t := text_info(sh)) is not None]

        # ---- D 字号分布 ----
        for sh in shapes:
            for r in shape_runs(sh):
                if not r.text.strip() or not r.font.size:
                    continue
                pt = r.font.size.pt
                sizes[round(pt, 1)] += len(r.text.strip())
                if pt < a.min_cap and not _is_pageno(r.text.strip()):
                    tiny.append((si, pt, r.text[:16]))
                elif pt < a.min_body:
                    bodyish.append((si, pt, r.text[:16]))

        # ---- A 文字越界 ----
        for _, t in texts:
            x1, y1 = t["ix"] + t["iw"], t["iy"] + t["ih"]
            over = max(0 - t["ix"], 0 - t["iy"], x1 - CW, y1 - CH)
            if over > 0.02:
                cnt["A"] += 1
                print(f"[A 越界] P{si} 超出 {over:.2f}in  «{t['text']}»")
            if y1 > FOOT_Y + 0.02 and not _is_pageno(t["text"]):
                cnt["A"] += 1
                print(f"[A 压页脚] P{si} 墨迹底 {y1:.2f} > {FOOT_Y}  «{t['text']}»")
            if x1 > LOGO_X and t["iy"] < LOGO_Y:
                cnt["A"] += 1
                print(f"[A 进 logo 区] P{si} x1={x1:.2f} y={t['iy']:.2f}  «{t['text']}»")

        # ---- B 文字重叠 ----
        for i in range(len(texts)):
            for j in range(i + 1, len(texts)):
                _, p = texts[i]
                _, q = texts[j]
                ar, pa, pb = inter(p, q)
                if ar <= 0:
                    continue
                if ar >= 0.30 * min(pa, pb) and ar > 0.012:
                    cnt["B"] += 1
                    print(f"[B 重叠] P{si} {ar:.3f}in²  «{p['text']}» × «{q['text']}»")

        # ---- C 文字被遮挡 ----
        for zi, t in texts:
            for zj in range(zi + 1, len(shapes)):
                s2 = shapes[zj]
                if s2.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    pass
                elif s2.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and is_filled(s2):
                    pass
                else:
                    continue
                try:
                    bx0, by0 = inch(s2.left), inch(s2.top)
                    bx1, by1 = bx0 + inch(s2.width), by0 + inch(s2.height)
                except Exception:
                    continue
                ox = min(bx1, t["ix"] + t["iw"]) - max(bx0, t["ix"])
                oy = min(by1, t["iy"] + t["ih"]) - max(by0, t["iy"])
                if ox <= 0 or oy <= 0:
                    continue
                if ox * oy >= 0.40 * t["iw"] * t["ih"]:
                    cnt["C"] += 1
                    print(f"[C 遮挡] P{si} z{zj} 盖住 «{t['text']}» "
                          f"（{ox * oy / (t['iw'] * t['ih']) * 100:.0f}%）")
                    break

        # ---- E 白卡内边距 ----
        for c in [sh for sh in shapes if is_white_card(sh)]:
            cx0, cy0 = inch(c.left), inch(c.top)
            cx1, cy1 = cx0 + inch(c.width), cy0 + inch(c.height)
            th = a.pad if (cx1 - cx0) > 1.6 else 0.14   # 小节点标签卡例外
            for sh in shapes:
                if sh.shape_id == c.shape_id or not hasattr(sh, "left"):
                    continue
                ti = text_info(sh)
                if ti is not None:                      # 文本用墨迹框，避免整高文本框误报
                    x0, y0 = ti["ix"], ti["iy"]
                    x1, y1 = x0 + ti["iw"], y0 + ti["ih"]
                elif sh.shape_type == MSO_SHAPE_TYPE.PICTURE or sh.has_table:
                    try:
                        x0, y0 = inch(sh.left), inch(sh.top)
                        x1, y1 = x0 + inch(sh.width), y0 + inch(sh.height)
                    except Exception:
                        continue
                else:
                    continue        # 无字色块/发丝线是卡面装饰，贴边不算内容（design-spec §3.1 例外）
                if x1 - x0 < 0.08 or (x1 - x0) > (cx1 - cx0) or (y1 - y0) > (cy1 - cy0):
                    continue
                # 溢出：中心落在卡内、边界却越出卡外（旧版只查完全在卡内的内容，会漏）
                mx, my = (x0 + x1) / 2.0, (y0 + y1) / 2.0
                if cx0 < mx < cx1 and cy0 < my < cy1:
                    over = max(cx0 - x0, cy0 - y0, x1 - cx1, y1 - cy1)
                    if over > 0.02:
                        cnt["E"] += 1
                        label = sh.text_frame.text[:18].replace("\n", "/") \
                            if sh.has_text_frame else str(sh.shape_type)
                        print(f"[E 溢出] P{si} 越出 {over:.2f}in  «{label}»")
                        continue
                if not (x0 >= cx0 - 0.02 and y0 >= cy0 - 0.02
                        and x1 <= cx1 + 0.02 and y1 <= cy1 + 0.02):
                    continue
                d = min(x0 - cx0, y0 - cy0, cx1 - x1, cy1 - y1)
                if d < th - 0.06:
                    cnt["E"] += 1
                    label = sh.text_frame.text[:18].replace("\n", "/") \
                        if sh.has_text_frame else str(sh.shape_type)
                    print(f"[E 内边距] P{si} {d:.2f}in < {th}  «{label}»")

        # ---- H 组织层缺位候选（V2.1；只报候选）----
        if not a.no_structure:
            org, hm, hexempt = structure_signals(shapes)
            if hexempt:
                h_exempt.append(si)
            elif not org:
                h_cands.append(si)
                cnt["H"] += 1
                print(f"[H 组织层候选] P{si} 缺轴/带/图/表/大数字/色块组信号 "
                      f"(字数 {hm['chars']}, 彩块 {hm['cblocks']}/{hm['carea']:.2f}in², "
                      f"线 {hm['lines']}, 竖轨 {hm['rails']}, 节点 {hm['nodes']})")

        # ---- F 行首标记对齐 ----
        if not a.no_marker:
            marks = []
            for sh in shapes:
                try:
                    x, y, w, h = inch(sh.left), inch(sh.top), inch(sh.width), inch(sh.height)
                except Exception:
                    continue
                if sh.has_text_frame and sh.text_frame.text.strip():
                    continue
                if sh.shape_type == MSO_SHAPE_TYPE.PICTURE and w <= 0.60 and h <= 0.60:
                    marks.append((x, y, w, h, "pic"))
                elif sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and \
                        ((w <= 0.60 and h <= 0.60) or (w <= 0.14 and h <= 0.45)):
                    marks.append((x, y, w, h, "shape"))
            for (mx, my, mw, mh, kind) in marks:
                mcy = my + mh / 2.0
                for _, t in texts:
                    gap = t["x"] - (mx + mw)
                    if gap < -0.05 or gap > 0.45:
                        continue
                    if mcy < t["y"] - 0.10 or mcy > t["y"] + t["h"] + 0.10:
                        continue
                    first = t["iy"] + 0.017 + 0.48 * t["size"] / 72.0
                    block = first + (t["n"] - 1) * t["lh"] / 2.0
                    d1, d2 = mcy - first, mcy - block
                    if abs(d1) > a.marker and abs(d2) > a.marker:
                        cnt["F"] += 1
                        print(f"[F 标记] P{si} {kind}@({mx:.2f},{my:.2f}) "
                              f"Δ首行={d1:+.3f} Δ整块={d2:+.3f}  «{t['text']}»")

    # ---- D 汇总 ----
    for si, pt, txt in tiny:
        cnt["D"] += 1
        print(f"[D 过小] P{si} {pt}pt  «{txt}»")
    print("\n=== 汇总 ===")
    print(f"A 越界/压页脚 {cnt['A']} · B 重叠 {cnt['B']} · C 遮挡 {cnt['C']} · "
          f"D 过小 {cnt['D']} · E 内边距 {cnt['E']} · F 标记 {cnt['F']} · H 组织层候选 {cnt['H']}")
    if not a.no_structure:
        denom = n_slides - len(h_exempt)
        pct_all = cnt['H'] / n_slides * 100 if n_slides else 0
        pct_denom = cnt['H'] / denom * 100 if denom else 0
        adj = [(p, q) for p, q in zip(h_cands, h_cands[1:]) if q == p + 1]
        print(f"H 汇总：组织层候选 {len(h_cands)}/{n_slides} 页（占全部 {pct_all:.1f}%、"
              f"占非豁免 {denom} 页 {pct_denom:.1f}%；L1 参考上限 10%）"
              + (f"；豁免 {len(h_exempt)} 页 {h_exempt}" if h_exempt else ""))
        if adj:
            print(f"H 相邻候选提醒：{adj}（相邻纯段落页建议换招式）")
    print(f"正文档（<{a.min_body}pt）run 数 {len(bodyish)}")
    print("字号分布（按字符数）：")
    for pt, n in sorted(sizes.items(), reverse=True):
        print(f"  {pt:>6}pt  {n:>5}  {'█' * max(1, int(n / max(sizes.values()) * 40))}")
    print("\n脚本只报候选，结论靠看图；已知假阳性见文件头。")


if __name__ == "__main__":
    main()
