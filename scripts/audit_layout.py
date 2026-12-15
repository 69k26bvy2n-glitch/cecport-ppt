#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""复杂版面机械预检 —— AI 视觉评审的前置步骤（V1.2）。

用法:
    python3 audit_layout.py deck.pptx [--min-body 14] [--min-cap 9]
                              [--pad 0.26] [--marker 0.03] [--no-marker]

检查项（**只报候选，结论靠看图**）:
  A 文字越界     文字墨迹越出画布 / 压页脚带（y>7.02）
  B 文字重叠     两个文本框墨迹区相交（≥30% 小者面积）
  C 文字被遮挡   后绘制（z-order 更靠前）的实心形状/图片盖住文字墨迹区 ≥40%
  D 字号过小     run 字号 < --min-cap（文本框 + 原生表格 run）；正文档（< --min-body）单独计数
  E 白卡内边距   白卡内内容距卡边 < --pad（0.26 是最小值）；另查中心在卡内却越出卡边的溢出
  F 行首标记对齐 标记中心 vs 文字首行/整块墨迹中心，两者都偏 > --marker
  G 字号分布     全本 run 字号直方图（含表格 run；人工判断「同一份 PPT 同正文字号」）

已知假阳性（都是标准写法，不要为消警改组件）:
  - header() 标题框 w9.90 → x+w=10.71 触发 logo 区告警
  - 页码框 y6.89 h0.22 → 7.11 触发压页脚告警
  - 整页 BG 矩形同时触发 logo 区与页脚带告警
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


def is_solid(sh):
    try:
        return sh.fill.type == 1
    except Exception:
        return False


def is_white_card(sh):
    if sh.shape_type != MSO_SHAPE_TYPE.AUTO_SHAPE:
        return False
    try:
        if sh.fill.type != 1 or str(sh.fill.fore_color.rgb) != "FFFFFF":
            return False
    except Exception:
        return False
    w, h = inch(sh.width), inch(sh.height)
    return w > 1.2 and h > 0.7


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
    a = ap.parse_args()

    prs = Presentation(a.pptx)
    cnt = Counter()
    sizes = Counter()
    tiny, bodyish = [], []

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
                elif s2.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and is_solid(s2):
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

        # ---- F 行首标记对齐 ----
        if a.no_marker:
            continue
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
          f"D 过小 {cnt['D']} · E 内边距 {cnt['E']} · F 标记 {cnt['F']}")
    print(f"正文档（<{a.min_body}pt）run 数 {len(bodyish)}")
    print("字号分布（按字符数）：")
    for pt, n in sorted(sizes.items(), reverse=True):
        print(f"  {pt:>6}pt  {n:>5}  {'█' * max(1, int(n / max(sizes.values()) * 40))}")
    print("\n脚本只报候选，结论靠看图；已知假阳性见文件头。")


if __name__ == "__main__":
    main()
