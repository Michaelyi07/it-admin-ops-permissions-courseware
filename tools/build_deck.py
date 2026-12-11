# -*- coding: utf-8 -*-
"""build_deck.py — IT 管理员培训课件 全量构建：PPTX（含每页备注）+ PDF 导出 + architecture.svg 源文件。

单一内容正源 content_3204.py → 两个发射器（python-pptx / reportlab），页码寄存器驱动 TOC。
画布 16:9（338.67×190.5mm = 960×540pt）。
"""
from __future__ import annotations

import csv
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
sys.stdout.reconfigure(encoding="utf-8", errors="replace")

import content_3204 as C

MMPT = 72.0 / 25.4
W, H, M = C.SLIDE_W, C.SLIDE_H, C.M
NAVY = "#1F2A44"; CREAM = "#E8DCC8"; ACCENT = "#E4572E"; PAPER = "#FFFFFF"; INK = "#2B2B2B"
NAVY_T12 = "#E3E5EA"; NAVY_T25 = "#C5CAD6"; CREAM_T50 = "#F3EFE4"; ACCENT_T10 = "#FAF0EC"
FAMILY = "Noto Sans SC"

def hx(key):
    return {"navy": NAVY, "cream": CREAM, "accent": ACCENT, "paper": PAPER, "ink": INK,
            "navy_t12": NAVY_T12, "navy_t25": NAVY_T25, "cream_t50": CREAM_T50,
            "accent_t10": ACCENT_T10}.get(key, key)

# ---------------------------------------------------------------- helpers
def wrap_cjk(s, max_units):
    lines, cur, cur_w = [], "", 0.0
    for ch in s:
        w = 0.5 if ord(ch) < 0x2E80 else 1.0
        if cur_w + w > max_units and cur:
            lines.append(cur); cur, cur_w = ch, w
        else:
            cur += ch; cur_w += w
    if cur:
        lines.append(cur)
    return lines

def base_y(y_top, size_pt):
    return y_top + size_pt * 0.82 * C.MM and 0  # unused placeholder (kept for symmetry)

def by(y_top, size_pt):
    return y_top + size_pt * 0.82 * (25.4 / 72.0)

REG = C.chapter_pages()

def chapter_chip(s):
    ch = s["ch"]
    if ch:
        return f"第{ch}章 · {C.CHAPTERS[ch - 1]}"
    return ""

def page_no(s):
    return C.SLIDES.index(s) + 1

# ---------------------------------------------------------------- 元素模型
def el_rect(x, y, w, h, fill=None, r=0.0):
    return {"t": "rect", "x": x, "y": y, "w": w, "h": h, "fill": fill, "r": r}

def el_line(x1, y1, x2, y2, color="navy_t25", sw=0.4):
    return {"t": "line", "x1": x1, "y1": y1, "x2": x2, "y2": y2, "color": color, "sw": sw}

def el_text(x, y, s, size=12.0, weight=400, color="ink", align="l"):
    return {"t": "text", "x": x, "y": y, "s": s, "size": size, "weight": weight,
            "color": color, "align": align}

def el_arrow(x1, y1, x2, y2):
    return {"t": "arrow", "x1": x1, "y1": y1, "x2": x2, "y2": y2}

BODY = 12.0
SMALL = 10.0

def chrome(els, s, idx):
    els.append(el_rect(0, 0, W, H, fill="paper"))
    els.append(el_rect(0, 0, W, 4.5, fill="navy"))
    els.append(el_text(M, 5.5, C.LABEL, size=9, weight=500, color="navy_t25"))
    chip = chapter_chip(s)
    if chip:
        els.append(el_text(W - M, 5.5, chip, size=9, weight=500, color="accent", align="r"))
    els.append(el_text(M, 12, s["title"], size=19, weight=700, color="navy"))
    els.append(el_rect(M, 23, 40, 1.1, fill="accent"))
    els.append(el_text(W - M - 14, H - 10, str(idx), size=9, weight=400, color="navy_t25", align="r"))
    els.append(el_line(M, H - 8, W - M, H - 8, color="navy_t25", sw=0.25))
    els.append(el_text(M, H - 6.6, C.FICTION_NOTE, size=8, weight=400, color="navy_t25"))
    els.append(el_text(W / 2, H - 6.6, f"{C.DURATION}", size=8, weight=400, color="navy_t25", align="c"))

def layout(s):
    els, idx = [], page_no(s)
    chrome(els, s, idx)
    kind = s["kind"]
    top = 32.0
    if kind == "title":
        els.append(el_rect(0, 0, W, H, fill="paper"))
        els.append(el_rect(0, 0, W, 4.5, fill="navy"))
        els.append(el_rect(0, 0, 8, H, fill="navy"))
        els.append(el_text(M + 8, 62, C.LABEL, size=11, weight=500, color="accent"))
        els.append(el_text(M + 8, 78, s["title"], size=30, weight=700, color="navy"))
        els.append(el_text(M + 8, 96, s["subtitle"], size=14, weight=400, color="ink"))
        els.append(el_line(M + 8, 108, M + 90, 108, color="accent", sw=0.8))
        els.append(el_text(M + 8, H - 16, C.FICTION_NOTE, size=10, weight=400, color="navy_t25"))
        return els
    if kind == "toc":
        reg = REG
        colw = (W - 2 * M - 10) / 2
        for i, ch_name in enumerate(C.CHAPTERS):
            col, row = divmod(i, 5)
            x = M + col * (colw + 10)
            y = top + 6 + row * 12.5
            nos = reg.get(i + 1, [])
            nos_s = "P" + " / P".join(str(n) for n in nos)
            els.append(el_rect(x, y + 1.2, 2.4, 2.4, fill="accent" if i % 2 == 0 else "navy"))
            els.append(el_text(x + 6, y, f"{i + 1} {ch_name}", size=12.5, weight=500, color="ink"))
            els.append(el_text(x + colw, y, nos_s, size=11, weight=700, color="accent", align="r"))
        els.append(el_text(M, top + 6 + 5 * 12.5 + 4, C.TOC_FOOTER_NOTE,
                   size=10, weight=400, color="navy_t25"))
        return els
    if kind in ("bullets",):
        panel = s.get("panel")
        body_w = (W - 2 * M - (70 + 8)) if panel else (W - 2 * M)
        y = top + 6
        for b in s["bullets"]:
            els.append(el_rect(M, y + 1.6, 2.2, 2.2, fill="accent"))
            for j, ln in enumerate(wrap_cjk(b, (body_w - 6) / (BODY * 0.352778))):
                els.append(el_text(M + 6 + (0 if j else 0), y + j * 6.4, ln, size=BODY,
                                   weight=500 if j == 0 else 400, color="ink"))
            y += 6.4 * max(1, len(wrap_cjk(b, (body_w - 6) / (BODY * 0.352778)))) + 4.6
        if s.get("bullets2"):
            y += 2
            for b in s["bullets2"]:
                for ln in wrap_cjk("· " + b, (body_w - 6) / (SMALL * 0.352778)):
                    els.append(el_text(M, y, ln, size=SMALL, weight=400, color="navy"))
                    y += 5.4
        if panel:
            px = W - M - 70
            ph = 8 + len(panel["lines"]) * 6.0 + 4
            els.append(el_rect(px, top + 6, 70, ph, fill="cream_t50"))
            els.append(el_line(px, top + 6 + ph, W - M, top + 6 + ph, color="accent", sw=0.4))
            els.append(el_text(px + 4, top + 9, panel["title"], size=11, weight=700, color="accent"))
            yy = top + 6 + 10
            for ln in panel["lines"]:
                for j, wl in enumerate(wrap_cjk(ln, 62 / (SMALL * 0.352778))):
                    els.append(el_text(px + 4, yy + j * 5.6, wl, size=SMALL, weight=400, color="ink"))
                yy += 5.6 * max(1, len(wrap_cjk(ln, 62 / (SMALL * 0.352778)))) + 2.6
        return els
    if kind == "table":
        headers, rows = s["headers"], s["rows"]
        n = len(headers)
        colw = (W - 2 * M) / n
        y = top + 6
        hh = 8.0
        rh = 9.5
        els.append(el_rect(M, y, W - 2 * M, hh, fill="navy"))
        for j, htxt in enumerate(headers):
            els.append(el_text(M + j * colw + 3, y + 2.0, htxt, size=11, weight=700, color="paper"))
        ry = y + hh
        for ri, row in enumerate(rows):
            if ri % 2 == 1:
                els.append(el_rect(M, ry, W - 2 * M, rh, fill="cream_t50"))
            els.append(el_line(M, ry + rh, W - M, ry + rh, color="navy_t25", sw=0.3))
            for j, cell in enumerate(row):
                weight = 700 if j == 0 else 400
                color = "navy" if j == 0 else "ink"
                els.append(el_text(M + j * colw + 3, ry + 2.4, cell, size=10.5, weight=weight, color=color))
            ry += rh
        els.append(el_line(M, y, W - M, y, color="navy", sw=0.5))
        if s.get("bullets2"):
            y2 = ry + 6
            for b in s["bullets2"]:
                els.append(el_text(M, y2, "· " + b, size=SMALL, weight=500, color="navy"))
                y2 += 5.8
        return els
    if kind == "flow":
        steps = s["steps"]
        n = len(steps)
        chip_w = (W - 2 * M - (n - 1) * 8) / n
        y = top + 8
        for i, st in enumerate(steps):
            x = M + i * (chip_w + 8)
            els.append(el_rect(x, y, chip_w, 13, fill="navy" if i % 2 == 0 else "accent", r=1.5))
            els.append(el_text(x + chip_w / 2, y + 3.4, st, size=11.5, weight=700, color="paper", align="c"))
            if i < n - 1:
                els.append(el_arrow(x + chip_w + 1, y + 6.5, x + chip_w + 7, y + 6.5))
        yy = y + 22
        for b in s["bullets"]:
            els.append(el_rect(M, yy + 1.6, 2.2, 2.2, fill="navy"))
            for j, ln in enumerate(wrap_cjk(b, (W - 2 * M - 6) / (BODY * 0.352778))):
                els.append(el_text(M + 6, yy + j * 6.4, ln, size=BODY, weight=500 if j == 0 else 400, color="ink"))
            yy += 6.4 * max(1, len(wrap_cjk(b, (W - 2 * M - 6) / (BODY * 0.352778)))) + 4.2
        return els
    if kind == "cards":
        cards = s["cards"]
        n = len(cards)
        cols = 3 if n <= 3 else (2 if n == 4 else 3)
        rows_n = (n + cols - 1) // cols
        gap = 8.0
        cw = (W - 2 * M - (cols - 1) * gap) / cols
        chh = (H - top - 16 - (rows_n - 1) * gap - 10) / rows_n
        for i, card in enumerate(cards):
            r_, c_ = divmod(i, cols)
            x = M + c_ * (cw + gap)
            y = top + 6 + r_ * (chh + gap)
            els.append(el_rect(x, y, cw, chh, fill="cream_t50", r=1.5))
            els.append(el_line(x, y + 8.5, x + cw, y + 8.5, color="accent", sw=0.4))
            els.append(el_text(x + 4, y + 2.2, card["t"], size=12.5, weight=700, color="navy"))
            yy = y + 12
            for ln in card["lines"]:
                for j, wl in enumerate(wrap_cjk(ln, (cw - 8) / (SMALL * 0.352778))):
                    els.append(el_text(x + 4, yy + j * 5.6, wl, size=SMALL, weight=400, color="ink"))
                yy += 5.6 * max(1, len(wrap_cjk(ln, (cw - 8) / (SMALL * 0.352778)))) + 2.4
        return els
    if kind == "arch":
        for bx in C.ARCH_BOXES:
            x, y, bw, bh, t, lines = bx
            els.append(el_rect(x, y, bw, bh, fill="navy_t12", r=1.5))
            els.append(el_line(x, y + 7, x + bw, y + 7, color="navy_t25", sw=0.35))
            els.append(el_text(x + bw / 2, y + 1.6, t, size=11, weight=700, color="navy", align="c"))
            yy = y + 9
            for ln in lines:
                els.append(el_text(x + bw / 2, yy, ln, size=9.5, weight=400, color="ink", align="c"))
                yy += 5.2
        for x1, y1, x2, y2 in C.ARCH_ARROWS:
            els.append(el_arrow(x1, y1, x2, y2))
        els.append(el_rect(C.ARCH_NOTE_BOX[0], C.ARCH_NOTE_BOX[1], C.ARCH_NOTE_BOX[2], C.ARCH_NOTE_BOX[3],
                           fill="accent_t10", r=1.5))
        els.append(el_text(C.ARCH_NOTE_BOX[0] + C.ARCH_NOTE_BOX[2] / 2, C.ARCH_NOTE_BOX[1] + 2.4,
                           "全部组件部署在客户自有云账号内 · 数据主权归客户 · 平台侧不落盘业务数据",
                           size=11, weight=700, color="accent", align="c"))
        return els
    if kind == "closing":
        y = top + 8
        for b in s["bullets"]:
            for j, ln in enumerate(wrap_cjk(b, (W - 2 * M - 6) / (BODY * 0.352778))):
                els.append(el_text(M + 6, y + j * 6.4, ln, size=BODY, weight=700 if j == 0 else 500, color="navy"))
            y += 6.4 * max(1, len(wrap_cjk(b, (W - 2 * M - 6) / (BODY * 0.352778)))) + 5.2
        return els
    raise ValueError(kind)

# ---------------------------------------------------------------- SVG emitter（架构图源文件）
def emit_arch_svg(path):
    parts = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}mm" height="{H}mm" '
             f'viewBox="0 0 {W} {H}" font-family="{FAMILY}">']
    parts.append(f'<rect x="0" y="0" width="{W}" height="{H}" fill="{PAPER}"/>')
    parts.append(f'<rect x="0" y="0" width="{W}" height="4.5" fill="{NAVY}"/>')
    parts.append(f'<text x="{M}" y="12" font-size="10" font-weight="500" fill="{ACCENT}">部署架构总览 · 架构示意图（源文件）</text>')
    for bx in C.ARCH_BOXES:
        x, y, bw, bh, t, lines = bx
        parts.append(f'<rect x="{x}" y="{y}" width="{bw}" height="{bh}" rx="1.5" fill="{NAVY_T12}" stroke="{NAVY_T25}" stroke-width="0.4"/>')
        parts.append(f'<text x="{x + bw / 2}" y="{by(y + 1.6, 11):.2f}" font-size="11" font-weight="700" fill="{NAVY}" text-anchor="middle">{t}</text>')
        yy = y + 9
        for ln in lines:
            parts.append(f'<text x="{x + bw / 2}" y="{by(yy, 9.5):.2f}" font-size="9.5" fill="{INK}" text-anchor="middle">{ln}</text>')
            yy += 5.2
    for x1, y1, x2, y2 in C.ARCH_ARROWS:
        parts.append(f'<defs><marker id="ar" markerWidth="4" markerHeight="4" refX="3" refY="2" orient="auto"><path d="M0,0 L4,2 L0,4 z" fill="{NAVY}"/></marker></defs>')
        parts.append(f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="{NAVY}" stroke-width="0.6" marker-end="url(#ar)"/>')
    nx, ny, nw, nh = C.ARCH_NOTE_BOX
    parts.append(f'<rect x="{nx}" y="{ny}" width="{nw}" height="{nh}" rx="1.5" fill="{ACCENT_T10}"/>')
    parts.append(f'<text x="{nx + nw / 2}" y="{by(ny + 2.4, 11):.2f}" font-size="11" font-weight="700" fill="{ACCENT}" text-anchor="middle">全部组件部署在客户自有云账号内 · 数据主权归客户 · 平台侧不落盘业务数据</text>')
    parts.append("</svg>")
    Path(path).write_text("\n".join(parts), encoding="utf-8")

# ---------------------------------------------------------------- PPTX emitter
def set_run(run, text, size, weight, color_hex):
    from pptx.dml.color import RGBColor
    from pptx.oxml.ns import qn
    from pptx.util import Pt
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = weight >= 700
    run.font.name = FAMILY
    run.font.color.rgb = RGBColor.from_string(hx(color_hex).lstrip("#"))
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        rPr.append(ea)
    ea.set("typeface", FAMILY)

def add_tb(slide, x, y, w, h, lines, wrap=True):
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Mm
    tb = slide.shapes.add_textbox(Mm(x), Mm(y), Mm(w), Mm(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    aligns = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}
    for i, (text, size, weight, color_key, align) in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = aligns[align]
        set_run(p.add_run(), text, size, weight, color_key)
    return tb

def add_rect(slide, x, y, w, h, fill_key, r=0.0):
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Mm
    sp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if r else MSO_SHAPE.RECTANGLE,
                                Mm(x), Mm(y), Mm(w), Mm(h))
    if r:
        try:
            sp.adjustments[0] = min(0.5, r / min(w, h))
        except Exception:
            pass
    sp.shadow.inherit = False
    from pptx.dml.color import RGBColor
    sp.fill.solid()
    sp.fill.fore_color.rgb = RGBColor.from_string(hx(fill_key).lstrip("#"))
    sp.line.fill.background()
    return sp

def add_line(slide, x1, y1, x2, y2, color_key="navy_t25", sw=0.4, arrow=False):
    from pptx.enum.shapes import MSO_CONNECTOR
    from pptx.util import Mm, Pt as PtU
    from pptx.dml.color import RGBColor
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Mm(x1), Mm(y1), Mm(x2), Mm(y2))
    ln.line.width = PtU(max(0.75, sw * 2.834645))
    ln.line.color.rgb = RGBColor.from_string(hx(color_key).lstrip("#"))
    ln.shadow.inherit = False
    if arrow:
        line_elem = ln.line._get_or_add_ln()
        from pptx.oxml.ns import qn
        tail = line_elem.find(qn("a:tailEnd"))
        if tail is None:
            tail = line_elem.makeelement(qn("a:tailEnd"), {})
            line_elem.append(tail)
        tail.set("type", "triangle")
        tail.set("w", "med")
        tail.set("len", "med")
    return ln

def render_pptx(els):
    """把元素模型画到一个 slide 上。"""
    from pptx.util import Mm
    s = CUR_SLIDE[0]
    for e in els:
        t = e["t"]
        if t == "rect":
            if e.get("fill"):
                add_rect(s, e["x"], e["y"], e["w"], e["h"], e["fill"], e.get("r", 0.0))
        elif t == "line":
            add_line(s, e["x1"], e["y1"], e["x2"], e["y2"], e["color"], e["sw"])
        elif t == "arrow":
            add_line(s, e["x1"], e["y1"], e["x2"], e["y2"], "navy", 0.5, arrow=True)
        elif t == "text":
            size = e["size"]
            # 文本框高度按行宽估算
            width = e.get("_w", None)
            add_tb(s, e["x"], e["y"], width or (W - 2 * M), 6,
                   [(e["s"], size, e["weight"], e["color"], e["align"])])

CUR_SLIDE = [None]

def fix_text_widths(els):
    """文本框宽度：按最近邻语义给每个 text 一个合理框宽（对齐决定延伸方向）。"""
    for e in els:
        if e["t"] != "text":
            continue
        size = e["size"]
        units = len(e["s"]) * (0.5 if all(ord(c) < 0x2E80 for c in e["s"]) else 1.0)
        w_text = sum(0.5 if ord(c) < 0x2E80 else 1.0 for c in e["s"]) * size * 0.352778
        if e["align"] == "l":
            e["_w"] = min(W - e["x"] - M, w_text + 12)
        elif e["align"] == "r":
            e["_w"] = min(e["x"] - M, w_text + 12)
            e["_x"] = e["x"] - e["_w"]
        else:
            e["_w"] = w_text + 12
            e["_x"] = e["x"] - e["_w"] / 2
    for e in els:
        if e["t"] == "text" and "_x" in e:
            pass

def build_pptx(path):
    from pptx import Presentation
    from pptx.util import Mm, Pt
    prs = Presentation()
    prs.slide_width = Mm(C.SLIDE_W)
    prs.slide_height = Mm(C.SLIDE_H)
    cp = prs.core_properties
    cp.author = ""
    cp.last_modified_by = ""
    cp.title = "IT Administrator Training Courseware - Private Deployment Ops and Account Permissions"
    cp.comments = ""
    blank = prs.slide_layouts[6]
    for s in C.SLIDES:
        els = layout(s)
        fix_text_widths(els)
        slide = prs.slides.add_slide(blank)
        CUR_SLIDE[0] = slide
        for e in els:
            t = e["t"]
            if t == "rect":
                if e.get("fill"):
                    add_rect(slide, e["x"], e["y"], e["w"], e["h"], e["fill"], e.get("r", 0.0))
            elif t == "line":
                add_line(slide, e["x1"], e["y1"], e["x2"], e["y2"], e["color"], e["sw"])
            elif t == "arrow":
                add_line(slide, e["x1"], e["y1"], e["x2"], e["y2"], "navy", 0.5, arrow=True)
            elif t == "text":
                add_tb(slide, e.get("_x", e["x"]), e["y"], e["_w"], e["size"] * 0.5 + 4,
                       [(e["s"], e["size"], e["weight"], e["color"], e["align"])])
        notes = slide.notes_slide.notes_text_frame
        notes.text = s["note"]
    prs.save(str(path))
    patch_app_xml(path)


def patch_app_xml(path):
    """清理 app.xml 残留模板元数据（审查 M2：Application/PresentationFormat/Slides 与实物矛盾）。"""
    import zipfile
    import shutil
    tmp = Path(str(path) + ".tmp")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.namelist():
            if item == "docProps/app.xml":
                n_slides = len(C.SLIDES)
                app_xml = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"'
                    ' xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
                    f"<Application>python-pptx</Application><Slides>{n_slides}</Slides>"
                    "<Company></Company></Properties>"
                )
                zout.writestr(item, app_xml)
            else:
                zout.writestr(item, zin.read(item))
    shutil.move(str(tmp), str(path))

# ---------------------------------------------------------------- PDF emitter
FONTS = {}

def register_fonts():
    from reportlab import rl_config
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    for w in (400, 500, 700):
        name = f"NotoSC{w}"
        if name not in FONTS:
            pdfmetrics.registerFont(TTFont(name, str(ROOT / f"assets/fonts/NotoSansSC-{w}.ttf")))
            FONTS[name] = True
    rl_config.canvas_basefontname = "NotoSC400"

def color_of(key):
    c = hx(key).lstrip("#")
    from reportlab.lib.colors import Color
    r, g, b = int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)
    return Color(r / 255, g / 255, b / 255)

def emit_pdf(path):
    from reportlab.pdfgen import canvas as rl_canvas
    register_fonts()
    c = rl_canvas.Canvas(str(path), pagesize=(W * MMPT, H * MMPT), pageCompression=1)
    for s in C.SLIDES:
        els = layout(s)
        fix_text_widths(els)
        for e in els:
            t = e["t"]
            if t == "rect":
                if e.get("fill"):
                    c.setFillColor(color_of(e["fill"]))
                    c.roundRect(e["x"] * MMPT, (H - e["y"] - e["h"]) * MMPT, e["w"] * MMPT, e["h"] * MMPT,
                                e.get("r", 0.0) * MMPT, stroke=0, fill=1)
            elif t == "line":
                c.setStrokeColor(color_of(e["color"])); c.setLineWidth(e["sw"] * MMPT)
                c.line(e["x1"] * MMPT, (H - e["y1"]) * MMPT, e["x2"] * MMPT, (H - e["y2"]) * MMPT)
            elif t == "arrow":
                c.setStrokeColor(color_of("navy")); c.setLineWidth(0.5 * MMPT)
                x1, y1, x2, y2 = e["x1"] * MMPT, (H - e["y1"]) * MMPT, e["x2"] * MMPT, (H - e["y2"]) * MMPT
                c.line(x1, y1, x2, y2)
                c.setFillColor(color_of("navy"))
                c.saveState()
                c.translate(x2, y2)
                c.rotate(-90)
                c.setDash([], 0)
                p = c.beginPath()
                ah = 2.0 * MMPT
                p.moveTo(0, -ah / 2); p.lineTo(ah, 0); p.lineTo(0, ah / 2); p.close()
                c.drawPath(p, stroke=0, fill=1)
                c.restoreState()
            elif t == "text":
                c.setFillColor(color_of(e["color"]))
                c.setFont(f"NotoSC{e['weight']}", e["size"])
                y_pdf = (H - by(e["y"], e["size"])) * MMPT
                if e["align"] == "l":
                    c.drawString(e["x"] * MMPT, y_pdf, e["s"])
                elif e["align"] == "c":
                    c.drawCentredString(e["x"] * MMPT, y_pdf, e["s"])
                else:
                    c.drawRightString(e["x"] * MMPT, y_pdf, e["s"])
        c.showPage()
    c.save()

# ---------------------------------------------------------------- 附带产物
def write_register_and_notes():
    reg = ROOT / "page_register.csv"
    with open(reg, "w", newline="", encoding="utf-8-sig") as f:
        wr = csv.writer(f)
        wr.writerow(["page", "chapter_no", "chapter_title", "slide_title", "has_note"])
        for i, s in enumerate(C.SLIDES, 1):
            ch = s["ch"]
            wr.writerow([i, ch or "", C.CHAPTERS[ch - 1] if ch else "", s["title"], "yes"])
    notes = ROOT / "TRAINER_NOTES.md"
    lines = ["# 讲师备注（逐字稿）", "", f"课程：{C.LABEL} — {C.SLIDES[0]['title']} · {C.DURATION}", "",
             "> 全部示例虚构。页码与 PPTX 备注同源。", ""]
    for i, s in enumerate(C.SLIDES, 1):
        ch = s["ch"]
        head = f"## P{i} · {s['title']}" + (f"（第{ch}章 {C.CHAPTERS[ch - 1]}）" if ch else "")
        lines += [head, "", s["note"], ""]
    notes.write_text("\n".join(lines), encoding="utf-8")

def main():
    svg = ROOT / "assets" / "svg"
    print_dir = ROOT / "assets" / "pdf"
    pre = ROOT / "assets" / "previews"
    for p in (svg, print_dir, pre):
        p.mkdir(parents=True, exist_ok=True)
    build_pptx(ROOT / "it_admin_courseware.pptx")
    emit_pdf(print_dir / "it_admin_courseware.pdf")
    emit_arch_svg(svg / "architecture.svg")
    write_register_and_notes()
    # 预览 PNG（排版目检用）
    import pymupdf
    from PIL import Image as PILImage
    doc = pymupdf.open(print_dir / "it_admin_courseware.pdf")
    for i, page in enumerate(doc):
        pix = page.get_pixmap(matrix=pymupdf.Matrix(150 / 72, 150 / 72))
        img = PILImage.frombytes("RGB", (pix.width, pix.height), pix.samples)
        img.save(str(pre / f"slide_{i + 1:02d}.png"))
    doc.close()
    print("BUILD OK", len(C.SLIDES), "slides")

if __name__ == "__main__":
    main()
