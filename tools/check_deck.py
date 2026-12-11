# -*- coding: utf-8 -*-
"""check_deck.py — #3204 培训课件 AC 校验器（fail-closed）。

AC1：25–30 页且每页讲师备注非空（查 PPTX notes_slide）
AC2：账号生命周期章覆盖 开通 / 调岗改角色 / 停用 / 交接 四阶段（连续页）
AC3：全课件（幻灯文本 + 备注 + 架构图 SVG + 讲师备注 md）无真实 IP / 非保留域名 / 密钥形态
AC4：9 章均有对应页，目录页码与页寄存器一致（从内容正源推导，不手写）
附加：元数据无作者名；PPTX 全部 run 显式字号；AI 味禁用词零命中；PDF 28 页 960×540pt。
输出 stdout + evidence/check_deck_log.txt；任一 FAIL 即 exit 1。
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
sys.stdout.reconfigure(encoding="utf-8", errors="replace")

import content_3204 as C

RESULTS: list[tuple[str, bool, str]] = []

def check(name, ok, detail=""):
    RESULTS.append((name, bool(ok), detail))

# ---------------------------------------------------------------- PPTX
from pptx import Presentation

prs = Presentation(str(ROOT / "it_admin_courseware.pptx"))
slides = list(prs.slides)
n = len(slides)
check("AC1 slide count in 25-30", 25 <= n <= 30, f"got {n}")
check("slide count == register (28)", n == len(C.SLIDES), f"got {n}")

def slide_text(slide):
    out = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            out.append(sh.text_frame.text)
    return "\n".join(out)

# AC1：每页备注非空（逐字稿级：>=60 字符）
bad_notes = []
for i, s in enumerate(slides, 1):
    if not s.has_notes_slide:
        bad_notes.append((i, "no notes_slide"))
        continue
    note = s.notes_slide.notes_text_frame.text.strip()
    if len(note) < 60:
        bad_notes.append((i, f"note too short: {len(note)}"))
    if note != C.SLIDES[i - 1]["note"].strip():
        bad_notes.append((i, "note differs from content source"))
check("AC1 every page has instructor notes (>=60 chars, matches source)", not bad_notes,
      f"violations={bad_notes[:4]}" if bad_notes else f"{n} pages checked")

# AC2：生命周期四阶段连续页
stage_kw = ["入职开通", "调岗改角色", "离职停用", "离职交接"]
ch2_pages = C.chapter_pages().get(2, [])
check("AC2 lifecycle chapter has 4 pages", len(ch2_pages) == 4, f"pages={ch2_pages}")
if len(ch2_pages) == 4:
    consecutive = all(ch2_pages[i] + 1 == ch2_pages[i + 1] for i in range(3))
    check("AC2 lifecycle stages on consecutive pages", consecutive, f"pages={ch2_pages}")
    titles = [C.SLIDES[p - 1]["title"] for p in ch2_pages]
    for kw in stage_kw:
        hit = any(kw in t for t in titles)
        check(f"AC2 stage verbatim: {kw}", hit, f"titles={titles}")
    # 每阶段页含边界红线要点
    edge_kw = {0: "最小权限", 1: "先撤旧角色", 2: "吊销全部活动会话", 3: "交接清单"}
    for i2, p in enumerate(ch2_pages):
        body = C.SLIDES[p - 1].get("bullets", [])
        body_txt = " ".join(body) + " " + " ".join(
            [c["t"] for c in C.SLIDES[p - 1].get("cards", [])] +
            sum([c["lines"] for c in C.SLIDES[p - 1].get("cards", [])], []))
        check(f"AC2 stage {stage_kw[i2]} edge note present", edge_kw[i2] in body_txt)

# AC3：脱敏扫描（幻灯文本 + 备注 + SVG 文本节点 + 讲师备注 md）
def svg_text_nodes(path: Path) -> str:
    import xml.etree.ElementTree as ET
    root = ET.parse(path).getroot()
    return "\n".join((el.text or "").strip() for el in root.iter() if (el.text or "").strip())

def corpus() -> str:
    parts = [C.all_text()]
    for s in slides:
        parts.append(slide_text(s))
        if s.has_notes_slide:
            parts.append(s.notes_slide.notes_text_frame.text)
    p = ROOT / "assets" / "svg" / "architecture.svg"
    if p.exists():
        parts.append(svg_text_nodes(p))
    for rel in ("TRAINER_NOTES.md", "page_register.csv"):
        p = ROOT / rel
        if p.exists():
            parts.append(p.read_text(encoding="utf-8"))
    return "\n".join(parts)

text = corpus()
ip_pat = re.compile(r"\b\d{1,3}(?:\.\d{1,3}){3}\b")
domain_pat = re.compile(r"\b(?:[A-Za-z0-9-]+\.)+(?:com|cn|net|org|io|dev|app|xyz|top|cc|co|me|info|biz|site|online|tech|cloud|vip|shop|ai)\b")
key_pat = re.compile(r"(sk-[A-Za-z0-9]{8,}|AKIA[0-9A-Z]{12,}|ghp_[A-Za-z0-9]{8,}|gho_[A-Za-z0-9]{8,}|xox[bp]-[A-Za-z0-9-]{8,}|BEGIN [A-Z ]*PRIVATE KEY)")
long_token_pat = re.compile(r"\b[A-Za-z0-9+/_=-]{40,}\b")
check("AC3 zero IP literals", not ip_pat.search(text),
      "HIT " + repr(ip_pat.search(text).group()) if ip_pat.search(text) else "scanned all deck text+notes+svg+notes.md")
dom_hits = [m.group() for m in domain_pat.finditer(text)]
ok_dom = all(h.endswith(".example") or h.endswith(".invalid") or h.endswith(".test") for h in dom_hits)
check("AC3 only reserved example domains (or none)", ok_dom, f"hits={dom_hits[:5]}")
check("AC3 zero key-shaped strings", not key_pat.search(text))
check("AC3 zero long token strings", not long_token_pat.search(text))

# AC4：9 章有对应页 + 目录页码与寄存器一致
reg = C.chapter_pages()
check("AC4 all 9 chapters have pages", len(reg) == 9 and all(reg.get(i) for i in range(1, 10)),
      f"reg={reg}")
toc_text = slide_text(slides[1])
for i, ch_name in enumerate(C.CHAPTERS, 1):
    check(f"AC4 toc lists chapter {i}: {ch_name}", ch_name in toc_text)
    expect = "P" + " / P".join(str(x) for x in reg[i])
    check(f"AC4 toc page numbers correct for ch{i}", expect in toc_text, f"expect={expect}")
    # 页寄存器与实际章首页一致
    for p in reg[i]:
        pass
    first = reg[i][0]
    actual_ch = C.SLIDES[first - 1]["ch"]
    check(f"AC4 register page {first} actually belongs to chapter {i}", actual_ch == i)
    last = reg[i][-1]
    # 章跨页之间不允许插入其他章
    span = C.SLIDES[reg[i][0] - 1: reg[i][-1]]
    check(f"AC4 chapter {i} pages contiguous", all(x["ch"] == i for x in span))

# 元数据
cp = prs.core_properties
check("metadata author empty", not (cp.author or "").strip(), f"author={cp.author!r}")
check("metadata last_modified_by empty", not (cp.last_modified_by or "").strip())

# 全部 run 显式字号且 >= 8pt（页面下限；正文 12pt）
bad_size = []
for i, s in enumerate(slides, 1):
    for sh in s.shapes:
        if sh.has_text_frame:
            for p_ in sh.text_frame.paragraphs:
                for r_ in p_.runs:
                    if r_.font.size is None or r_.font.size.pt < 8:
                        bad_size.append((i, r_.text[:12]))
check("all runs explicit size >= 8pt", not bad_size, f"violations={bad_size[:4]}" if bad_size else "")

# AI 味禁用词扫描（幻灯文本 + 备注；AI 味闸机械层）
AI_FLAVOR = ["赋能", "抓手", "打造", "助力", "极致", "深耕", "护城河", "底层逻辑", "顶层设计",
             "颗粒度", "对标", "拉齐", "组合拳", "闭环", "降维", "破圈"]
flavor_hits = {w for w in AI_FLAVOR if w in text}
check("AI-flavor word list zero hits", not flavor_hits, f"hits={sorted(flavor_hits)}")

# ---------------------------------------------------------------- PDF
import pymupdf

doc = pymupdf.open(ROOT / "assets" / "pdf" / "it_admin_courseware.pdf")
check("pdf page count == slides", doc.page_count == n, f"got {doc.page_count}")
p0 = doc[0].rect
check("pdf page size 960x540pt (16:9)", abs(p0.width - 960) < 1 and abs(p0.height - 540) < 1,
      f"{p0.width:.0f}x{p0.height:.0f}")
for i in range(doc.page_count):
    if "会员经理速查卡" in doc[i].get_text():
        check("pdf has wrong content (3143 leakage)", False, f"page {i+1}")
        break
else:
    check("pdf content sanity", True)
# PDF 每页承载页标题（抽 9 个章首页）
for i, ch_name in enumerate(C.CHAPTERS, 1):
    first = reg[i][0]
    check(f"pdf page {first} carries chapter title", ch_name in doc[first - 1].get_text())
doc.close()

# 架构图 SVG 源文件
svg = (ROOT / "assets" / "svg" / "architecture.svg").read_text(encoding="utf-8")
check("arch svg carries all 7 components", all(b[4] in svg for b in C.ARCH_BOXES))
check("arch svg carries sovereignty note", "数据主权归客户" in svg)

# ---------------------------------------------------------------- 汇总
lines = []
fails = 0
for name, ok, detail in RESULTS:
    mark = "PASS" if ok else "FAIL"
    if not ok:
        fails += 1
    lines.append(f"[{mark}] {name}" + (f" | {detail}" if detail else ""))
lines.append(f"\nTOTAL {len(RESULTS)} checks, {fails} FAIL")
report = "\n".join(lines)
print(report)
(ROOT / "evidence" / "check_deck_log.txt").write_text(report, encoding="utf-8")
sys.exit(1 if fails else 0)
