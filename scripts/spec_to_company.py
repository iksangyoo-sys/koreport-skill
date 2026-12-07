#!/usr/bin/env python3
"""
koreport-skill — report_spec.md를 회사 양식(templates/row.pptx 가로, col.pptx A4 세로)으로 바로 렌더링한다.

AI 없이 PC에서 실행하므로 토큰이 들지 않는다. 문법은 spec_to_pptx.py와 같은
report_spec.md(workflows/02-spec-format.md)를 그대로 쓴다.

사용법:
    python spec_to_company.py <report_spec.md> [-o 결과.pptx] [--layout row|col] [--check]

    --layout row   가로 양식(기본). '## 장 제목' 하나 = 장표 한 장, 표지는 양식 1쪽을 채운다.
    --layout col   A4 세로 양식(부록5 '교육결과' 장표 스타일). 제목 배너 아래로 '## 장'을
                   '1. 장 제목 : 헤드라인' 섹션으로 쌓는다. 섹션마다 박스를 두르지 않고,
                   ❍■○□ 1단계는 '▪ 라벨 : 값', 표는 하늘색 헤더, 【라벨】+문장은 VOC형 라벨 박스.
                   한 쪽을 꽉 채우게 글자 배율을 맞추고, '## [새쪽] …'에서만 쪽을 나눈다
                   (최소 배율로도 넘칠 때만 섹션 단위로 다음 쪽으로 넘김).
    머리말에 'layout: col'을 적어도 된다(명령행 옵션이 우선).

강조: '**핵심어**' → 가로는 #3333CC 굵게, 세로는 #0000CC 굵게. '__굵게__' → 검정 굵게.
렌더링 전에 spec_lint.py 점검(말줄임·작성 메모·수치 반복·중복 문장)을 함께 출력한다.
의존성: python-pptx
"""

from __future__ import annotations

import argparse
import copy
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from spec_to_pptx import Block, Slide, Spec, check, parse_spec  # noqa: E402
from spec_lint import lint_text  # noqa: E402

from lxml import etree  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.shapes import MSO_SHAPE  # noqa: E402
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # noqa: E402
from pptx.oxml.ns import qn  # noqa: E402
from pptx.util import Inches, Pt  # noqa: E402

import sys as _s, pathlib as _p
_s.path.insert(0, str(_p.Path(__file__).resolve().parent))
from line_style import unify_lines  # noqa: E402  선 색 #A6A6A6, 외곽 1pt, 내부 0.25pt
from font_rule import fs, level_of, whole  # noqa: E402  글자 크기 계층·정수 규칙

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

TEMPLATES = HERE.parent / "templates"
FONT = "맑은 고딕"
BLACK = RGBColor(0, 0, 0)
NAVY = RGBColor(0x00, 0x20, 0x60)
GRAY = RGBColor(0x59, 0x59, 0x59)
LINE = RGBColor(0xA6, 0xA6, 0xA6)
LGRAY = RGBColor(0xD9, 0xD9, 0xD9)

LEVEL1 = ("❍", "■", "○", "□", "◎")


def I(v: float) -> int:
    return int(Inches(v))


# ── 공통 텍스트 유틸 ───────────────────────────────────────────────────
def runs(p, text: str, size: float, color=BLACK, bold=False, key=NAVY):
    for part in re.split(r"(\*\*[^*]+\*\*|__[^_]+__)", text):
        if not part:
            continue
        c, b = color, bold
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            part, c, b = part[2:-2], key, True
        elif part.startswith("__") and part.endswith("__") and len(part) > 4:
            part, b = part[2:-2], True
        r = p.add_run()
        r.text = part
        f = r.font
        f.size, f.bold, f.name = Pt(whole(size)), b, FONT   # 소수점 크기 금지(font_rule)
        f.color.rgb = c
        rpr = r._r.get_or_add_rPr()
        for tag in ("a:latin", "a:ea"):
            el = rpr.find(qn(tag))
            if el is None:
                el = rpr.makeelement(qn(tag), {})
                rpr.append(el)
            el.set("typeface", FONT)


def para_fmt(p, line=1.1, before=0.0, align=PP_ALIGN.LEFT, hang=0.0, left=0.0):
    p.line_spacing = line
    p.space_before = Pt(before)
    p.alignment = align
    if hang or left:
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(I(left + hang)))
        pPr.set("indent", str(-I(hang)))


def tbox(s, x, y, w, h, anchor=MSO_ANCHOR.TOP):
    tb = s.shapes.add_textbox(I(x), I(y), I(w), max(I(h), I(0.15)))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = I(0.05)
    tf.margin_top = tf.margin_bottom = I(0.02)
    return tf


def _drop_style(shp):
    st = shp._element.find(qn("p:style"))
    if st is not None:
        shp._element.remove(st)


def outline_box(s, x, y, w, h):
    b = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, I(x), I(y), I(w), I(h))
    _drop_style(b)
    b.fill.background()
    b.line.color.rgb = LINE
    b.line.width = Pt(0.25)
    return b


def hline(s, x, y, w, color=LINE, width=0.5):
    ln = s.shapes.add_connector(1, I(x), I(y), I(x + w), I(y))
    _drop_style(ln)
    ln.line.color.rgb = color
    ln.line.width = Pt(width)
    return ln


def text_w(text: str, size: float) -> float:
    """글자 폭 합(인치). 한글·전각 ≈ 1em, 영문·숫자 ≈ 0.55em."""
    t = re.sub(r"\*\*", "", text)
    em = sum(1.0 if ord(ch) > 0x2E80 else 0.55 for ch in t)
    return em * size / 72


def text_h(text: str, size: float, width: float, line=1.1) -> float:
    n = max(1, -(-text_w(text, size) // max(width - 0.15, 0.5)))
    return n * size * 1.2 * line / 72


def set_para_text(p, text: str):
    rs = p.runs
    if rs:
        rs[0].text = text
        for r in rs[1:]:
            p._p.remove(r._r)
    else:
        p.add_run().text = text


def table(s, rows, x, y, w, size, head_hex="D9D9D9", head_color=NAVY, key=NAVY):
    ncol = max(len(r) for r in rows)
    rows = [r + [""] * (ncol - len(r)) for r in rows]
    row_h = size * 2.0 / 72
    gt = s.shapes.add_table(len(rows), ncol, I(x), I(y), I(w), I(row_h * len(rows)))
    tbl = gt.table
    weights = [max(0.6, max(text_w(r[c], size) for r in rows)) for c in range(ncol)]
    for c, wt in enumerate(weights):
        tbl.columns[c].width = int(I(w) * wt / sum(weights))
    for ri in range(len(rows)):
        tbl.rows[ri].height = I(row_h)
    tblpr = tbl._tbl.tblPr
    tblpr.set("firstRow", "0")
    tblpr.set("bandRow", "0")
    num = re.compile(r"^[\s△▲▼↑↓+\-−]?[\d,.]+\s*(%p?|억|천|만|원|명|건|개|시간|배|社)?[\s↑↓]*$")
    for ri, r in enumerate(rows):
        for ci, val in enumerate(r):
            cell = tbl.cell(ri, ci)
            cell.margin_left = cell.margin_right = I(0.05)
            cell.margin_top = cell.margin_bottom = I(0.01)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            if ri == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string(head_hex)
                runs(p, val, size, head_color, True, key=head_color)
                p.alignment = PP_ALIGN.CENTER
            else:
                cell.fill.background()
                runs(p, val, size, key=key)
                p.alignment = PP_ALIGN.RIGHT if num.match(val.replace("**", "") or "x") else PP_ALIGN.LEFT  # 숫자 오른쪽·글 왼쪽
            tcpr = cell._tc.get_or_add_tcPr()
            for pos, side in enumerate(("L", "R", "T", "B")):
                tag = qn(f"a:ln{side}")
                old = tcpr.find(tag)
                if old is not None:
                    tcpr.remove(old)
                on = side in ("T", "B")
                ln = tcpr.makeelement(tag, {"w": "3175" if on else "0"})
                if on:
                    sf = ln.makeelement(qn("a:solidFill"), {})
                    sf.append(sf.makeelement(qn("a:srgbClr"), {"val": "A6A6A6"}))
                    ln.append(sf)
                else:
                    ln.append(ln.makeelement(qn("a:noFill"), {}))
                tcpr.insert(pos, ln)
    return row_h * len(rows)


def drop_slides(prs, keep: set[int]):
    lst = prs.slides._sldIdLst
    for i, sld in reversed(list(enumerate(list(lst)))):
        if i not in keep:
            prs.part.drop_rel(sld.get(qn("r:id")))
            lst.remove(sld)


# ── 가로 양식 (row.pptx) ──────────────────────────────────────────────
ROW_KEY = RGBColor(0x33, 0x33, 0xCC)
ROW_W, ROW_H = 10.83, 7.5
ROW_L, ROW_CW = 0.37, 10.1


def row_style(t: str):
    """기호별 (크기, 굵게, 색, 왼쪽 들여쓰기, 매달림, 앞 간격pt)."""
    if t.startswith(LEVEL1) or re.match(r"^[①-⑩❶-❿]", t):
        return 15, True, BLACK, 0.0, 0.25, 9
    if t.startswith("•"):
        return 13, False, BLACK, 0.2, 0.17, 3
    if t.startswith(("-", "–")):
        return 12, False, GRAY, 0.4, 0.15, 1
    if t.startswith("☞"):
        return 14, True, BLACK, 0.0, 0.25, 7
    if t.startswith("※"):
        return 10.5, False, GRAY, 0.0, 0.2, 3
    if t.startswith("▷"):
        return 12.5, False, NAVY, 0.2, 0.2, 3
    return 13, False, BLACK, 0.0, 0.0, 3


GAPF = {"v": 1.0}   # 내용이 적은 장은 줄 간격을 넓혀 빈 공간을 줄인다


def row_lines_h(lines, w, scale):
    h = 0.0
    for t in lines:
        size, _, _, left, _, before = row_style(t)
        h += text_h(t, csz(t, size, scale, "l2"), w - left) + before * scale * GAPF["v"] / 72
    return h + 0.06


def row_block_h(blk: Block, w, scale):
    h = 0.0
    if blk.title:
        h += 0.38 + 0.08
    if blk.table:
        h += fs("table", scale, 11) * 2.0 / 72 * len(blk.table) + 0.08
    if blk.lines:
        h += row_lines_h(blk.lines, w - (0.24 if blk.title else 0), scale)
    if blk.title:
        h += 0.08
    return h + 0.1


def row_draw_lines(s, x, y, w, lines, scale):
    h = row_lines_h(lines, w, scale)
    tf = tbox(s, x, y, w, h)
    for i, t in enumerate(lines):
        size, bold, color, left, hang, before = row_style(t)
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para_fmt(p, 1.1, 0 if i == 0 else before * scale * GAPF["v"], hang=hang, left=left)
        runs(p, t, csz(t, size, scale, "l2"), color, bold, key=ROW_KEY)
    return h


def row_draw_block(s, blk: Block, x, y, w, scale):
    y0 = y
    inner_x, inner_w = x, w
    if blk.title:  # 표 제목은 음영 도형 없이 '【 제목 】' 글자로만 (박스 안이면 본문과 같은 왼쪽 위치 → 도형 글로 합쳐짐)
        tx = x + 0.12 if not blk.table else x
        tf = tbox(s, tx, y + (0.06 if not blk.table else 0), w - (tx - x), 0.34, MSO_ANCHOR.MIDDLE)
        p = tf.paragraphs[0]
        para_fmt(p, 1.0)
        runs(p, f"【 {blk.title.strip('【】 ')} 】", fs("l2", scale, 12), NAVY, True, key=NAVY)
        y += 0.34 + 0.06
        inner_x, inner_w = x + 0.12, w - 0.24
    if blk.table:
        y += table(s, blk.table, inner_x, y, inner_w, fs("table", scale, 11), key=ROW_KEY) + 0.08
    if blk.lines:
        y += row_draw_lines(s, inner_x, y, inner_w, blk.lines, scale)
    if blk.title and not blk.table:   # 표·도표는 박스에 넣지 않는다(원래 모양 그대로)
        y += 0.08
        outline_box(s, x, y0, w, y - y0)
    return y - y0 + 0.1


def row_body(prs, layout, sl: Slide, page: str):
    s = prs.slides.add_slide(layout)
    for ph in list(s.placeholders):
        if ph.placeholder_format.idx != 0:
            ph._element.getparent().remove(ph._element)
    title = re.sub(r"^\[(첨부|참고)(\d*)\]\s*", lambda m: f"[{m.group(1)}{m.group(2)}] ", sl.chapter)
    title = re.sub(r"\s+_\s+", " : ", title)
    s.shapes.title.text_frame.text = title
    if page:
        tf = tbox(s, 9.96, 0.31, 0.79, 0.4, MSO_ANCHOR.MIDDLE)
        p = tf.paragraphs[0]
        para_fmt(p, 1.0, align=PP_ALIGN.CENTER)
        cur, tot = page.split("/")
        runs(p, f"**{cur}**/{tot}", 13, GRAY, key=GRAY)

    if sl.kind == "section":
        tf = tbox(s, 0.8, 3.0, ROW_W - 1.6, 1.2, MSO_ANCHOR.MIDDLE)
        p = tf.paragraphs[0]
        para_fmt(p, 1.0, align=PP_ALIGN.CENTER)
        runs(p, sl.chapter, 28, NAVY, True)
        return s

    top = 0.9
    if sl.headline:
        h = text_h(sl.headline, 16, ROW_CW) + 0.08
        tf = tbox(s, ROW_L, top, ROW_CW, h, MSO_ANCHOR.MIDDLE)
        p = tf.paragraphs[0]
        para_fmt(p, 1.05, align=PP_ALIGN.CENTER)
        runs(p, sl.headline, fs("head", 1.0, 18), BLACK, True, key=ROW_KEY)   # 맨 윗줄 헤드라인 18~20pt
        top += h + 0.04
    if sl.subline:
        h = text_h(sl.subline, 11, ROW_CW) + 0.04
        tf = tbox(s, ROW_L, top, ROW_CW, h)
        p = tf.paragraphs[0]
        para_fmt(p, 1.0, align=PP_ALIGN.CENTER)
        runs(p, sl.subline, 11, GRAY, key=ROW_KEY)
        top += h + 0.04
    if sl.headline or sl.subline:
        hline(s, ROW_L, top + 0.02, ROW_CW)
        top += 0.06 + fs("l1", 1.0, 15) * 1.2 / 72   # 헤드라인과 본문 사이 한 줄 공백

    bottom_h = 0  # 하단 따옴표 문장은 결론처럼 보여 그리지 않는다
    foot_h = 0.24 * len(sl.footnotes)
    body_bottom = ROW_H - 0.25 - bottom_h - foot_h
    # 도표·도형 옆에는 같은 패턴만: 좌우 단에 표가 있는 단과 없는 단이 섞이면 위아래로 쌓는다
    if len(sl.columns) > 1:
        kinds = {(any(b.table for b in col), any(b.title for b in col)) for col in sl.columns}  # 표·【제목】 패턴
        if len(kinds) > 1:
            print(f"  ⚠ '{sl.chapter}': 좌우 단의 모양이 달라 위아래로 쌓음(표 옆에 다른 도형 금지)")
            sl.columns = [[b for col in sl.columns for b in col]]
    ncol = len(sl.columns)
    gap = 0.25
    col_w = (ROW_CW - gap * (ncol - 1)) / ncol

    # 넘치면 글자 크기를 최대 25%까지 줄인다.
    GAPF["v"] = 1.0
    need = max(sum(row_block_h(b, col_w, 1.0) for b in col) for col in sl.columns) if sl.columns else 0
    avail = body_bottom - top
    if 0 < need < avail * 0.55:
        GAPF["v"] = 2.0
    scale = 1.0 if need <= avail else max(0.75, avail / need)
    if need * scale > avail + 0.05:
        print(f"  ! '{sl.chapter}' 장: 내용이 많아 넘칠 수 있음 — 줄이거나 장을 나눌 것")

    for ci, col in enumerate(sl.columns):
        x = ROW_L + ci * (col_w + gap)
        y = top
        for blk in col:
            y += row_draw_block(s, blk, x, y, col_w, scale)
        if ncol > 1 and ci < ncol - 1:
            lx = x + col_w + gap / 2
            ln = s.shapes.add_connector(1, I(lx), I(top), I(lx), I(body_bottom))
            _drop_style(ln)
            ln.line.color.rgb = LINE
            ln.line.width = Pt(0.5)
            lnel = ln.line._get_or_add_ln()
            etree.SubElement(lnel, qn("a:prstDash"), val="sysDot")

    fy = body_bottom + 0.03
    for fn in sl.footnotes:
        tf = tbox(s, ROW_L, fy, ROW_CW, 0.24)
        runs(tf.paragraphs[0], fn, 10, GRAY, key=GRAY)
        fy += 0.24
    if False and sl.bottom:  # 하단 따옴표 문장 금지
        tf = tbox(s, 0.0, ROW_H - 0.25 - bottom_h + 0.02, ROW_W, bottom_h, MSO_ANCHOR.MIDDLE)
        p = tf.paragraphs[0]
        para_fmt(p, 1.0, align=PP_ALIGN.CENTER)
        runs(p, f"“{sl.bottom}”", 17, NAVY, True, key=NAVY)
    if sl.notes:
        s.notes_slide.notes_text_frame.text = "\n".join(sl.notes)
    return s


def row_cover(s, meta: dict, toc: list[str]):
    shapes = {sh.name: sh for sh in s.shapes}
    if "Text Box 9" in shapes:
        tb = shapes["Text Box 9"]
        p = tb.text_frame.paragraphs[0]
        title = meta.get("title", "")
        set_para_text(p, title)
        r = p.runs[0]
        size = (r.font.size.pt if r.font.size else 32)
        fit = (tb.width / 914400 - 0.3) * 72 / max(text_w(title, 1) * 72, 1)
        if fit < size:
            r.font.size = Pt(max(18, int(fit)))
    if "Rectangle 3" in shapes:
        ps = shapes["Rectangle 3"].text_frame.paragraphs
        set_para_text(ps[0], meta.get("date", ""))
        if len(ps) > 1:
            set_para_text(ps[1], meta.get("dept", ""))
    if "Rectangle 13" in shapes and toc:
        tf = shapes["Rectangle 13"].text_frame
        ps = tf.paragraphs
        for i, item in enumerate(toc):
            if i < len(ps):
                set_para_text(ps[i], item)
            else:
                new = copy.deepcopy(ps[-1]._p)
                tf._txBody.append(new)
                set_para_text(tf.paragraphs[-1], item)
        for p in list(tf.paragraphs)[len(toc):]:
            tf._txBody.remove(p._p)
    if meta.get("subtitle") and "Text Box 9" in shapes:
        tb = shapes["Text Box 9"]
        tf = tbox(s, tb.left / 914400, (tb.top + tb.height) / 914400, tb.width / 914400, 0.4)
        p = tf.paragraphs[0]
        para_fmt(p, 1.0, align=PP_ALIGN.CENTER)
        runs(p, meta["subtitle"], 16, NAVY)


def render_row(spec: Spec, template: Path, out: Path):
    prs = Presentation(template)
    layout = prs.slides[2].slide_layout   # 본문 장(그라데이션 제목 바)
    cover = spec.meta.get("cover", "yes").lower() not in ("no", "false", "0")
    drop_slides(prs, {0} if cover else set())
    if cover:
        toc = [t.strip() for t in spec.meta.get("toc", "").split("|") if t.strip()]
        row_cover(prs.slides[0], spec.meta, toc)
    body = [sl for sl in spec.slides if sl.kind == "body"]
    k = 0
    for sl in spec.slides:
        if sl.kind == "body":
            k += 1
            row_body(prs, layout, sl, f"{k}/{len(body)}")
        else:
            row_body(prs, layout, sl, "")
    unify_lines(prs)
    prs.save(out)


# ── 세로 양식 (col.pptx, A4) — 부록5 '교육결과' 장표 스타일 ───────────────
#
#   [배너 제목]                                         '날짜 | 부서
#   1. 섹션 제목 : 헤드라인          ← 번호·제목 파란 굵게, 헤드라인 검정 굵게 (섹션 박스 없음)
#     ▪ 라벨 : 값                    ← ❍■○□▪ 1단계는 모두 ▪ 로, '라벨 :' 굵게
#        - 하위 / * 보충
#     ┌ 하늘색 헤더 표 ─────────┐    ← 【제목】은 표 위 작은 굵은 캡션
#     ┌──────┬─────────────┐     ← 【라벨】+문장이 이어지면 VOC형 라벨 박스(행 사이 점선)
#     │ 라벨 │ • 문장         │
#     └──────┴─────────────┘
#     ☞ 시사점 (파란 굵게)
#
# 한 쪽(A4)을 꽉 채우도록 글자 배율(0.82~1.15)과 섹션 간격을 자동으로 맞춘다.
# 쪽은 '## [새쪽] …'에서만 나누고, 최소 배율로도 넘칠 때만 섹션 단위로 다음 쪽으로 넘긴다.
COL_KEY = RGBColor(0x00, 0x00, 0xCC)       # 부록5 강조 파랑
COL_HEAD = RGBColor(0x00, 0x00, 0xCC)
COL_W, COL_H = 7.5, 10.0
COL_X, COL_BW = 0.29, 6.93                 # 본문 영역
COL_TOPN, COL_BOTTOM = 0.45, 9.7
COL_SCALES = [1.15, 1.1, 1.05, 1.0, 0.96, 0.92, 0.88, 0.85, 0.82]
DGRAY = RGBColor(0x40, 0x40, 0x40)
TBL_HEAD = "E5FFFF"
TBL_LINE = "BFBFBF"
TBL_EDGE = "4F81BD"
BOX_LABEL_W = 1.0
LEVEL1_COL = LEVEL1 + ("▪", "§")


def col_emph(rest: str) -> str:
    """1단계 문장: '라벨 : 값'의 라벨 굵게, 앞 '(라벨)' 파란 굵게, '→ 결과' 파란 굵게."""
    rest = rest.strip()
    m = re.match(r"^(\([^()]{1,12}\))\s*(.*)$", rest)
    if m and "**" not in m.group(1):
        rest = f"**{m.group(1)}** {m.group(2)}"
    elif "**" not in rest.split(":")[0] and "__" not in rest:
        m = re.match(r"^([^:：]{1,14}?)\s*[:：]\s*(.+)$", rest)
        if m:
            rest = f"__{m.group(1)}__ : {m.group(2)}"
    if "→" in rest:
        head, tail = rest.rsplit("→", 1)
        if tail.strip() and "**" not in tail and len(tail.strip()) <= 25:
            rest = f"{head.rstrip()} → **{tail.strip()}**"
    return rest


def csz(drawn: str, base: float, k: float, bullet: str = "l3") -> int:
    """줄 크기: 기호로 계층을 가려 범위 안의 정수로(❍ 1단계, ▪·☞·① 2단계, -·▷·※ 3단계, 기호 없는 글 2단계).
    '•'는 세로 양식에선 ▪ 아래 3단계, 가로 양식에선 ❍ 아래 2단계(bullet="l2")."""
    lv = level_of(drawn) or "l2"
    if lv == "bullet":
        lv = bullet
    elif lv == "dash":
        lv = "l3"
    return fs(lv, k, base)


def col_line(t: str):
    """(그릴 글, 크기, 굵게, 색, 왼쪽 여백, 내어쓰기, 앞 간격pt)"""
    if t.startswith(LEVEL1_COL) or re.match(r"^[①-⑩❶-❿]", t):
        if re.match(r"^[①-⑩❶-❿]", t):
            return col_emph(t), 12, False, BLACK, 0.12, 0.22, 5
        return "▪ " + col_emph(t[1:]), 12, False, BLACK, 0.12, 0.2, 5
    if t.startswith("•"):
        return "• " + t[1:].strip(), 11, False, BLACK, 0.34, 0.16, 2
    if t.startswith(("-", "–")):
        return "- " + t[1:].strip(), 11, False, DGRAY, 0.5, 0.14, 1
    if t.startswith("☞"):
        return "☞ " + t[1:].strip(), 12, True, COL_KEY, 0.12, 0.24, 5
    if t.startswith(("※", "*")):
        return t, 10, False, GRAY, 0.5, 0.0, 1
    if t.startswith("▷"):
        return t, 11, False, BLACK, 0.34, 0.17, 2
    return t, 12, False, BLACK, 0.12, 0.0, 3


class ColPen:
    """measure=True 이면 높이만 재고 그리지 않는다."""

    def __init__(self, s, k: float, measure: bool):
        self.s, self.k, self.measure = s, k, measure

    # 문장 묶음
    def lines(self, x, y, w, lines) -> float:
        k = self.k
        specs = [col_line(t) for t in lines]
        h = sum(text_h(t, csz(t, sz, k), w - left - 0.05, 1.1) + bf * k / 72 for t, sz, _, _, left, _, bf in specs) + 0.04
        if not self.measure:
            tf = tbox(self.s, x, y, w, h)
            for i, (t, sz, b, c, left, hang, bf) in enumerate(specs):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                para_fmt(p, 1.1, 0 if i == 0 else bf * k, hang=hang, left=left)
                runs(p, t, csz(t, sz, k), c, b, key=COL_KEY)
        return h

    def caption(self, x, y, w, t) -> float:
        k = self.k
        h = 11 * k * 1.25 / 72 + 0.02
        if not self.measure:
            tf = tbox(self.s, x + 0.12, y, w - 0.12, h)
            runs(tf.paragraphs[0], f"【 {t} 】", fs("l3", k, 11), NAVY, True)
        return h

    def table(self, x, y, w, rows) -> float:
        k = self.k
        size = fs("table", k, 11)
        ncol = max(len(r) for r in rows)
        rows = [r + [""] * (ncol - len(r)) for r in rows]
        wts = [max(0.5, max(text_w(r[c], size) for r in rows) + 0.2) for c in range(ncol)]
        cw = [w * v / sum(wts) for v in wts]
        hs = []
        for r in rows:
            nl = max(max(1, -(-text_w(v, size) * 1.05 // max(cw[j] - 0.1, 0.3))) for j, v in enumerate(r))
            hs.append(max(0.27 * k, nl * size * 1.2 / 72 + 0.08))
        if self.measure:
            return sum(hs) + 0.08
        gt = self.s.shapes.add_table(len(rows), ncol, I(x), I(y), I(w), I(sum(hs)))
        tbl = gt.table
        tblpr = tbl._tbl.tblPr
        tblpr.set("firstRow", "0")
        tblpr.set("bandRow", "0")
        for j, c in enumerate(cw):
            tbl.columns[j].width = I(c)
        num = re.compile(r"^[\s△▲▼↑↓+\-−]?[\d,.]+\s*(%p?|점|억|천|만|원|명|건|개|시간|hr|배|社)?[\s↑↓]*$")
        for i, r in enumerate(rows):
            tbl.rows[i].height = I(hs[i])
            for j, val in enumerate(r):
                cell = tbl.cell(i, j)
                cell.margin_left = cell.margin_right = I(0.05)
                cell.margin_top = cell.margin_bottom = I(0.01)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = cell.text_frame.paragraphs[0]
                para_fmt(p, 1.0)
                if i == 0:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor.from_string(TBL_HEAD)
                    runs(p, val, size, BLACK, True, key=COL_KEY)
                    p.alignment = PP_ALIGN.CENTER
                else:
                    cell.fill.background()
                    runs(p, val, size, key=COL_KEY)
                    # 사용자 규칙: 표 안의 글은 왼쪽, 숫자는 오른쪽 정렬
                    p.alignment = PP_ALIGN.RIGHT if num.match(re.sub(r"\*\*|__", "", val) or "x") else PP_ALIGN.LEFT
                tcpr = cell._tc.get_or_add_tcPr()
                for pos, side in enumerate(("L", "R", "T", "B")):
                    tag = qn(f"a:ln{side}")
                    old = tcpr.find(tag)
                    if old is not None:
                        tcpr.remove(old)
                    edge = (side == "T" and i == 0) or (side == "B" and i == len(rows) - 1)
                    outer = (side == "L" and j == 0) or (side == "R" and j == ncol - 1)
                    if outer:
                        ln = tcpr.makeelement(tag, {"w": "0"})
                        ln.append(ln.makeelement(qn("a:noFill"), {}))
                    else:
                        ln = tcpr.makeelement(tag, {"w": "12700" if edge else "3175"})
                        sf = ln.makeelement(qn("a:solidFill"), {})
                        sf.append(sf.makeelement(qn("a:srgbClr"), {"val": TBL_EDGE if edge else TBL_LINE}))
                        ln.append(sf)
                    tcpr.insert(pos, ln)
        return sum(hs) + 0.08

    def label_box(self, x, y, w, items) -> float:
        """[(라벨, 문장들)] → 왼쪽 회색 라벨 칸 + 오른쪽 문장, 행 사이 점선 (부록5 VOC 박스)."""
        k = self.k
        lw = BOX_LABEL_W * min(k, 1.05)
        tw = w - lw - 0.2
        heights = []
        for lab, lines in items:
            lines = [t if t.startswith(("•", "-", "–", "※", "*", "☞", "▷")) else "• " + re.sub(r"^[❍■○□◎▪§]\s*", "", t) for t in lines]
            th = sum(text_h(col_line(t)[0], csz(col_line(t)[0], col_line(t)[1], k), tw - 0.05, 1.1) + 2 * k / 72 for t in lines) + 0.06
            heights.append((lab, lines, max(th, 0.34 * k) + 0.08))
        h = sum(v[2] for v in heights) + 0.06
        if self.measure:
            return h + 0.08
        # 문장이 짧으면 오른쪽 공백이 남지 않게 상자 폭을 가장 긴 줄에 맞춘다(행마다 같은 폭)
        longest = max((text_w(col_line(t)[0], csz(col_line(t)[0], col_line(t)[1], k)) * 1.08 for _, ls, _ in heights for t in ls), default=tw)
        w = max(w * 0.4, min(w, lw + 0.2 + longest + 0.3))
        # 행마다 테두리 도형 하나: 글은 그 도형 자체의 글(왼쪽 여백 = 라벨 칸), 라벨 칸은 채운 도형
        yy = y
        for n, (lab, lines, rh) in enumerate(heights):
            rh = rh + (0.06 if n == len(heights) - 1 else 0)
            row = outline_box(self.s, x, yy, w, rh)
            rtf = row.text_frame
            rtf.word_wrap = True
            rtf.vertical_anchor = MSO_ANCHOR.MIDDLE
            rtf.margin_left, rtf.margin_right = I(lw + 0.2), I(0.08)
            rtf.margin_top = rtf.margin_bottom = I(0.04)
            for i, t in enumerate(lines):
                tt, sz, bb, cc, _, hang, bf = col_line(t)
                p = rtf.paragraphs[0] if i == 0 else rtf.add_paragraph()
                para_fmt(p, 1.1, 0 if i == 0 else 2 * k, hang=hang if hang else 0.0, left=0.0)
                runs(p, tt, csz(tt, sz, k), cc, bb, key=COL_KEY)
            b = self.s.shapes.add_shape(MSO_SHAPE.RECTANGLE, I(x + 0.06), I(yy + 0.05), I(lw), I(rh - 0.1))
            _drop_style(b)
            b.fill.solid()
            b.fill.fore_color.rgb = RGBColor(0xEE, 0xEE, 0xEE)
            b.line.fill.background()
            tf = b.text_frame
            tf.margin_left = tf.margin_right = I(0.03)
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.word_wrap = True
            p = tf.paragraphs[0]
            para_fmt(p, 1.0, align=PP_ALIGN.CENTER)
            runs(p, lab, fs("circle", k, 11) if text_w(lab, fs("circle", k, 11)) < lw - 0.1 else 10, BLACK, True)
            yy += rh
        return h + 0.08


def col_heading(sl: Slide, num: int | None) -> tuple[str, str]:
    head = re.sub(r"^\[새쪽\]\s*", "", sl.chapter)
    head = re.sub(r"\s+_\s+", " : ", head)
    if num is not None and not re.match(r"^([0-9]+\.|[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.|\[)", head):
        head = f"{num}. {head}"
    return head, (sl.headline or "")


def col_section(pen: ColPen, sl: Slide, y: float, num: int | None) -> float:
    k, s = pen.k, pen.s
    y0 = y
    head, hl = col_heading(sl, num)
    hsize = lsize = fs("l1", k, 14)   # 세로 양식 '1. 섹션 : 헤드라인' = 1단계(14~16pt)
    full = head + (" : " + hl.replace("**", "") if hl else "")
    one = text_w(head, hsize) + text_w(" : " + hl.replace("**", ""), lsize) if hl else text_w(head, hsize)
    nl = max(1, -(-one * 1.05 // (COL_BW - 0.1)))
    hh = nl * hsize * 1.25 / 72 + 0.06
    if not pen.measure:
        tf = tbox(s, COL_X - 0.05, y, COL_BW + 0.1, hh, MSO_ANCHOR.MIDDLE)
        p = tf.paragraphs[0]
        para_fmt(p, 1.05)
        runs(p, head, hsize, COL_HEAD, True)
        if hl:
            runs(p, " : " + hl, lsize, BLACK, True, key=COL_KEY)
    y += hh + 0.05 * k
    if sl.subline:
        y += pen.lines(COL_X, y, COL_BW, [sl.subline])

    blocks = [b for col in sl.columns for b in col]
    i = 0
    while i < len(blocks):
        blk = blocks[i]
        if blk.title and blk.lines and not blk.table:
            group = []
            while i < len(blocks) and blocks[i].title and blocks[i].lines and not blocks[i].table:
                group.append((blocks[i].title.strip("【】 "), blocks[i].lines))
                i += 1
            y += pen.label_box(COL_X + 0.12, y + 0.02, COL_BW - 0.12, group) + 0.02
            continue
        if blk.title:
            y += pen.caption(COL_X, y, COL_BW, blk.title.strip("【】 "))
        if blk.table:
            y += pen.table(COL_X + 0.12, y, COL_BW - 0.12, blk.table)
        if blk.lines:
            y += pen.lines(COL_X, y, COL_BW, blk.lines)
        i += 1
    if sl.footnotes:
        y += pen.lines(COL_X, y, COL_BW, sl.footnotes)
    return y - y0


def _col_template_page(prs, spec: Spec):
    """양식 1쪽에서 배너 그림과 제목만 남긴다. 반환: (쪽, 레이아웃, 본문 시작 y)."""
    drop_slides(prs, {0})
    first = prs.slides[0]
    layout = first.slide_layout
    pics = [sh for sh in first.shapes if sh.shape_type == 13 and sh.top < I(0.3) and sh.width > I(5)]
    banner_b = max((sh.top + sh.height for sh in pics), default=I(0.55)) / 914400
    texts = [sh for sh in first.shapes if sh.has_text_frame and sh.text_frame.text.strip()
             and sh.top < I(banner_b) and sh.width > I(3)]
    title = next((sh for sh in texts if sh.name == "TextBox 6"), None) or (max(texts, key=lambda sh: sh.width) if texts else None)
    keep = {sh.shape_id for sh in pics} | ({title.shape_id} if title is not None else set())
    for sh in list(first.shapes):
        if sh.shape_id not in keep:
            sh._element.getparent().remove(sh._element)
    if title is not None:
        set_para_text(title.text_frame.paragraphs[0], spec.meta.get("title", ""))
        for p in title.text_frame.paragraphs[1:]:
            p._p.getparent().remove(p._p)
    else:
        tf = tbox(first, 0.0, 0.08, COL_W, banner_b - 0.1, MSO_ANCHOR.MIDDLE)
        para_fmt(tf.paragraphs[0], 1.0, align=PP_ALIGN.CENTER)
        runs(tf.paragraphs[0], spec.meta.get("title", ""), 18, BLACK, True)
    top = banner_b + 0.12
    stamp = " | ".join(v for v in (spec.meta.get("date", ""), spec.meta.get("dept", "")) if v)
    if stamp:
        tf = tbox(first, 4.4, banner_b + 0.01, 3.0, 0.22)
        para_fmt(tf.paragraphs[0], 1.0, align=PP_ALIGN.RIGHT)
        runs(tf.paragraphs[0], stamp, 9, GRAY)
        top += 0.12
    return first, layout, top


def render_col(spec: Spec, template: Path, out: Path):
    prs = Presentation(template)
    first, layout, top1 = _col_template_page(prs, spec)

    # 쪽 나누기: [새쪽]·간지에서만, 최소 배율로도 넘치면 섹션 단위로 넘긴다
    items, num = [], 0
    for sl in spec.slides:
        if sl.kind == "body":
            num += 1
        items.append((sl, num if sl.kind == "body" else None))
    pages: list[list] = [[]]
    for sl, n in items:
        if sl.kind == "section" or sl.chapter.startswith("[새쪽]"):
            if pages[-1]:
                pages.append([])
            if sl.kind == "section":
                continue
        pages[-1].append((sl, n))
    pages = [p for p in pages if p]

    def need(pg, k, top):
        pen = ColPen(None, k, True)
        return sum(col_section(pen, sl, 0.0, n) for sl, n in pg) + 0.16 * k * (len(pg) - 1), COL_BOTTOM - top

    fitted: list[list] = []
    for pg in pages:
        queue = list(pg)
        while queue:
            cur = []
            top = top1 if not fitted else COL_TOPN
            while queue:
                cur.append(queue.pop(0))
                h, room = need(cur, COL_SCALES[-1], top)
                if h > room and len(cur) > 1:
                    queue.insert(0, cur.pop())
                    break
            fitted.append(cur)

    warns = []
    for pno, pg in enumerate(fitted):
        s = first if pno == 0 else prs.slides.add_slide(layout)
        if pno:
            for ph in list(s.placeholders):
                ph._element.getparent().remove(ph._element)
        top = top1 if pno == 0 else COL_TOPN
        k = None
        for kk in COL_SCALES:
            h, room = need(pg, kk, top)
            if h <= room:
                k = kk
                break
        if k is None:
            k = COL_SCALES[-1]
            h, room = need(pg, k, top)
            warns.append(f"{pno + 1}쪽: 약 {h - room:.2f}인치 넘침 → 문안을 줄이거나 '## [새쪽]'으로 나눌 것")
        spare = max(0.0, room - h)
        fill = h / room if room else 1
        gap = 0.16 * k + (min(0.35, spare / (len(pg) - 1)) if len(pg) > 1 else 0)
        if fill < 0.6 and len(fitted) > 1:
            warns.append(f"{pno + 1}쪽: 쪽의 {fill:.0%}만 채움 → 앞쪽과 합치거나 장 수를 줄일 것")
        y = top
        pen = ColPen(s, k, False)
        for sl, n in pg:
            y += col_section(pen, sl, y, n) + gap
            if sl.notes:
                s.notes_slide.notes_text_frame.text = "\n".join(sl.notes)
        print(f"  {pno + 1}쪽: 섹션 {len(pg)}개, 글자 배율 {k:.2f}, 채움 {min(fill, 1):.0%}")
    for w in warns:
        print("  ⚠", w)
    out.parent.mkdir(parents=True, exist_ok=True)
    unify_lines(prs)
    prs.save(out)
    return len(fitted)


# ── 실행 ───────────────────────────────────────────────────────────────
def main():
    ap = argparse.ArgumentParser(description="report_spec.md → 회사 양식 PPTX (row 가로 / col A4 세로)")
    ap.add_argument("spec", type=Path)
    ap.add_argument("-o", "--out", type=Path)
    ap.add_argument("--layout", choices=("row", "col"))
    ap.add_argument("--template", type=Path, help="양식 파일을 직접 지정(기본: templates/row.pptx·col.pptx)")
    ap.add_argument("--check", action="store_true", help="양식 점검만 수행")
    args = ap.parse_args()

    raw = args.spec.read_text(encoding="utf-8-sig")
    spec = parse_spec(raw)
    if not spec.slides:
        sys.exit("장표가 없습니다. '## 장 제목'으로 장표를 시작하세요.")
    msgs = lint_text(raw) + check(spec)
    if args.check:
        print("\n".join(msgs) if msgs else "점검 통과: 지적 사항 없음")
        return
    from spec_lint import gate
    gate(msgs)
    layout = args.layout or spec.meta.get("layout", "row").strip().lower()
    if layout not in ("row", "col"):
        sys.exit("layout은 row 또는 col 입니다.")
    template = args.template or TEMPLATES / f"{layout}.pptx"
    if not template.exists():
        sys.exit(f"양식 파일이 없습니다: {template}")
    out = args.out or args.spec.with_name(args.spec.stem + f"_{layout}.pptx")
    if layout == "row":
        render_row(spec, template, out)
        n = sum(1 for sl in spec.slides if sl.kind == "body")
        print(f"생성: {out}  (가로 양식, 본문 {n}장)")
    else:
        pages = render_col(spec, template, out)
        print(f"생성: {out}  (A4 세로 양식, {pages}쪽)")
    if msgs:
        print("양식 점검 지적:")
        print("\n".join("  - " + m for m in msgs))


if __name__ == "__main__":
    main()
