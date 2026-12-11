#!/usr/bin/env python3
"""
koreport-skill — 모든 도표·도형의 선을 하나의 규격으로 통일한다(렌더러가 저장 직전에 호출).

  선 색   #A6A6A6
  외곽선  1pt    — 표의 바깥 테두리(맨 위·맨 아래·맨 왼쪽·맨 오른쪽 칸의 바깥 변), 도형(박스·사각형·원)의 윤곽선
  내부선  0.25pt — 표 안의 칸 사이 선, 박스 안 구분선·점선 같은 연결선(connector)
  표 맨 윗줄(머리 행) 채우기 색  #E0E0E0
  표 안 정렬  머리 행 = 가운데 / 본문 = 모든 열의 글은 왼쪽, 숫자는 오른쪽 (예외 없음, 첫 열만이 아님)

렌더러가 칸마다 정렬을 어떻게 정했든 이 마지막 단계가 덮어쓴다. 렌더러를 거치지 않은 PPTX
(PPT Master 결과, 직접 만든 표, 기존 파일)는 scripts/finalize_pptx.py 로 같은 단계를 거친다.

표: 칸마다 네 변의 선을 명시한다. 선 지정이 빠진 변(표 스타일 기본선에 의존 — python-pptx로 만든 표,
합친 칸)은 새로 만들어 넣고, 양식이 일부러 숨긴 선(noFill, 예: 좌우가 열린 표)은 그대로 둔다.
도형: 이미 보이는 선만 바꾼다(없는 윤곽선을 새로 만들지 않음).
그림(배너 등)과 자리표시자(제목 바)는 건드리지 않는다.
"""

from __future__ import annotations

from lxml import etree
from pptx.oxml.ns import qn
from pptx.util import Pt

import copy
import re

NUM_CELL = re.compile(r"^[\s△▲▼↑↓+\-−~]?[\d,.]+\s*(%p?|점|억|천|만|원|명|건|개|시간|hr|h|일|회|배|社|개사|차수|%p)?[\s↑↓]*$")
LINE_HEX = "A6A6A6"
HEAD_FILL = "E0E0E0"
OUTER = int(Pt(1))
INNER = int(Pt(0.25))


def _set_ln(ln, width: int):
    """a:ln 요소를 보이는 선으로 보고 색·굵기를 바꾼다. 선이 없음(noFill·w=0)이면 그대로 둔다."""
    if ln is None or ln.find(qn("a:noFill")) is not None:
        return
    if ln.get("w") == "0":
        return
    ln.set("w", str(width))
    for tag in ("a:solidFill", "a:gradFill", "a:pattFill"):
        for el in ln.findall(qn(tag)):
            ln.remove(el)
    sf = ln.makeelement(qn("a:solidFill"), {})
    sf.append(sf.makeelement(qn("a:srgbClr"), {"val": LINE_HEX}))
    ln.insert(0, sf)


def is_number(text: str) -> bool:
    t = text.replace("**", "").strip()
    return bool(t) and bool(NUM_CELL.match(t))


def cell_align(i: int, text: str):
    """머리 행(i==0)은 가운데, 본문은 숫자면 오른쪽·글이면 왼쪽."""
    from pptx.enum.text import PP_ALIGN
    if i == 0:
        return PP_ALIGN.CENTER
    return PP_ALIGN.RIGHT if is_number(text) else PP_ALIGN.LEFT


def _align(tbl):
    for i, row in enumerate(tbl.rows):
        for cell in row.cells:
            al = cell_align(i, cell.text_frame.text)
            for p in cell.text_frame.paragraphs:
                p.alignment = al
            if i == 0:  # 머리 행(항목 이름 칸)은 가로·세로 모두 가운데
                from pptx.enum.text import MSO_ANCHOR
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE


TC_ORDER = ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D", "noFill", "solidFill",
            "gradFill", "blipFill", "pattFill", "grpFill", "headers", "extLst"]


def _new_ln(tcpr, side: str, width: int):
    """칸 테두리 a:ln{side}를 새로 만들어 스키마 순서 자리에 넣는다(색 #A6A6A6, 실선)."""
    for el in tcpr.findall(qn(f"a:ln{side}")):
        tcpr.remove(el)
    ln = tcpr.makeelement(qn(f"a:ln{side}"), {"w": str(width), "cap": "flat", "cmpd": "sng", "algn": "ctr"})
    sf = ln.makeelement(qn("a:solidFill"), {})
    sf.append(sf.makeelement(qn("a:srgbClr"), {"val": LINE_HEX}))
    ln.append(sf)
    ln.append(ln.makeelement(qn("a:prstDash"), {"val": "solid"}))
    rank = TC_ORDER.index(f"ln{side}")
    idx = 0
    for k, child in enumerate(list(tcpr)):
        name = etree.QName(child).localname
        if name in TC_ORDER and TC_ORDER.index(name) < rank:
            idx = k + 1
    tcpr.insert(idx, ln)


def table_edges(tbl, i: int, j: int) -> dict:
    """칸 (i, j)의 네 변이 표 바깥 테두리인지. 합친 칸(gridSpan·rowSpan)은 끝 칸까지 본다."""
    nr, nc = len(tbl.rows), len(tbl.columns)
    tc = tbl.cell(i, j)._tc
    gs = int(tc.get("gridSpan", "1"))
    rs = int(tc.get("rowSpan", "1"))
    return {"L": j == 0, "R": j + gs - 1 >= nc - 1, "T": i == 0, "B": i + rs - 1 >= nr - 1}


def _table(tbl):
    """표 선은 칸마다 명시한다: 바깥 테두리 1pt, 칸 사이 0.25pt, #A6A6A6.
    선 지정이 빠진 변(표 스타일 기본선에 의존 — python-pptx로 만든 표가 이렇다)은 새로 만들어 넣고,
    보이는 선은 규격으로 바꾼다. 양식이 일부러 숨긴 선(noFill·w=0, 예: 좌우가 열린 표)은 그대로 둔다.
    합친 칸은 끝 칸 위치로 바깥 테두리 여부를 정한다."""
    _align(tbl)
    rows = list(tbl.rows)
    nr = len(rows)
    nc = len(tbl.columns)
    from pptx.dml.color import RGBColor
    for j in range(nc):  # 맨 윗줄 색 통일
        cell = tbl.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor.from_string(HEAD_FILL)
    for i in range(nr):
        for j in range(nc):
            tcpr = tbl.cell(i, j)._tc.get_or_add_tcPr()
            edge = table_edges(tbl, i, j)
            for side in ("L", "R", "T", "B"):
                width = OUTER if edge[side] else INNER
                ln = tcpr.find(qn(f"a:ln{side}"))
                if ln is None:
                    _new_ln(tcpr, side, width)
                else:
                    _set_ln(ln, width)


def table_line_issues(tbl) -> list[str]:
    """칸 테두리가 없거나(표 스타일 의존) 색·굵기가 규격(바깥 1pt·안쪽 0.25pt·#A6A6A6)과 다른 칸."""
    out = []
    for i in range(len(tbl.rows)):
        for j in range(len(tbl.columns)):
            tc = tbl.cell(i, j)._tc
            if tc.get("hMerge") == "1" or tc.get("vMerge") == "1":
                continue
            tcpr = tc.find(qn("a:tcPr"))
            edge = table_edges(tbl, i, j)
            for side in ("L", "R", "T", "B"):
                want = OUTER if edge[side] else INNER
                ln = None if tcpr is None else tcpr.find(qn(f"a:ln{side}"))
                if ln is None:
                    out.append(f"{i + 1}행 {j + 1}열 {side}변 선 없음(표 스타일 기본선에 의존)")
                    continue
                if ln.find(qn("a:noFill")) is not None or ln.get("w") == "0":
                    continue  # 양식이 일부러 숨긴 선
                clr = ln.find(qn("a:solidFill") + "/" + qn("a:srgbClr"))
                w = int(ln.get("w", str(want)))
                if clr is None or clr.get("val", "").upper() != LINE_HEX or w != want:
                    got = "없음" if clr is None else "#" + clr.get("val", "")
                    out.append(f"{i + 1}행 {j + 1}열 {side}변 {w / 12700:g}pt {got} → {want / 12700:g}pt #{LINE_HEX}")
    return out


def _shape(sh):
    if sh.shape_type == 6:  # 그룹
        for c in sh.shapes:
            _shape(c)
        return
    if getattr(sh, "has_table", False) and sh.has_table:
        _table(sh.table)
        return
    if sh.shape_type == 13 or sh.is_placeholder:  # 그림, 제목 자리표시자
        return
    spPr = sh._element.find(qn("p:spPr"))
    if spPr is None:
        return
    ln = spPr.find(qn("a:ln"))
    if ln is None:
        return
    is_connector = sh._element.tag == qn("p:cxnSp")
    _set_ln(ln, INNER if is_connector else OUTER)


# ── 도형 안 글: 도형 자체를 텍스트 상자로 / 도형 선은 항상 맨 위 ─────────────
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
EMU_IN = 914400


def _xywh(el):
    off = el.find(f"{P}spPr/{A}xfrm/{A}off")
    ext = el.find(f"{P}spPr/{A}xfrm/{A}ext")
    if off is None or ext is None:
        return None
    x, y = int(off.get("x")), int(off.get("y"))
    return x, y, x + int(ext.get("cx")), y + int(ext.get("cy"))


def _is_textbox(el) -> bool:
    c = el.find(f"{P}nvSpPr/{P}cNvSpPr")
    return c is not None and c.get("txBox") == "1"


def _text(el) -> str:
    return "".join(t.text or "" for t in el.iter(f"{A}t")).strip()


def _visible(spPr, tag) -> bool:
    if tag == "ln":
        ln = spPr.find(f"{A}ln")
        return ln is not None and ln.find(f"{A}noFill") is None and ln.get("w") != "0"
    return any(spPr.find(f"{A}{t}") is not None for t in ("solidFill", "pattFill", "gradFill", "blipFill"))


def _is_container(el) -> bool:
    """글을 담을 수 있는 도형: 선이나 채우기가 보이는 사각형류이고 아직 글이 없음."""
    if el.tag != f"{P}sp" or _is_textbox(el) or el.find(f"{P}nvSpPr/{P}nvPr/{P}ph") is not None:
        return False
    spPr = el.find(f"{P}spPr")
    geom = spPr.find(f"{A}prstGeom") if spPr is not None else None
    if geom is None or geom.get("prst") not in ("rect", "roundRect", "snip1Rect", "round2SameRect"):
        return False
    return (_visible(spPr, "ln") or _visible(spPr, "fill")) and not _text(el)


def _inside(inner, outer, tol=int(0.03 * EMU_IN)) -> bool:
    return inner[0] >= outer[0] - tol and inner[1] >= outer[1] - tol and inner[2] <= outer[2] + tol and inner[3] <= outer[3] + tol


def merge_text_into_shapes(slide):
    """도형 안에 따로 놓인 텍스트 상자의 글을 도형 자체의 글로 옮기고 텍스트 상자를 지운다.
    안에 든 텍스트 상자들이 같은 왼쪽 위치에 위아래로 쌓여 있을 때만 합친다(아니면 점검기가 보고)."""
    tree = slide.shapes._spTree
    els = [e for e in tree if e.tag == f"{P}sp"]
    for box in els:
        if not _is_container(box):
            continue
        bb = _xywh(box)
        if bb is None:
            continue
        inner = []
        for e in els:
            if e is box or not _is_textbox(e) or not _text(e):
                continue
            r = _xywh(e)
            if r and _inside(r, bb):
                inner.append((r, e))
        if not inner:
            continue
        lefts = {round(r[0] / EMU_IN, 1) for r, _ in inner}
        if len(lefts) > 1:
            continue
        inner.sort(key=lambda t: t[0][1])
        first_r, first = inner[0]
        body = copy.deepcopy(first.find(f"{P}txBody"))
        for _, e in inner[1:]:
            for p_el in e.find(f"{P}txBody").findall(f"{A}p"):
                body.append(copy.deepcopy(p_el))
        bpr = body.find(f"{A}bodyPr")
        if bpr is None:
            bpr = body.makeelement(f"{A}bodyPr", {})
            body.insert(0, bpr)
        lI = int(bpr.get("lIns", "91440")); tI = int(bpr.get("tIns", "45720"))
        bpr.set("lIns", str(max(0, first_r[0] - bb[0] + lI)))
        bpr.set("tIns", str(max(0, first_r[1] - bb[1] + tI)))
        bpr.set("rIns", str(max(45720, bb[2] - max(r[2] for r, _ in inner))))
        bpr.set("bIns", "45720")
        bpr.set("wrap", "square")
        bpr.set("anchor", "t")
        for child in list(bpr):
            if child.tag in (f"{A}spAutoFit", f"{A}normAutofit"):
                bpr.remove(child)
        old = box.find(f"{P}txBody")
        if old is not None:
            box.remove(old)
        box.append(body)
        for _, e in inner:
            tree.remove(e)


def raise_outlines(slide):
    """도형 선이 채우기·글 상자에 가려지지 않게, 채우기 없는 테두리 도형과 연결선을 맨 위로 올린다."""
    tree = slide.shapes._spTree
    top = []
    for e in list(tree):
        if e.tag == f"{P}cxnSp":
            top.append(e)
        elif e.tag == f"{P}sp" and not _is_textbox(e):
            spPr = e.find(f"{P}spPr")
            if spPr is not None and _visible(spPr, "ln") and not _visible(spPr, "fill"):
                top.append(e)
    for e in top:
        tree.remove(e)
        tree.append(e)


def round_font_sizes(slide) -> int:
    """소수점 글자 크기(12.5pt 등)를 정수 pt로 반올림한다(font_rule: 소수점 크기 금지)."""
    n = 0
    for tag in ("rPr", "endParaRPr", "defRPr"):
        for el in slide._element.iter(f"{A}{tag}"):
            sz = el.get("sz")
            if sz and int(sz) % 100:
                el.set("sz", str((int(sz) + 50) // 100 * 100))
                n += 1
    return n


def unify_lines(prs):
    """최종 처리: 도형 안 글 합치기 → 선·표 규격 → 도형 선 맨 위로 → 글자 크기 정수화."""
    for slide in prs.slides:
        merge_text_into_shapes(slide)
        for sh in slide.shapes:
            _shape(sh)
        raise_outlines(slide)
        round_font_sizes(slide)
