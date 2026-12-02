#!/usr/bin/env python3
"""
koreport-skill — 모든 도표·도형의 선을 하나의 규격으로 통일한다(렌더러가 저장 직전에 호출).

  선 색   #A6A6A6
  외곽선  1pt    — 표의 바깥 테두리(맨 위·맨 아래·맨 왼쪽·맨 오른쪽 칸의 바깥 변), 도형(박스·사각형·원)의 윤곽선
  내부선  0.25pt — 표 안의 칸 사이 선, 박스 안 구분선·점선 같은 연결선(connector)
  표 맨 윗줄(머리 행) 채우기 색  #E0E0E0

이미 보이는 선만 바꾼다. 없는 선을 새로 만들지 않으므로(예: 좌우가 열린 표는 그대로 열림) 양식의 모양은 유지된다.
그림(배너 등)과 자리표시자(제목 바)는 건드리지 않는다.
"""

from __future__ import annotations

from pptx.oxml.ns import qn
from pptx.util import Pt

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


def _table(tbl):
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
            tcpr = tbl.cell(i, j)._tc.find(qn("a:tcPr"))
            if tcpr is None:
                continue
            edge = {"T": i == 0, "B": i == nr - 1, "L": j == 0, "R": j == nc - 1}
            for side in ("L", "R", "T", "B"):
                _set_ln(tcpr.find(qn(f"a:ln{side}")), OUTER if edge[side] else INNER)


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


def unify_lines(prs):
    for slide in prs.slides:
        for sh in slide.shapes:
            _shape(sh)
