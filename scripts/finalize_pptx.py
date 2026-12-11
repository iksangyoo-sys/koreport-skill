#!/usr/bin/env python3
"""
koreport-skill — 완성 PPTX 최종 처리·점검 (모든 장표가 전달 전에 거치는 마지막 단계)

렌더러(spec_to_*.py)는 저장 직전에 자동으로 이 처리를 한다. 렌더러를 거치지 않은 PPTX
— PPT Master 결과, merge_slides.py 병합본, python-pptx로 직접 만든 표, 사용자가 준 기존 파일 —
는 반드시 이 스크립트를 실행한 뒤 전달한다.

점검(--check)에는 슬라이드 상하좌우 여백 균형, 1~2단어 때문에 줄이 바뀌는 문장(고아 줄)도 들어 있다
(처리는 하지 않음 → 문안을 고쳐 다시 렌더링).

처리(회사 양식 공통 규칙):
  - 표 머리 행 = 가운데, #E0E0E0 / 본문 = 모든 열의 글 왼쪽, 숫자 오른쪽 (예외 없음)
  - 모든 도표·도형 선 = #A6A6A6, 외곽 1pt, 내부 0.25pt

사용법:
    python finalize_pptx.py <in.pptx> [-o out.pptx]   # 처리해서 저장(기본: 덮어쓰기)
    python finalize_pptx.py <in.pptx> --check         # 위반만 보고(종료 코드 1)
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from line_style import HEAD_FILL, LINE_HEX, cell_align, table_line_issues, unify_lines  # noqa: E402

from pptx import Presentation  # noqa: E402
from pptx.enum.text import PP_ALIGN  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

NAMES = {PP_ALIGN.LEFT: "왼쪽", PP_ALIGN.RIGHT: "오른쪽", PP_ALIGN.CENTER: "가운데", None: "기본(왼쪽)"}


def _tables(shapes):
    for sh in shapes:
        if sh.shape_type == 6:
            yield from _tables(sh.shapes)
        elif getattr(sh, "has_table", False) and sh.has_table:
            yield sh


def check(prs) -> list[str]:
    msgs = []
    for sno, slide in enumerate(prs.slides, 1):
        for sh in _tables(slide.shapes):
            tbl = sh.table
            for i, row in enumerate(tbl.rows):
                for j, cell in enumerate(row.cells):
                    text = cell.text_frame.text.strip()
                    if not text:
                        continue
                    want = cell_align(i, text)
                    for p in cell.text_frame.paragraphs:
                        got = p.alignment
                        ok = got == want or (got is None and want == PP_ALIGN.LEFT)
                        if not ok:
                            msgs.append(f"{sno}쪽 표 {i + 1}행 {j + 1}열 '{text[:12]}': {NAMES.get(got, got)} 정렬 → {NAMES[want]}이어야 함")
                            break
                if i == 0:
                    for j, cell in enumerate(row.cells):
                        try:
                            rgb = str(cell.fill.fore_color.rgb)
                        except Exception:
                            rgb = "없음"
                        if rgb != HEAD_FILL:
                            msgs.append(f"{sno}쪽 표 머리 행 {j + 1}열 색 {rgb} → #{HEAD_FILL}이어야 함")
                            break
            lines = table_line_issues(tbl)   # 바깥 1pt·안쪽 0.25pt·#A6A6A6, 칸마다 명시(합친 칸 포함)
            if lines:
                ex = "; ".join(lines[:3]) + (f" 외 {len(lines) - 3}곳" if len(lines) > 3 else "")
                msgs.append(f"{sno}쪽 표 선 규격 위반 {len(lines)}곳 — {ex}")
    return msgs


EMU = 914400
MIN_EDGE = 0.25      # 내용이 슬라이드 가장자리에 이보다 가까우면 위반(인치)
LR_TOL = 0.3         # 좌우 여백 차이 허용(인치)
TB_TOL = 0.6         # 위(머리 아래 빈칸)·아래 여백 차이 허용(인치)
BOTTOM_EMPTY = 0.22  # 아래 빈 영역이 본문 영역의 이 비율을 넘으면 위반


def _flat(shapes):
    for sh in shapes:
        if sh.shape_type == 6:
            yield from _flat(sh.shapes)
        else:
            yield sh


def _has_ink(sh) -> bool:
    if getattr(sh, "has_table", False) and sh.has_table:
        return True
    if sh.has_text_frame and sh.text_frame.text.strip():
        return True
    ln = sh._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}ln")
    fill = sh._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}solidFill")
    return ln is not None or fill is not None


def _ink_box(sh, x, y, w, h):
    """글 상자는 상자 크기가 아니라 글이 실제로 차지하는 폭으로 잰다(가운데 정렬 전폭 상자 대비)."""
    if not sh.has_text_frame or (getattr(sh, "has_table", False) and sh.has_table):
        return x, y, x + w, y + h
    if sh.shape_type not in (17,) and _has_line_or_fill(sh):
        return x, y, x + w, y + h          # 테두리·채우기 있는 도형은 도형 크기 그대로
    widest, centered = 0.0, True
    for p in sh.text_frame.paragraphs:
        t = "".join(r.text for r in p.runs)
        if not t.strip():
            continue
        size = next((r.font.size.pt for r in p.runs if r.font.size), 12)
        tw = sum(1.0 if ord(c) > 0x2E80 else 0.55 for c in t) * size / 72
        widest = max(widest, min(tw, w))
        if p.alignment not in (PP_ALIGN.CENTER,):
            centered = False
    if widest == 0:
        return x, y, x + w, y + h
    if centered:
        cx = x + w / 2
        return cx - widest / 2, y, cx + widest / 2, y + h
    m = sh.text_frame.margin_left / EMU if sh.text_frame.margin_left is not None else 0.1
    return x + m, y, x + m + widest, y + h


def _has_line_or_fill(sh) -> bool:
    A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    sp = sh._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}spPr")
    if sp is None:
        return False
    ln = sp.find(A + "ln")
    has_ln = ln is not None and ln.find(A + "noFill") is None
    return has_ln or sp.find(A + "solidFill") is not None or sp.find(A + "pattFill") is not None


def check_margins(prs) -> list[str]:
    """슬라이드마다 본문 내용의 경계 상자로 상하좌우 여백 균형을 본다.
    머리(배너 그림·제목 자리표시자·쪽 번호처럼 맨 위 1인치 안의 장식)는 빼고 본문만 잰다."""
    W, H = prs.slide_width / EMU, prs.slide_height / EMU
    msgs = []
    for sno, slide in enumerate(prs.slides, 1):
        shapes = list(_flat(slide.shapes))
        head_b = 0.0
        body = []
        for sh in shapes:
            if sh.width is None or sh.top is None:
                continue
            x, y, w, h = sh.left / EMU, sh.top / EMU, sh.width / EMU, sh.height / EMU
            in_head = y < 1.0 and (sh.shape_type == 13 or sh.is_placeholder or (y + h) <= 1.0)
            if in_head or sh.shape_type == 13:
                head_b = max(head_b, y + h) if y < 1.0 else head_b
                continue
            if not _has_ink(sh) or w < 0.05 and h < 0.05:
                continue
            body.append(_ink_box(sh, x, y, w, h))
        if not body:
            continue
        paras = [p for sh in shapes if sh.has_text_frame for p in sh.text_frame.paragraphs if p.text.strip()]
        has_tbl = any(getattr(sh, "has_table", False) and sh.has_table for sh in shapes)
        if paras and not has_tbl and all(p.alignment == PP_ALIGN.CENTER for p in paras):
            continue   # 표지·간지(모두 가운데 정렬)는 여백 균형 대상이 아님
        big = any(r.font.size and r.font.size.pt >= 24 for sh in shapes if sh.has_text_frame and not sh.is_placeholder
                  and sh.top is not None and sh.top / EMU >= 1.0 for p in sh.text_frame.paragraphs for r in p.runs)
        if re.search(r"구역|표지|간지|Title Slide|Section", slide.slide_layout.name or "") or (big and not has_tbl):
            continue   # 표지·간지
        L = min(b[0] for b in body); T = min(b[1] for b in body)
        R = max(b[2] for b in body); B = max(b[3] for b in body)
        left, right, bottom = L, W - R, H - B
        top_gap = T - head_b
        tag = f"{sno}쪽"
        if min(left, right) < MIN_EDGE:
            side = "왼쪽" if left < right else "오른쪽"
            msgs.append(f"{tag}: 내용이 {side} 가장자리에 너무 붙음(여백 {min(left, right):.2f}in < {MIN_EDGE}in)")
        if bottom < MIN_EDGE - 0.05:
            msgs.append(f"{tag}: 내용이 아래 가장자리에 너무 붙음·넘침(여백 {bottom:.2f}in)")
        if abs(left - right) > LR_TOL:
            msgs.append(f"{tag}: 좌우 여백 불균형(왼쪽 {left:.2f}in, 오른쪽 {right:.2f}in) — 본문 폭을 가운데로 맞출 것")
        area = H - head_b
        if area > 0 and bottom / area > BOTTOM_EMPTY:
            msgs.append(f"{tag}: 아래가 {bottom:.2f}in({bottom / area:.0%}) 비어 상하 불균형 — 내용을 늘리거나 장을 합치거나 간격을 고르게")
        elif bottom - max(top_gap, 0) > TB_TOL:
            msgs.append(f"{tag}: 상하 여백 불균형(위 {top_gap:.2f}in, 아래 {bottom:.2f}in)")
        if top_gap > 0.8:
            msgs.append(f"{tag}: 머리 아래 빈칸이 큼({top_gap:.2f}in) — 본문을 위로 올릴 것")
    return msgs


def _cw(ch: str) -> float:
    o = ord(ch)
    if ch == " ":
        return 0.3
    return 1.0 if (o >= 0x1100 and not 0x2000 <= o <= 0x206F) else 0.56


def _wrap_last(text: str, size: float, width: float):
    """단어 단위로 줄을 나눠 (줄 수, 마지막 줄 단어 수, 마지막 줄 폭 비율)을 돌려준다."""
    if width <= 0.3:
        return 1, 0, 1.0
    width = width / 1.06   # 실제 렌더링(자간·굵은 글씨)은 추정보다 약 6% 넓다 — 줄이 꽉 찬 문장도 넘침 위험으로 본다
    words = text.split()
    lines, cur, cur_w = 1, [], 0.0
    sp = 0.3 * size / 72
    for w in words:
        ww = sum(_cw(c) for c in w) * size / 72
        add = ww + (sp if cur else 0)
        if cur and cur_w + add > width:
            lines += 1
            cur, cur_w = [w], ww
        else:
            cur.append(w)
            cur_w += add
    return lines, len(cur), cur_w / width


def _para_size(p, default=12.0):
    return next((r.font.size.pt for r in p.runs if r.font.size), default)


def check_orphans(prs) -> list[str]:
    """1~2단어 때문에 줄이 바뀌는 문장(마지막 줄에 1~2단어만 남음)을 찾는다."""
    msgs = []

    def frame_paras(tf, width, where):
        ml = (tf.margin_left or 91440) / EMU
        mr = (tf.margin_right or 91440) / EMU
        for p in tf.paragraphs:
            t = "".join(r.text for r in p.runs).strip()
            if len(t) < 6:
                continue
            pPr = p._p.pPr
            marL = int(pPr.get("marL", "0")) / EMU if pPr is not None else 0.0
            avail = width - ml - mr - marL
            n, last_words, ratio = _wrap_last(t, _para_size(p), avail)
            if n >= 2 and last_words <= 2 and ratio < 0.3:
                msgs.append(f"{where}: '{t[:24]}…' 마지막 줄에 {last_words}단어만 넘어감 → 1줄이 되게 문장을 줄일 것")

    for sno, slide in enumerate(prs.slides, 1):
        for sh in _flat(slide.shapes):
            if getattr(sh, "has_table", False) and sh.has_table:
                tbl = sh.table
                for i, row in enumerate(tbl.rows):
                    for j, cell in enumerate(row.cells):
                        frame_paras(cell.text_frame, tbl.columns[j].width / EMU, f"{sno}쪽 표 {i + 1}행 {j + 1}열")
            elif sh.has_text_frame and sh.width and sh.text_frame.word_wrap is not False and not sh.is_placeholder:
                frame_paras(sh.text_frame, sh.width / EMU, f"{sno}쪽")
    return msgs


def check_align(prs) -> list[str]:
    """도형(테두리 박스)·도표(표)의 왼쪽 시작선과 오른쪽 종료선이 일직선인지 본다.
    본문의 박스·표 중 가장 왼쪽 시작선 L0와 가장 오른쪽 종료선 R0를 기준으로,
    혼자 한 줄을 차지하는 도형·도표는 L0와 R0에 모두 닿아야 하고,
    좌우로 나란히 놓인 것은 왼쪽 것은 L0에, 오른쪽 것은 R0에 닿아야 한다(허용 0.06in)."""
    from line_style import P, _is_textbox, _visible, _xywh, _inside
    msgs = []
    tol = 0.06
    for sno, slide in enumerate(prs.slides, 1):
        tree = slide.shapes._spTree
        cand = []
        for e in tree:
            if e.tag == f"{P}graphicFrame" and e.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}tbl") is not None:
                off, ext = e.find(f"{P}xfrm/{{http://schemas.openxmlformats.org/drawingml/2006/main}}off"), e.find(f"{P}xfrm/{{http://schemas.openxmlformats.org/drawingml/2006/main}}ext")
                if off is None or ext is None:
                    continue
                gw = sum(int(c.get("w")) for c in e.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}gridCol")) or int(ext.get("cx"))
                r = (int(off.get("x")), int(off.get("y")), int(off.get("x")) + gw, int(off.get("y")) + int(ext.get("cy")))
            elif e.tag == f"{P}sp" and not _is_textbox(e):
                spPr = e.find(f"{P}spPr")
                g = e.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}prstGeom")
                if spPr is None or not _visible(spPr, "ln") or (g is not None and g.get("prst") in ("ellipse", "flowChartConnector")):
                    continue
                r = _xywh(e)
            else:
                continue
            if r and r[1] / EMU > 0.8 and (r[2] - r[0]) / EMU > 1.5:
                cand.append(r)
        cand = [r for r in cand if not any(o is not r and _inside(r, o) for o in cand)]
        if len(cand) < 2:
            continue
        L0 = min(r[0] for r in cand) / EMU
        R0 = max(r[2] for r in cand) / EMU
        for r in cand:
            x0, x1 = r[0] / EMU, r[2] / EMU
            beside = [o for o in cand if o is not r and min(o[3], r[3]) - max(o[1], r[1]) > 0.1 * EMU]
            if not beside:
                bad = abs(x0 - L0) > tol or abs(x1 - R0) > tol
            elif all(o[0] >= r[2] - tol * EMU for o in beside):      # 왼쪽 것
                bad = abs(x0 - L0) > tol
            elif all(o[2] <= r[0] + tol * EMU for o in beside):      # 오른쪽 것
                bad = abs(x1 - R0) > tol
            else:
                bad = False
            if bad:
                msgs.append(f"{sno}쪽: 도형·도표 시작·종료선 불일치 (y {r[1] / EMU:.2f}in: {x0:.2f}~{x1:.2f}in, 기준 {L0:.2f}~{R0:.2f}in) — 박스·표의 왼쪽·오른쪽 선을 일직선으로")
    return msgs


def check_headline(prs) -> list[str]:
    """맨 윗줄 헤드라인(기호 없는 첫 줄)은 가운데 정렬, 헤드라인과 본문(첫 ❍ 묶음) 사이는 한 줄 공백."""
    from pptx.enum.text import PP_ALIGN
    msgs = []
    for sno, slide in enumerate(prs.slides, 1):
        items = []
        for sh in _flat(slide.shapes):
            if sh.is_placeholder or not sh.has_text_frame or sh.top is None or not sh.text_frame.text.strip():
                continue
            items.append((sh.top / EMU, sh))
        items.sort(key=lambda t: t[0])
        heads = [t for t in items if HEAD_RE.match(t[1].text_frame.text)]
        if not heads:
            continue
        first_head = heads[0]
        tops = [t for t in items if 0.75 < t[0] < first_head[0] and not BULLET_RE.match(t[1].text_frame.text[:1])
                and not re.match(r"^\s*(\d+\s*/\s*\d+|[ⅠⅡⅢⅣⅤ]\.)", t[1].text_frame.text)
                and sh_width(t[1]) > 5.0]
        if not tops:
            continue
        top, sh = tops[0]
        # 번호 소제목 바('1 ~~~': 같은 높이 왼쪽에 숫자 칸)는 헤드라인이 아니다
        numbox = [o for _, o in items if o is not sh and re.fullmatch(r"\s*\d+\s*", o.text_frame.text)
                  and abs(o.top - sh.top) < 0.15 * EMU and o.left < sh.left]
        if numbox:
            continue
        al = sh.text_frame.paragraphs[0].alignment
        if al != PP_ALIGN.CENTER:
            msgs.append(f"{sno}쪽: 맨 윗줄 헤드라인이 가운데 정렬이 아님 — 기호 없는 헤드라인은 가운데 정렬: '{sh.text_frame.text[:20]}…'")
        size = next((r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size), 16)
        gap = first_head[0] - (sh.top + sh.height) / EMU
        if gap < size / 72 * 0.9:
            msgs.append(f"{sno}쪽: 헤드라인과 본문 사이 공백 {gap:.2f}in — 한 줄({size / 72:.2f}in 이상) 띄울 것")
    return msgs


def sh_width(sh) -> float:
    return (sh.width or 0) / EMU


def check_duplicates(prs) -> list[str]:
    """★ 중복 표기: 원형 라벨이 묶음 라벨을 되풀이하거나, 표제(【…】)의 낱말이 바로 아래 표 머리 행에 다 있는 경우."""
    from spec_lint import _tokens, _covered
    msgs = []
    key = lambda t: re.sub(r"[\s·ㆍ/,.()【】]", "", t)
    for sno, slide in enumerate(prs.slides, 1):
        shapes = [sh for sh in _flat(slide.shapes) if sh.top is not None and not sh.is_placeholder]
        heads = sorted([sh for sh in shapes if sh.has_text_frame and HEAD_RE.match(sh.text_frame.text)], key=lambda x: x.top)
        for i, h in enumerate(heads):
            bot = heads[i + 1].top if i + 1 < len(heads) else 10 ** 12
            m = re.match(r"^\s*[❍○■□◎]\s*([^:：]{1,14}?)\s*[:：](.*)$", h.text_frame.text)
            if not m:
                continue
            label, rest = key(m.group(1)), m.group(2)
            region = [sh for sh in shapes if h.top < sh.top < bot]
            for sh in region:
                if sh.has_text_frame and _is_oval(sh) and key(sh.text_frame.text) == label:
                    msgs.append(f"{sno}쪽: 중복 표기 — 원형 라벨 '{sh.text_frame.text.strip()}'이 묶음 라벨을 되풀이함")
            tables = [sh for sh in region if getattr(sh, "has_table", False) and sh.has_table]
            for sh in region:
                if not sh.has_text_frame:
                    continue
                for p in sh.text_frame.paragraphs:
                    t = p.text.strip()
                    if not (t.startswith("【") and t.endswith("】")):
                        continue
                    title = t.strip("【】 ")
                    if re.search(r"단위|기준|출처|\d", title):
                        continue
                    below = [tb for tb in tables if tb.top >= sh.top]
                    if len(below) != 1:
                        continue
                    hdr = " ".join(c.text for c in below[0].table.rows[0].cells)
                    toks = _tokens(title)
                    if toks and all(_covered(w, _tokens(hdr) | _tokens(rest), hdr + rest) for w in toks):
                        msgs.append(f"{sno}쪽: 중복 표기 — 표제 【{title}】는 표 머리 행·묶음 문장으로 충분함, 지울 것")
    return msgs


def check_fonts(prs) -> list[str]:
    """글자 크기 계층(font_rule): 정수 pt만, 맨 윗줄 헤드라인 18~20, ❍ 14~16, ▪·☞ 12~14, -·▷·*·※ 10~11,
    • 10~14, 표 10~12, 원형 라벨 10~12. 제목 바(맨 위 0.8in)와 자리표시자는 제외."""
    from font_rule import NAMES, LevelTracker, allowed
    msgs = []
    for sno, slide in enumerate(prs.slides, 1):
        top_head = _top_headline(slide)
        bad: dict = {}
        track = LevelTracker()
        for sh in sorted(_flat(slide.shapes), key=lambda x: ((x.top or 0), (x.left or 0))):
            if sh.is_placeholder or sh.top is None or sh.top / EMU < 0.8:
                continue
            frames = []
            if getattr(sh, "has_table", False) and sh.has_table:
                frames = [("table", c.text_frame) for r in sh.table.rows for c in r.cells]
            elif sh.has_text_frame:
                kind = "circle" if _is_oval(sh) else ("head" if sh is top_head else None)
                frames = [(kind, sh.text_frame)]
            for kind, tf in frames:
                for p in tf.paragraphs:
                    t = p.text.strip()
                    if not t:
                        continue
                    sizes = {r.font.size.pt for r in p.runs if r.font.size is not None}
                    frac = [x for x in sizes if abs(x - round(x)) > 1e-6]
                    if frac:
                        bad.setdefault(("frac", None), []).append(f"{frac[0]:g}pt '{t[:12]}'")
                    lv = kind or (track.resolve(t) if kind is None else None)
                    if not lv or not sizes:
                        continue
                    lo, hi = allowed(lv)
                    off = [x for x in sizes if not lo <= x <= hi]
                    if off:
                        bad.setdefault(("range", lv), []).append(f"{off[0]:g}pt '{t[:12]}'")
        for (what, lv), items in bad.items():
            ex = ", ".join(items[:3]) + (f" 외 {len(items) - 3}곳" if len(items) > 3 else "")
            if what == "frac":
                msgs.append(f"{sno}쪽: 소수점 글자 크기 {len(items)}곳 — 정수 pt만 사용: {ex}")
            else:
                lo, hi = allowed(lv)
                name = NAMES.get(lv, "• 줄")
                msgs.append(f"{sno}쪽: 글자 크기 계층 위반 — {name}는 {lo}~{hi}pt: {ex}")
    return msgs


SECTION_MAX_CHARS = 12   # 섹션 이름표로 볼 짧은 글(기호 없음)


def check_notice_levels(prs) -> list[str]:
    """안내문(● 항목은 있고 ❍ 묶음은 없는 장): 채운 도형 안의 짧은 섹션 이름표(예: '평일 수업')는
    ● 항목보다 커야 한다(font_rule.NOTICE_SIZES: 이름표 16 > ● 14). 같거나 작으면 위아래 구분이 안 된다."""
    msgs = []
    for sno, slide in enumerate(prs.slides, 1):
        shapes = [sh for sh in _flat(slide.shapes) if not sh.is_placeholder and sh.top is not None]
        item_sizes, has_bundle = [], False
        for sh in shapes:
            if not sh.has_text_frame:
                continue
            for p in sh.text_frame.paragraphs:
                t = p.text.strip()
                if t.startswith("●"):
                    item_sizes += [r.font.size.pt for r in p.runs if r.font.size is not None]
                elif t[:1] in "❍○":
                    has_bundle = True
        if not item_sizes or has_bundle:
            continue
        item = max(item_sizes)
        bad = []
        for sh in shapes:
            if not sh.has_text_frame or sh.shape_type != 1 or _is_oval(sh) or sh.top / EMU < 0.8:
                continue  # 자동 도형(채운 사각형·둥근 사각형)만 — 텍스트 상자·표·원 제외
            paras = _paras(sh)
            if len(paras) != 1 or len(paras[0]) > SECTION_MAX_CHARS or BULLET_RE.match(paras[0][:1]):
                continue
            try:
                filled = sh.fill.type == 1
            except Exception:
                filled = False
            if not filled:
                continue
            sizes = [r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size is not None]
            if sizes and max(sizes) <= item:
                bad.append(f"'{paras[0]}' {max(sizes):g}pt")
        if bad:
            msgs.append(f"{sno}쪽: 글자 크기 계층 위반 — 섹션 이름표는 ● 항목({item:g}pt)보다 커야 함"
                        f"(이름표 16·● 14): " + ", ".join(bad[:3]))
    return msgs


def _top_headline(slide):
    """맨 윗줄 헤드라인(첫 ❍ 묶음 위, 기호 없는 넓은 글)."""
    items = sorted([sh for sh in _flat(slide.shapes) if not sh.is_placeholder and sh.has_text_frame
                    and sh.top is not None and sh.text_frame.text.strip()], key=lambda x: x.top)
    heads = [sh for sh in items if HEAD_RE.match(sh.text_frame.text)]
    if not heads:
        return None
    for sh in items:
        if sh.top >= heads[0].top:
            break
        t = sh.text_frame.text
        if sh.top / EMU > 0.75 and not BULLET_RE.match(t[:1]) and (sh.width or 0) / EMU > 5.0 \
                and not re.match(r"^\s*(\d+\s*/\s*\d+|[ⅠⅡⅢⅣⅤ]\.)", t):
            numbox = [o for o in items if o is not sh and re.fullmatch(r"\s*\d+\s*", o.text_frame.text)
                      and abs(o.top - sh.top) < 0.15 * EMU and o.left < sh.left]
            return None if numbox else sh
    return None


def check_shapes(prs) -> list[str]:
    """도형 안 별도 텍스트 상자, 선이 채우기에 가려진 도형을 찾는다(상자 폭은 check_align: 표와 같은 시작·종료선)."""
    from line_style import A, P, _is_container, _is_textbox, _inside, _text, _visible, _xywh
    msgs = []
    for sno, slide in enumerate(prs.slides, 1):
        tree = slide.shapes._spTree
        els = [e for e in tree if e.tag in (f"{P}sp", f"{P}graphicFrame", f"{P}cxnSp")]
        frames = []
        for i, e in enumerate(els):
            if e.tag != f"{P}sp" or _is_textbox(e):
                continue
            spPr = e.find(f"{P}spPr")
            if spPr is None or not (_visible(spPr, "ln") or _visible(spPr, "fill")):
                continue
            r = _xywh(e)
            if r:
                frames.append((i, e, r))
        for i, e, r in frames:
            inner = [x for x in els if x is not e and x.tag == f"{P}sp" and _is_textbox(x) and _text(x)
                     and _xywh(x) and _inside(_xywh(x), r)]
            if inner:
                msgs.append(f"{sno}쪽: 도형 안에 별도 텍스트 상자 {len(inner)}개 — 도형 자체에 글을 넣을 것(finalize 처리로 합쳐지지 않는 배치)")
            spPr = e.find(f"{P}spPr")
            if _visible(spPr, "ln") and not _visible(spPr, "fill"):
                later_fill = [x for x in els[i + 1:] if x.tag == f"{P}sp" and x.find(f"{P}spPr") is not None
                              and _visible(x.find(f"{P}spPr"), "fill") and _xywh(x)
                              and _xywh(x)[1] <= r[1] + 9144 and _xywh(x)[3] >= r[1] and _xywh(x)[0] < r[2] and _xywh(x)[2] > r[0]]
                if later_fill:
                    msgs.append(f"{sno}쪽: 테두리 위에 채운 도형이 겹쳐 선이 가려짐 — 도형 선을 맨 위로")
    return msgs


# ── 묶고–풀기·좌우 패턴 (렌더러를 거치지 않은 장표도 잡는다) ─────────────────
HEAD_RE = re.compile(r"^\s*[❍○■□◎]\s*\S")
BULLET_RE = re.compile(r"^[\s•▪·\-–*❍○■□◎ㆍ]+")


def _paras(sh):
    if not sh.has_text_frame:
        return []
    return [p.text.strip() for p in sh.text_frame.paragraphs if p.text.strip()]


def _is_oval(sh) -> bool:
    g = sh._element.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}prstGeom")
    return g is not None and g.get("prst") in ("ellipse", "flowChartConnector")


def _side_features(side):
    """한 단의 패턴: (제목 유무, 원형 라벨 유무, 표 유무, 그림 유무) + 키워드 후보(제목·라벨·원형 글)."""
    side = sorted(side, key=lambda t: (t[1], t[0]))
    title, circle, table, pic = "", [], False, False
    labels = []
    for n, (x, y, r, b, sh) in enumerate(side):
        if getattr(sh, "has_table", False) and sh.has_table:
            table = True
            continue
        if sh.shape_type in (13,) or getattr(sh, "has_chart", False) and sh.has_chart:
            pic = True
            continue
        ps = _paras(sh)
        if not ps:
            continue
        if _is_oval(sh):
            circle.append(" ".join(ps))
            continue
        first = ps[0]
        filled_title = (_has_line_or_fill(sh) and sh.shape_type != 17 and len(ps) == 1
                        and not BULLET_RE.match(first) and ":" not in first and len(first) <= 30)
        if n == 0 and (first.startswith("【") or filled_title):
            title = first.strip("【】 ")
            ps = ps[1:]
        elif first.startswith("【") and not title:
            title = first.strip("【】 ")
            ps = ps[1:]
        for t in ps:
            m = re.match(r"^([^:：]{1,14}?)\s*[:：]", BULLET_RE.sub("", t))
            if m:
                labels.append(m.group(1))
    return (bool(title), bool(circle), table, pic), title, labels + circle


def _split_sides(items):
    """글·표·그림이 있는 도형들을 왼쪽/오른쪽 두 단으로 나눌 수 있으면 나눈다."""
    if len(items) < 2:
        return None
    for cut in sorted({it[0] for it in items})[1:]:
        L = [it for it in items if it[2] <= cut + 0.05]
        R = [it for it in items if it[0] >= cut - 0.05]
        if not L or not R or len(L) + len(R) != len(items):
            continue
        ly0, ly1 = min(i[1] for i in L), max(i[3] for i in L)
        ry0, ry1 = min(i[1] for i in R), max(i[3] for i in R)
        overlap = min(ly1, ry1) - max(ly0, ry0)
        if overlap > 0.3 * min(ly1 - ly0, ry1 - ry0):
            return L, R
    return None


def check_layout(prs) -> list[str]:
    """❍ 묶음마다 그 아래 좌우 두 단을 찾아 ① 좌우 패턴이 같은지 ② 각 단의 제목·라벨이 묶음 문장 키워드인지 본다.
    spec_lint.py와 같은 기준이지만, 완성 PPTX에서 바로 재므로 PPT Master·직접 만든 장표도 잡힌다."""
    from spec_lint import _covered, _tokens
    msgs = []
    for sno, slide in enumerate(prs.slides, 1):
        shapes = []
        for sh in _flat(slide.shapes):
            if sh.is_placeholder or sh.width is None or sh.left is None:
                continue
            x, y = sh.left / EMU, sh.top / EMU
            shapes.append((x, y, x + sh.width / EMU, y + sh.height / EMU, sh))
        heads = sorted([t for t in shapes if t[4].has_text_frame and HEAD_RE.match(t[4].text_frame.text)], key=lambda t: t[1])
        for k, h in enumerate(heads):
            top, bot = h[3] - 0.02, (heads[k + 1][1] if k + 1 < len(heads) else 99)
            region = [t for t in shapes if t is not h and t[1] >= top and t[3] <= bot + 0.05
                      and t not in heads
                      and ((t[4].has_text_frame and t[4].text_frame.text.strip())
                           or (getattr(t[4], "has_table", False) and t[4].has_table) or t[4].shape_type == 13)]
            sides = _split_sides(region)
            if not sides:
                continue
            head_raw = re.sub(r"^\s*[❍○■□◎]\s*", "", h[4].text_frame.text)
            head = _tokens(head_raw)
            pats = []
            for name, side in zip(("왼쪽", "오른쪽"), sides):
                pat, title, labels = _side_features(side)
                pats.append(pat)
                keys = _tokens(title) | set().union(*[_tokens(l) for l in labels]) if (title or labels) else set()
                if keys and head:
                    hit = [w for w in keys if _covered(w, head, head_raw)]
                    if len(hit) * 2 < len(keys):
                        miss = ", ".join(sorted(w for w in keys if w not in hit)[:4])
                        what = f"【{title}】" if title else "단"
                        msgs.append(f"{sno}쪽 '{head_raw[:20]}…' {name} {what}: 키워드({miss})가 묶음 문장에 없음 → "
                                    f"묶고–풀기 위반. 이 단을 별도 ❍ 묶음으로 분리하거나 묶음 문장을 고칠 것")
            if pats[0] != pats[1]:
                nm = ("제목(【】·음영 바)", "원형 라벨", "표", "그림·차트")
                diff = [nm[i] for i in range(4) if pats[0][i] != pats[1][i]]
                msgs.append(f"{sno}쪽 '{head_raw[:20]}…' 좌우 패턴이 다름({', '.join(diff)}이 한쪽에만) → "
                            f"좌우는 똑같은 패턴·같은 크기만. 위아래로 나누거나 같은 패턴으로")
    return msgs


def main():
    ap = argparse.ArgumentParser(description="완성 PPTX에 회사 양식 공통 규칙(표 정렬·머리 행 색·선 규격)을 적용·점검")
    ap.add_argument("pptx", type=Path)
    ap.add_argument("-o", "--out", type=Path)
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args()
    prs = Presentation(str(a.pptx))
    if a.check:
        msgs = check(prs)
        margins = check_margins(prs)
        orphans = check_orphans(prs)
        shapes_msgs = check_shapes(prs)
        layout = check_layout(prs) + check_duplicates(prs)
        shapes_msgs += check_align(prs) + check_headline(prs)
        fonts = check_fonts(prs) + check_notice_levels(prs)
        if fonts:
            layout += fonts
        if layout:
            print(f"★ 전달 금지 — 묶고–풀기·좌우 패턴·중복 표기·글자 크기 계층 위반 {len(layout)}곳 (문안을 고쳐 다시 렌더링)")
            print("\n".join("  - " + m for m in layout))
        if msgs:
            print(f"표·선 규칙 위반 {len(msgs)}곳 (python finalize_pptx.py 로 고칠 수 있음)")
            print("\n".join("  - " + m for m in msgs[:40]))
        if margins:
            print(f"여백 균형 위반 {len(margins)}곳 (문안·배치를 고쳐 다시 렌더링)")
            print("\n".join("  - " + m for m in margins))
        if orphans:
            print(f"1~2단어 줄바꿈 {len(orphans)}곳 (문장을 줄여 1줄로 — 글자 크기를 줄이지 말 것)")
            print("\n".join("  - " + m for m in orphans[:40]))
        if shapes_msgs:
            print(f"도형 규칙 위반 {len(shapes_msgs)}곳")
            print("\n".join("  - " + m for m in shapes_msgs[:40]))
        if msgs or margins or orphans or shapes_msgs or layout:
            sys.exit(1)
        print(f"점검 통과: 묶고–풀기·좌우 패턴, 표·선 규칙(칸마다 선 명시 — 바깥 1pt·안쪽 0.25pt #{LINE_HEX}, 머리 행 #{HEAD_FILL}, 글 왼쪽·숫자 오른쪽), 상하좌우 여백 균형, 1~2단어 줄바꿈 없음, 도형 안 글·도형 선, 도형·도표 시작·종료선 일직선, 중복 표기 없음, 헤드라인 가운데·한 줄 공백, 글자 크기 계층(정수 pt, 헤드라인 18~20·❍ 14~16·2단계 12~14·3단계 10~11, 안내문 섹션 이름표 > ● 항목)")
        return
    unify_lines(prs)
    out = a.out or a.pptx
    prs.save(str(out))
    left = check(Presentation(str(out)))
    print(f"최종 처리 완료: {out}" + (f"  (남은 위반 {len(left)}곳)" if left else "  (위반 0)"))
    layout = check_layout(Presentation(str(out))) + check_duplicates(Presentation(str(out))) + check_fonts(Presentation(str(out))) \
        + check_notice_levels(Presentation(str(out)))
    if layout:   # 자동으로 고칠 수 없는 위반: 전달을 막는다
        print(f"★ 전달 금지 — 묶고–풀기·좌우 패턴·중복 표기 위반 {len(layout)}곳 (문안을 고쳐 다시 렌더링)")
        print("\n".join("  - " + m for m in layout))
        sys.exit(1)


if __name__ == "__main__":
    main()
