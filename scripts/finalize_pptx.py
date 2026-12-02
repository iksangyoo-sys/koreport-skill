#!/usr/bin/env python3
"""
koreport-skill — 완성 PPTX 최종 처리·점검 (모든 장표가 전달 전에 거치는 마지막 단계)

렌더러(spec_to_*.py)는 저장 직전에 자동으로 이 처리를 한다. 렌더러를 거치지 않은 PPTX
— PPT Master 결과, merge_slides.py 병합본, python-pptx로 직접 만든 표, 사용자가 준 기존 파일 —
는 반드시 이 스크립트를 실행한 뒤 전달한다.

처리(회사 양식 공통 규칙):
  - 표 머리 행 = 가운데, #E0E0E0 / 본문 = 모든 열의 글 왼쪽, 숫자 오른쪽 (예외 없음)
  - 모든 도표·도형 선 = #A6A6A6, 외곽 1pt, 내부 0.25pt

사용법:
    python finalize_pptx.py <in.pptx> [-o out.pptx]   # 처리해서 저장(기본: 덮어쓰기)
    python finalize_pptx.py <in.pptx> --check         # 위반만 보고(종료 코드 1)
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from line_style import HEAD_FILL, LINE_HEX, cell_align, unify_lines  # noqa: E402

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
        if msgs:
            print(f"표·선 규칙 위반 {len(msgs)}곳 (python finalize_pptx.py 로 고칠 수 있음)")
            print("\n".join("  - " + m for m in msgs[:40]))
            sys.exit(1)
        print(f"표·선 규칙 점검 통과 (선 #{LINE_HEX}, 머리 행 #{HEAD_FILL}, 글 왼쪽·숫자 오른쪽)")
        return
    unify_lines(prs)
    out = a.out or a.pptx
    prs.save(str(out))
    left = check(Presentation(str(out)))
    print(f"최종 처리 완료: {out}" + (f"  (남은 위반 {len(left)}곳)" if left else "  (위반 0)"))


if __name__ == "__main__":
    main()
