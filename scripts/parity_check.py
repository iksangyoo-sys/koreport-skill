#!/usr/bin/env python3
"""
원본 ↔ 교정본 수치 대조기 (교정의 '수치 대조'를 기계로 확인).

교정은 구조와 문장을 고치지만 원본의 사실·수치는 바꾸지 않는다. 이 점검기는 두 가지를 잡는다.

  BLOCK  교정본에 원본에 없는 수치가 있다 → 지어낸 수치이거나 잘못 옮긴 수치.
         합계·구성비처럼 원본 수치로 계산한 값이면 '고친 곳' 표 그 행에 '계산'과 식을 적는다.
  FIX    원본 수치가 교정본에서 사라졌는데 '뺀 것' 표에도 없다 → 말없이 빠진 사실.

입력
  원본    .pptx(장마다 도형·그룹·표 글, 노트 제외)·.docx(문단·표) 또는 .md/.txt (.hwp는 DOCX로 저장해서)
  교정본  .md/.txt — revise 산출 형식 그대로. '## 뺀 것', '## 고친 곳', '## 확인 필요',
          '## 구조 변경', '## 진단', '[총평]', '[확인 요청]' 같은 제목 아래 내용은 교정본 본문으로 세지 않는다.
          `00`·`000원` 같은 빈 수치 자리표시는 세지 않는다. 교정본이 .pptx·.docx면 전체를 본문으로 본다(이때 '뺀 것' 표는 --dropped 로 준다).

수치 규칙
  - 소수, 두 자리 이상 수, 단위가 붙은 한 자리 수(3명·5건·2배·7%)를 센다.
  - 천 단위 쉼표를 지운다(1,250 = 1250). 줄 맨 앞 목차 번호(1. ① Ⅱ.)는 세지 않는다.
  - %와 %p는 다른 값으로 본다(12% ≠ 12%p).

종료 코드 — 점검이 돌지 않았는데 통과로 보고하지 않는다.
  0  통과(BLOCK·FIX 0개)
  1  BLOCK 또는 FIX 있음
  2  점검 불가(파일 없음·읽기 실패·HWP·패키지 없음·교정본 본문 없음) — 통과가 아니다

사용법
  python parity_check.py 원본.pptx 교정본.md
  python parity_check.py 원본.md 교정본.pptx --dropped 뺀것.md
  python parity_check.py 원본.pptx 교정본.md --allow 12.5,30%   # 계산값을 직접 허용
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

UNIT = r"(?:%p|%|점|명|건|개|회|차|배|억|만|천|원|일|주|개월|월|년|시간|hr|분|초|t|톤|kg|g|mm|cm|m|km|ppm|℃)"
NUM = re.compile(
    r"(?<![A-Za-z0-9.])(\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+\.\d+|\d{2,}|\d)(?![\d.,]\d)(\s*" + UNIT + r")?"
)
LEAD_NO = re.compile(r"^\s*(?:\d{1,2}[.)]\s|[①-⑳]|[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+\.)")
SECTION = re.compile(r"^\s{0,3}(?:#{1,6}\s*(.+?)|\[([^\]]{1,20})\][^|]*?)\s*$")
SKIP_SECTIONS = ("뺀 것", "뺀것", "고친 곳", "고친곳", "확인 필요", "확인 요청", "구조 변경", "진단", "총평",
                 "대비표", "덩어리", "헤드라인 후보", "점수", "평가")


class CheckError(Exception):
    pass


def numbers(text: str) -> dict[str, str]:
    """수치 키 → 처음 나온 줄(문맥)."""
    found: dict[str, str] = {}
    for line in text.splitlines():
        body = LEAD_NO.sub("", line, count=1)
        for m in NUM.finditer(body):
            raw, unit = m.group(1), (m.group(2) or "").strip()
            if len(raw) == 1 and not unit:
                continue
            if set(raw.replace(",", "").replace(".", "")) == {"0"}:
                continue  # 00·000원 같은 빈 수치 자리표시
            val = raw.replace(",", "")
            key = val + ("%p" if unit == "%p" else "%" if unit == "%" else "")
            found.setdefault(key, line.strip()[:80])
    return found


def read_pptx(path: Path) -> str:
    try:
        from pptx import Presentation
    except ImportError as e:  # 점검 불가를 통과로 처리하지 않는다
        raise CheckError("python-pptx가 없어 PPTX를 읽지 못함 (pip install python-pptx)") from e
    out: list[str] = []

    def walk(shapes):
        for sh in shapes:
            if sh.shape_type == 6 and hasattr(sh, "shapes"):  # 그룹
                walk(sh.shapes)
            if getattr(sh, "has_table", False) and sh.has_table:
                for row in sh.table.rows:
                    out.append(" | ".join(c.text for c in row.cells))
            elif getattr(sh, "has_text_frame", False) and sh.has_text_frame:
                out.extend(p.text for p in sh.text_frame.paragraphs if p.text.strip())

    try:
        for slide in Presentation(str(path)).slides:
            walk(slide.shapes)
    except Exception as e:
        raise CheckError(f"PPTX를 읽지 못함: {path.name} ({e})") from e
    return "\n".join(out)


def read_docx(path: Path) -> str:
    try:
        from docx import Document
    except ImportError as e:
        raise CheckError("python-docx가 없어 DOCX를 읽지 못함 (pip install python-docx)") from e
    try:
        doc = Document(str(path))
    except Exception as e:
        raise CheckError(f"DOCX를 읽지 못함: {path.name} ({e})") from e
    out = [p.text for p in doc.paragraphs if p.text.strip()]
    for t in doc.tables:
        out.extend(" | ".join(c.text for c in row.cells) for row in t.rows)
    return "\n".join(out)


def read_any(path: Path) -> str:
    if not path.is_file():
        raise CheckError(f"파일 없음: {path}")
    suf = path.suffix.lower()
    if suf in (".hwp", ".hwpx"):
        raise CheckError("HWP는 직접 읽지 못함 — 한글에서 DOCX나 TXT로 저장해 다시 줄 것")
    if suf == ".pptx":
        return read_pptx(path)
    if suf == ".docx":
        return read_docx(path)
    try:
        return path.read_text(encoding="utf-8")
    except UnicodeDecodeError:
        return path.read_text(encoding="cp949")


def split_revised(text: str) -> tuple[str, str, str]:
    """교정본 → (본문, 뺀 것 표, 고친 곳 표)."""
    body, dropped, fixed = [], [], []
    cur = body
    for line in text.splitlines():
        m = SECTION.match(line)
        if m:
            title = m.group(1) or m.group(2) or ""
            if m.group(2) and not any(k in m.group(0) for k in SKIP_SECTIONS + ("수정본", "교정본")):
                cur.append(line)  # 본문 속 [라벨] 줄은 제목으로 보지 않는다
                continue
            if any(k in title for k in ("뺀 것", "뺀것")):
                cur = dropped
            elif any(k in title for k in ("고친 곳", "고친곳")):
                cur = fixed
            elif any(k in title for k in SKIP_SECTIONS):
                cur = []  # 버림
            else:
                cur = body
            continue
        cur.append(line)
    return "\n".join(body), "\n".join(dropped), "\n".join(fixed)


def run(orig_path: Path, rev_path: Path, dropped_path: Path | None, allow: set[str]) -> int:
    orig = numbers(read_any(orig_path))
    rev_text = read_any(rev_path)
    if rev_path.suffix.lower() in (".pptx", ".docx"):
        body, dropped, fixed = rev_text, "", ""
    else:
        body, dropped, fixed = split_revised(rev_text)
    if dropped_path:
        dropped += "\n" + read_any(dropped_path)
    if not body.strip():
        raise CheckError("교정본 본문이 비어 있음 — 제목 구분을 확인할 것")
    if not orig:
        print("참고: 원본에서 수치를 찾지 못함 — 원본이 그림으로 된 장이면 글을 뽑아 .md로 다시 줄 것")

    rev = numbers(body)
    dropped_nums = set(numbers(dropped))
    derived = {k for line in fixed.splitlines() if "계산" in line for k in numbers(line)}

    block = [(k, c) for k, c in rev.items() if k not in orig and k not in derived and k not in allow]
    fix = [(k, c) for k, c in orig.items() if k not in rev and k not in dropped_nums]

    print(f"원본 수치 {len(orig)}개 · 교정본 본문 수치 {len(rev)}개 · 뺀 것 표 수치 {len(dropped_nums)}개")
    for k, c in block:
        print(f"BLOCK  원본에 없는 수치 {k} — 지어냈거나 잘못 옮김? 계산값이면 '고친 곳' 표에 '계산'과 식: {c}")
    for k, c in fix:
        print(f"FIX    원본 수치 {k}가 교정본에서 빠졌는데 '뺀 것' 표에 없음: {c}")
    if block or fix:
        print(f"점검 실패: BLOCK {len(block)}개, FIX {len(fix)}개 — 고친 뒤 다시 돌린다")
        return 1
    print("수치 대조 통과")
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description="원본 ↔ 교정본 수치 대조")
    ap.add_argument("original", type=Path)
    ap.add_argument("revised", type=Path)
    ap.add_argument("--dropped", type=Path, help="'뺀 것' 표가 든 별도 파일")
    ap.add_argument("--allow", default="", help="허용할 계산값(쉼표 구분)")
    a = ap.parse_args()
    allow = {x.strip() for x in a.allow.split(",") if x.strip()}
    try:
        return run(a.original, a.revised, a.dropped, allow)
    except CheckError as e:
        print(f"점검 불가: {e} — 이 결과를 '통과'로 보고하지 않는다", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
