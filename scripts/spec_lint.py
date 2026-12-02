#!/usr/bin/env python3
"""
koreport-skill — 문안(report_spec.md / onepage_spec.md / notice_spec.md) '엉망 장표' 점검기.

렌더러가 아무리 견본대로 그려도, 문안에 아래 같은 흠이 있으면 장표가 엉망이 된다.
렌더링 전에 반드시 돌리고, 경고가 0개가 될 때까지 문안을 고친다.

  1. 말줄임으로 자른 문구     라벨·표 칸·불릿 끝의 '…', '...'
  2. 작성 메모가 본문에 남음   '이번 확정에는', '이 영역이 없', '해당 없음', 'TBD', '확인 필요' 등
  3. 같은 수치를 3번 이상 반복 같은 값(3.31, 243명 등)을 장 곳곳에 되풀이
  4. 핵심 결과를 각주로 숨김   '* … 입니다.'처럼 수치가 든 완결 문장을 각주(*)·※에 씀
  5. 헤드라인·☞·따옴표 중복    같은 문장을 묶음 문장, ☞, 하단 따옴표에 되풀이
  6. 빈 표 칸                  표 본문에 빈 칸
  9. 좌우 단 모양 불일치      표 옆에 원형 라벨·문장 등 다른 모양, '||60' 같은 비율 지정
  8. 하단 따옴표 문장        장 맨 아래 "…" 문장(결론처럼 보여 쓰지 않음)
  7. 원형 라벨·라벨 바 남발    의미 없는 1~2글자 원형 라벨, 라벨이 장마다 4개 초과

사용법:
    python spec_lint.py <spec.md>        # 경고 출력, 경고가 있으면 종료 코드 1
다른 스크립트에서는 lint_text(text) -> list[str] 을 쓴다.
"""

from __future__ import annotations

import re
import sys
from collections import Counter
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

META = re.compile(
    r"(이번\s*확정|확정(본)?에는|이\s*영역이\s*없|영역\s*없음|해당\s*없음|내용\s*없음|"
    r"\bTBD\b|\bXX\b|○○|확인\s*필요|작성\s*필요|추후\s*기재|원문에|원본에\s*(없|있)|"
    r"\(예시\)|예시\s*문구|여기에|placeholder)",
    re.I,
)
ELLIPSIS = re.compile(r"(…|\.\.\.|‥)")
NUM = re.compile(r"(?<![\d.])(\d{1,3}(?:,\d{3})+|\d+\.\d+|\d{2,})(\s*(?:%p?|점|명|건|개|시간|hr|일|회|억|만|원|배))?")
FOOT = re.compile(r"^(\*{1,3}|※)\s*")


def _plain(t: str) -> str:
    return re.sub(r"\*\*|__|\(\(|\)\)|【|】", "", t).strip()


def _norm(t: str) -> str:
    t = _plain(t)
    t = re.sub(r"^[❍■○□◎▪•\-–☞※▷*\s]+", "", t)
    return re.sub(r"[\s.\"“”'’]", "", t)


def lint_text(text: str) -> list[str]:
    blank = lambda m: "\n" * m.group(0).count("\n")  # 줄 번호 유지
    body = re.sub(r"<!--.*?-->", blank, text, flags=re.S)
    body = re.sub(r"^---\s*\n.*?\n---\s*\n", blank, body, flags=re.S)
    msgs: list[str] = []
    nums: Counter = Counter()
    claims: dict[str, int] = {}
    labels = 0
    tbl: list[list[str]] = []

    def flush_table(ln_no):
        if tbl:
            rows = [r for r in tbl if not all(re.fullmatch(r":?-{2,}:?", c) for c in r if c)]
            for r in rows[1:]:
                if any(not c.strip() for c in r):
                    msgs.append(f"줄 {ln_no}: 표에 빈 칸 — 값을 채우거나 열·행을 없앨 것: | {' | '.join(r)} |")
                    break
        tbl.clear()

    lines = body.splitlines()
    for n, raw in enumerate(lines, 1):
        s = raw.strip()
        if s.startswith("|") and s != "||" and not re.fullmatch(r"\|\|\s*\d+", s):
            tbl.append([c.strip() for c in s.strip("|").split("|")])
        else:
            flush_table(n - 1)
        if not s or s.startswith(("#", "NOTE:")) or s == "||":
            continue
        p = _plain(s)
        if ELLIPSIS.search(p):
            msgs.append(f"줄 {n}: 말줄임(…)으로 자른 문구 — 원문을 다 쓰거나 짧은 말로 바꿀 것: {p[:40]}")
        if s[:1] in "\"“" and s[-1:] in "\"”" and len(s) > 2:
            msgs.append(f"줄 {n}: 장 맨 아래 따옴표 문장은 쓰지 않음(결론처럼 보임, 렌더러도 그리지 않음) — 필요한 결론은 ☞ 한 줄로: {p[:40]}")
        if META.search(p):
            msgs.append(f"줄 {n}: 작성 메모·미확정 표시가 본문에 남음 — 지우거나 원문 내용으로 채울 것: {p[:40]}")
        if FOOT.match(s) and re.search(r"\d", p) and re.search(r"(니다|이다|했다|였다|었다)\.?$", p):
            msgs.append(f"줄 {n}: 수치가 든 결론 문장을 각주(*·※)로 씀 — 묶음 문장(❍·▪)으로 올리거나 지울 것: {p[:40]}")
        m = re.fullmatch(r"\(\((.+?)(?:\|\w+)?\)\)", s)
        if m:
            labels += 1
            if len(re.sub(r"[/\s]", "", m.group(1))) <= 2:
                msgs.append(f"줄 {n}: 의미가 약한 원형 라벨 '{m.group(1)}' — 내용을 대표하는 말(예: 설문/결과)로 쓰거나 빼기")
        if s.startswith("【"):
            labels += 1
        if s.startswith("[새쪽]") or s.startswith("## "):
            labels = 0
        if labels > 4:
            msgs.append(f"줄 {n}: 한 장에 라벨·원형 라벨이 4개를 넘음 — 같은 성격끼리 묶을 것")
            labels = -99
        if not s.startswith("|"):  # 표의 값은 원천이므로 세지 않고, 한 줄 안의 반복은 한 번으로
            seen = set()
            for v, u in NUM.findall(p):
                if re.fullmatch(r"(19|20)\d\d", v) or (re.fullmatch(r"\d{2}", v) and not u):
                    continue
                seen.add(v + (u or "").strip())
            nums.update(seen)
        if s.startswith(("❍", "■", "○", "□", "▪", "☞", "HL:")) or (s[:1] in "\"“" and len(s) > 2):
            key = _norm(s.replace("HL:", "").split(":", 1)[-1] if s.startswith(("❍", "■", "○", "□", "▪")) else s.replace("HL:", ""))
            if len(key) >= 8:
                if key in claims:
                    msgs.append(f"줄 {n}: 줄 {claims[key]}와 같은 문장 반복(묶음·☞·따옴표 중복) — 한 곳에만 쓸 것: {p[:40]}")
                else:
                    claims[key] = n
    flush_table(len(lines))
    for k, c in nums.items():
        if c >= 3:
            msgs.append(f"[전체] 수치 '{k}'를 본문에서 {c}번 반복 — 표나 한 문장에만 두고 나머지는 해석으로 바꿀 것")
    return msgs + lint_side_by_side(body)


def lint_side_by_side(text: str) -> list[str]:
    """'||' 좌우 단 규칙: 표 옆에는 표만, 원형 라벨·문장 옆에는 같은 모양만, 폭은 같게(50:50)."""
    msgs, cols, start = [], None, 0

    def kind(lines):
        if any(l.startswith("|") for l in lines):
            return "표"
        if any(l.startswith("((") for l in lines):
            return "원형 라벨+문장"
        return "문장"

    def close(n):
        if cols and len(cols) > 1:
            ks = [kind(c) for c in cols if c]
            if len(set(ks)) > 1:
                msgs.append(f"줄 {start}: 좌우 단 모양이 다름({' / '.join(ks)}) — 도표·도형 옆에는 같은 패턴·같은 크기만. 위아래로 나누거나 같은 모양으로")

    for n, raw in enumerate(text.splitlines(), 1):
        t = raw.strip()
        if t.startswith(("❍", "■", "○", "□", "## ", "### ", "[새쪽]", "▣")):
            close(n); cols, start = [[]], n
            continue
        if cols is None:
            continue
        m = re.fullmatch(r"\|\|\s*(\d+)?", t)
        if m:
            if m.group(1):
                msgs.append(f"줄 {n}: '||{m.group(1)}' 비율 지정 — 나란히 두는 도표·도형은 같은 크기(50:50)로")
            cols.append([]); continue
        if t and not t.startswith(("☞", "*", "※", "\"", "“")):
            cols[-1].append(t)
    close(0)
    return msgs


def main():
    if len(sys.argv) < 2:
        sys.exit("사용법: python spec_lint.py <spec.md>")
    msgs = lint_text(Path(sys.argv[1]).read_text(encoding="utf-8-sig"))
    if msgs:
        print(f"문안 점검: 고칠 곳 {len(msgs)}개")
        print("\n".join("  - " + m for m in msgs))
        sys.exit(1)
    print("문안 점검 통과: 말줄임·작성 메모·수치 반복·중복 문장 없음")


if __name__ == "__main__":
    main()
