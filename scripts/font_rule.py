#!/usr/bin/env python3
"""
koreport-skill — 글자 크기 계층 규칙 (모든 렌더러·점검기가 같이 쓴다)

  계층                         크기(pt, 정수만)
  맨 윗줄 헤드라인(HEAD:)       18 ~ 20
  ❍ 묶음 문장(본문 헤드라인)    14 ~ 16   (● ■ 등 1단계 기호, 세로 양식 '1. 섹션 : 헤드라인' 포함)
  그 아래 계층(▪ ☞ ① ▶)        12 ~ 14   (❍·● 바로 아래 • - 포함)
  그 다음 계층(▷ * ※)           10 ~ 11   (▪·• 아래 - 포함, ▪ 아래 •는 양식에 따라 2·3단계)
  표 안 글                      10 ~ 12
  원형 라벨 글                  10 ~ 12

안내문·가정통신문(● 라벨 개조식)은 아래 단계로 쓴다. 위 단계는 아래 단계보다 반드시 크다
(특히 섹션 이름표가 ● 항목과 같은 크기면 위아래 구분이 안 되므로 위반).
  제목(띠·제목 바)              20
  맨 윗줄 요약 한 줄(HEAD)      18
  섹션 이름표(평일 수업 등)     16   ← ● 항목보다 1단계 위
  ● 항목                        14
  - 하위 줄·인사말·연락처       12
  ※ 참고 줄                     11
  표                            머리 행 12 / 본문 11
NOTICE_SIZES에 같은 값을 둔다. finalize_pptx.py --check가 섹션 이름표 ≤ ● 항목이면 막는다.

소수점 크기(12.5pt 등)는 절대 쓰지 않는다. 렌더러는 fs()로 정수 크기를 받고,
finalize_pptx.py가 남은 소수점 크기를 정수로 반올림한 뒤 --check로 계층 범위를 점검한다.
"""

from __future__ import annotations

RANGES = {
    "head": (18, 20),
    "l1": (14, 16),
    "l2": (12, 14),
    "l3": (10, 11),
    "table": (10, 12),
    "circle": (10, 12),
}

# 안내문(가정통신문) 단계별 크기(pt) — 렌더러·직접 그린 안내문이 함께 쓴다
NOTICE_SIZES = {
    "title": 20, "head": 18, "section": 16, "item": 14,
    "sub": 12, "greeting": 12, "contact": 12, "note": 11,
    "table_head": 12, "table_body": 11,
}

NAMES = {
    "head": "맨 윗줄 헤드라인",
    "l1": "❍ 묶음 문장(1단계)",
    "l2": "2단계(▪ • ☞)",
    "l3": "3단계(- ▷ * ※)",
    "table": "표 안 글",
    "circle": "원형 라벨",
}


def whole(size: float) -> int:
    """소수점 크기를 정수로(반올림). 12.5 → 13, 10.4 → 10."""
    return int(size + 0.5)


def fs(level: str, k: float = 1.0, base: float | None = None) -> int:
    """계층 level의 글자 크기: 기준 크기 × 배율 k를 정수로 반올림해 계층 범위 안에 묶는다."""
    lo, hi = RANGES[level]
    if base is None:
        base = (lo + hi) / 2
    return max(lo, min(hi, whole(base * k)))


# 문단 첫 글자(기호)로 계층을 가린다. '•'는 양식에 따라 2단계(가로 박스)·3단계(세로 ▪ 아래)라 두 범위를 허용한다.
L1_MARKS = "❍○■□◎●"
L2_MARKS = "▪☞▶①②③④⑤⑥⑦⑧⑨⑩❶❷❸❹❺❻❼❽❾❿"
L3_MARKS = "▷*※"
CTX_MARKS = "•-–"      # 위 줄에 따라 계층이 정해지는 기호(❍·● 아래면 2단계, ▪·• 아래면 3단계)


def level_of(text: str) -> str | None:
    t = text.lstrip()
    if not t:
        return None
    c = t[0]
    if c in L1_MARKS:
        return "l1"
    if c in L2_MARKS:
        return "l2"
    if c in CTX_MARKS:
        return "bullet" if c == "•" else "dash"   # 위 줄에 따라 결정(resolve)
    if c in L3_MARKS:
        return "l3"
    return None


class LevelTracker:
    """읽는 순서대로 문단을 넣으면 '•'·'-'의 계층을 위 줄로 정한다.
    ❍·●(1단계) 바로 아래 '•'·'-'는 2단계, ▪(2단계)나 '•' 아래 '-'는 3단계, ▪ 아래 '•'는 10~14pt."""

    def __init__(self):
        self.anchor = None        # 마지막 명시 기호 계층(l1/l2)
        self.bullet_since = False

    def resolve(self, text: str) -> str | None:
        lv = level_of(text)
        if lv in ("l1", "l2"):
            self.anchor, self.bullet_since = lv, False
            return lv
        if lv == "bullet":
            self.bullet_since = True
            # ❍·● 바로 아래면 2단계. ▪ 다음 '•'는 양식에 따라 형제(가로, 2단계)·자식(세로, 3단계)이라 10~14
            return "l2" if self.anchor == "l1" else "bullet"
        if lv == "dash":
            if self.anchor == "l1" and not self.bullet_since:
                return "l2"
            return "l3" if self.anchor else "bullet"
        return lv


def allowed(level: str) -> tuple[int, int]:
    if level in ("bullet", "dash"):
        return (10, 14)
    return RANGES[level]
