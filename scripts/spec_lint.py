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
  10. 묶고–풀기 위반           묶음 문장(헤드라인)에 없는 키워드의 덩어리(좌우 단·【제목】·라벨 줄)
  9. 좌우 단 모양 불일치      표 옆에 원형 라벨·문장 등 다른 모양, '||60' 같은 비율 지정
  8. 하단 따옴표 문장        장 맨 아래 "…" 문장(결론처럼 보여 쓰지 않음)
  7. 원형 라벨·라벨 바 남발    의미 없는 1~2글자 원형 라벨, 라벨이 장마다 4개 초과
  11. ★ 중복 표기 (렌더링 중단) 묶음 라벨('❍ 현실태 :')을 원형 라벨·▪/• 라벨로 되풀이,
                               표 머리 행·묶음 문장만으로 뜻이 통하는 【표제】, 헤드라인과 같은 묶음 문장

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
        if s.startswith(("❍", "■", "○", "□", "▪", "☞", "HL:", "HEAD:")) or (s[:1] in "\"“" and len(s) > 2):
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
    return msgs + lint_side_by_side(body) + lint_bundle(body) + lint_duplicates(body)


def _key(t: str) -> str:
    return re.sub(r"[\s·ㆍ/,.()\[\]【】]", "", _plain(t))


def lint_duplicates(text: str) -> list[str]:
    """★ 중복 표기 최소화: 한 번 쓴 말은 다시 쓰지 않는다(렌더링 중단 사유).
    ① 묶음 라벨('❍ 현실태 : …')을 그 묶음 안의 원형 라벨·▪/• 라벨로 되풀이
    ② 【표제】의 낱말이 바로 아래 표 머리 행과 묶음 문장에 이미 다 있음(좌우 단의 구분 제목은 제외)
    ③ 맨 윗줄 헤드라인(HEAD:)과 같은 묶음 문장"""
    msgs: list[str] = []
    lines = text.splitlines()
    head_label, head_raw, head_line, head_toks, sides = "", "", 0, set(), 0
    top = ""
    for n, raw in enumerate(lines, 1):
        t = raw.strip()
        if t.startswith(("HEAD:", "헤드라인:")):
            top = t.split(":", 1)[1].strip()
            continue
        if t.startswith(("❍", "■", "○", "□", "HL:")):
            body_t = t[3:] if t.startswith("HL:") else t[1:]
            m = re.match(r"^\s*([^:：]{1,14}?)\s*[:：]\s*(.*)$", body_t)
            head_label = _key(m.group(1)) if m else ""
            head_raw = body_t
            head_toks = _tokens(body_t)
            head_line, sides = n, 0
            if top and len(_norm(top)) >= 8 and (_norm(top) in _norm(body_t) or _norm(body_t.split(":", 1)[-1]) in _norm(top)):
                msgs.append(f"줄 {n}: 중복 표기 — 묶음 문장이 맨 윗줄 헤드라인을 되풀이함. 헤드라인은 장 전체 요약, 묶음 문장은 덩어리 요약으로 다르게 쓸 것")
            continue
        if t.startswith(("## ", "### ", "[새쪽]", "▣")):
            head_label, head_raw, head_toks, sides = "", "", set(), 0
            continue
        if not head_line:
            continue
        if re.fullmatch(r"\|\|\s*\d*", t):
            sides += 1
            continue
        mc = re.fullmatch(r"\(\((.+?)(?:\|\w+)?\)\)", t)
        if mc and head_label and _key(mc.group(1)) == head_label:
            msgs.append(f"줄 {n}: 중복 표기 — 원형 라벨 '{mc.group(1)}'이 묶음 라벨 '{head_label}'을 되풀이함. 원형 라벨을 빼거나(박스 없이 줄로) 다른 뜻의 말로 쓸 것")
            continue
        ml = re.match(r"^[▪•\-]\s*(?:__|\*\*)?([^:：_*]{1,14}?)(?:__|\*\*)?\s*[:：]", t)
        if ml and head_label and _key(ml.group(1)) == head_label:
            msgs.append(f"줄 {n}: 중복 표기 — 줄 라벨 '{ml.group(1)}'이 묶음 라벨을 되풀이함. 라벨을 빼거나 하위 속성(현황·원인 등)으로 쓸 것")
            continue
        if t.startswith("【") and t.endswith("】") and sides == 0:
            # 바로 다음(빈 줄 건너뛰고) 줄이 표면 머리 행과 대조. 단 다음 단(||)이 이어지면 구분 제목이므로 제외
            nxt = next((x.strip() for x in lines[n:] if x.strip()), "")
            rest = "\n".join(lines[n:n + 12])
            if nxt.startswith("|") and not re.search(r"(?m)^\s*\|\|\s*\d*\s*$", rest):
                title = t.strip("【】 ")
                if re.search(r"단위|기준|출처|\d", title):
                    continue
                header = _tokens(nxt)
                toks = _tokens(title)
                if toks and all(_covered(w, header | head_toks, nxt + head_raw) for w in toks):
                    msgs.append(f"줄 {n}: 중복 표기 — 표제 【{title}】의 낱말이 표 머리 행·묶음 문장에 이미 다 있음. 표제 없이도 뜻이 통하므로 지울 것")
    return msgs


def lint_side_by_side(text: str) -> list[str]:
    """'||' 좌우 단 규칙: 표 옆에는 표만, 원형 라벨·문장 옆에는 같은 모양만, 폭은 같게(50:50)."""
    msgs, cols, start = [], None, 0
    report_mode = bool(re.search(r"(?m)^\s*HL:", text))
    resets = ("## ", "### ", "[새쪽]", "▣") if report_mode else ("❍", "■", "○", "□", "## ", "### ", "[새쪽]", "▣")

    def kind(lines):
        """단의 패턴: 【제목】 유무 + 표/원형 라벨/문장. 좌우는 이 패턴이 똑같아야 한다."""
        head = "【제목】+" if any(l.startswith("【") for l in lines) else ""
        if any(l.startswith("|") for l in lines):
            return head + "표"
        if any(l.startswith("((") for l in lines):
            return head + "원형 라벨+문장"
        return head + "문장"

    def close(n):
        if cols and len(cols) > 1:
            ks = [kind(c) for c in cols if c]
            if len(set(ks)) > 1:
                msgs.append(f"줄 {start}: 좌우 단 패턴이 다름({' / '.join(ks)}) — 좌우는 똑같은 패턴·같은 크기만(한쪽에만 【제목】·표·원형 라벨 금지). 위아래로 나누거나 같은 패턴으로")

    for n, raw in enumerate(text.splitlines(), 1):
        t = raw.strip()
        if t.startswith(resets):
            close(n); cols, start = [[]], n
            continue
        if cols is None:
            continue
        m = re.fullmatch(r"\|\|\s*(\d+)?", t)
        if m:
            if m.group(1):
                msgs.append(f"줄 {n}: '||{m.group(1)}' 비율 지정 — 나란히 두는 도표·도형은 같은 크기(50:50)로")
            cols.append([]); continue
        if t and not t.startswith(("☞", "*", "※", "\"", "“", "HL:", "SUB:", "NOTE:")):
            cols[-1].append(t)
    close(0)
    return msgs


# ── 묶고–풀기: 본문 덩어리가 묶음 문장(헤드라인)의 키워드를 푸는지 ──────────
_JOSA = re.compile(r"(으로써|으로서|에서는|에게서|으로|에서|에게|까지|부터|보다|처럼|하고|이며|이고|은|는|이|가|을|를|과|와|의|에|로|도|만|께)$")
_STOP = {"및", "등", "통해", "위해", "대한", "관련", "구분", "항목", "내용", "결과", "현황", "기타", "주요", "전체"}


def _tokens(t: str) -> set[str]:
    t = re.sub(r"\*\*|__|\(\(|\)\)|【|】|[|/]", " ", t)
    out = set()
    for w in re.findall(r"[가-힣A-Za-z0-9]+", t):
        w = _JOSA.sub("", w) if len(w) > 2 else w
        if len(w) >= 2 and w not in _STOP and not w[0].isdigit() and w not in ("만점", "평균"):
            out.add(w)
    return out


def _covered(tok: str, head: set[str], head_raw: str) -> bool:
    return tok in head_raw or any(tok in h or h in tok for h in head if len(h) >= 2)


def lint_bundle(text: str) -> list[str]:
    """묶고–풀기 점검(koreport 05): 묶음 문장(❍·HL)이 묶은 키워드 밖의 좌우 단을 찾는다.
    '||'로 나눈 단마다 그 단의 【제목】·원형 라벨·'라벨 :' 키워드의 절반 이상이 묶음 문장에 있어야 한다.
    없으면 그 단은 다른 논점이므로 별도 묶음(❍)으로 나누거나 묶음 문장을 고친다.
    (단 하나짜리 묶음의 라벨·VOC 분류는 헤드라인을 푸는 속성이 많아 기계 점검하지 않는다 → 대조표로 확인)"""
    msgs = []
    head_raw, head, blocks = "", set(), []   # blocks: [시작 줄, 제목, 라벨들]

    def close():
        if len(blocks) < 2:
            return
        for n, title, labels in blocks:
            keys = _tokens(title) | set().union(*[_tokens(l) for l in labels]) if (title or labels) else set()
            if not keys or not head:
                continue
            hit = [k for k in keys if _covered(k, head, head_raw)]
            if len(hit) * 2 < len(keys):
                miss = ", ".join(sorted(k for k in keys if k not in hit)[:4])
                what = f"좌우 단 【{title}】" if title else "좌우 단"
                msgs.append(f"줄 {n}: {what}의 키워드({miss})가 묶음 문장에 없음 — 묶고–풀기 위반. "
                            f"별도 묶음(❍)으로 분리하거나 묶음 문장에 그 키워드를 넣을 것")

    report_mode = bool(re.search(r"(?m)^\s*HL:", text))   # report_spec: 묶음 = HL, ❍는 본문
    heads = ("HL:",) if report_mode else ("❍", "■", "○", "□")
    for n, raw in enumerate(text.splitlines(), 1):
        t = raw.strip()
        if report_mode and t.startswith(("❍", "■", "○", "□")) and blocks:
            m0 = re.match(r"^.\s*([^:：]{1,14}?)\s*[:：]", t)
            if m0:
                blocks[-1][2].append(m0.group(1))
            continue
        if t.startswith(heads):
            close()
            raw_h = t.replace("HL:", "")[1:] if not t.startswith("HL:") else t[3:]
            head_raw = re.sub(r"\*\*|__", "", raw_h)
            head, blocks = _tokens(raw_h), [[n, "", []]]
            continue
        if t.startswith(("## ", "### ", "[새쪽]", "▣")):
            close(); head, head_raw, blocks = set(), "", []
            continue
        if not blocks:
            continue
        if re.fullmatch(r"\|\|\s*\d*", t):
            blocks.append([n + 1, "", []]); continue
        if t.startswith("【") and t.endswith("】"):
            blocks[-1][1] = (blocks[-1][1] + " " + t.strip("【】 ")).strip()
            continue
        mc = re.fullmatch(r"\(\((.+?)(?:\|\w+)?\)\)", t)
        if mc:
            blocks[-1][2].append(mc.group(1).replace("/", " "))
            continue
        m = re.match(r"^[•\-]\s*(?:__|\*\*)?([^:：_*]{1,14}?)(?:__|\*\*)?\s*[:：]", t)
        if m:
            blocks[-1][2].append(m.group(1))
    close()
    return msgs


BLOCKING = ("묶고–풀기 위반", "좌우 단 패턴이 다름", "비율 지정", "중복 표기")


def gate(msgs: list[str]) -> None:
    """묶고–풀기·좌우 패턴 위반은 경고가 아니라 렌더링 중단 사유다(장표를 만들지 않는다)."""
    bad = [m for m in msgs if any(b in m for b in BLOCKING)]
    if bad:
        print("★ 렌더링 중단 — 묶고–풀기·좌우 패턴·중복 표기 위반 " + str(len(bad)) + "곳. 문안을 고친 뒤 다시 실행하세요.")
        for m in bad:
            print("   -", m)
        print("   고치는 법: 묶음 문장(❍) 키워드 밖의 단은 별도 ❍ 묶음으로 분리(위아래로). 좌우 단은 【제목】·표·원형 라벨 유무까지 똑같이.")
        print("            중복 표기는 한 번만: 묶음 라벨을 되풀이하는 원형·줄 라벨과 표 머리 행으로 충분한 【표제】는 지운다.")
        sys.exit(2)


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
