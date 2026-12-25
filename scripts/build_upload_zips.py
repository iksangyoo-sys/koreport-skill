#!/usr/bin/env python3
"""claude.ai 업로드용 zip 두 개를 만든다 (결과: <저장소>/claude-ai-upload/, gitignore).

  koreport-skill.zip   본 스킬 (SKILL.md 1개). revise/SKILL.template.md(교정 1패스 원본)도 그대로 넣는다.
                       templates/*.pptx·koreport/examples/revision/이
                       로컬에 있으면 함께 넣는다(사내 자료라 GitHub에는 없음).
  koreport-revise.zip  교정 전용 스킬. revise/SKILL.template.md → SKILL.md, 참고 문서 사본, scripts/parity_check.py,
                       examples/ (koreport/examples/revision/ 사본)

  koreport-revise/     공개 배포용 폴더(SKILL.md + references/, 사례 제외). GitHub 저장소
                       iksangyoo-sys/koreport-revise에 그대로 올리면 `npx skills add`·skills.sh로 설치된다.

사용법:  python scripts/build_upload_zips.py [--examples <사례 폴더>]
"""
from __future__ import annotations
import argparse, shutil, sys, zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "claude-ai-upload"
SKIP_DIRS = {".git", "__pycache__", "claude-ai-upload", "docs"}
SKIP_FILES = {".nojekyll", "index.html", ".gitignore"}
REVISE_REFS = {
    "koreport/skills/correction-casebook/GUIDE.md": "references/casebook.md",
    "koreport/references/05-headline-bundle-unbundle.md": "references/headline-bundle.md",
    "koreport/references/06-logic.md": "references/logic.md",
    "koreport/references/09-sentence-concise.md": "references/sentence-concise.md",
    "koreport/references/10-sentence-accurate-clear.md": "references/sentence-accurate.md",
    "koreport/references/01-you-perspective.md": "references/you-perspective.md",
    "koreport/references/12-revision.md": "references/revision-general.md",
    "koreport/references/13-notice-guideline.md": "references/notice-guideline.md",
    "koreport/references/14-scoring.md": "references/scoring.md",
    "scripts/parity_check.py": "scripts/parity_check.py",
}


def add_tree(z: zipfile.ZipFile, src: Path, arc_root: str) -> int:
    n = 0
    for p in sorted(src.rglob("*")):
        rel = p.relative_to(src)
        if any(part in SKIP_DIRS for part in rel.parts) or p.name in SKIP_FILES or p.is_dir() or p.suffix == ".pyc":
            continue
        z.write(p, f"{arc_root}/{rel.as_posix()}"); n += 1
    return n


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--examples", type=Path, default=ROOT / "koreport/examples/revision")
    a = ap.parse_args()
    OUT.mkdir(exist_ok=True)
    ex = a.examples if a.examples.is_dir() else None

    main_zip = OUT / "koreport-skill.zip"
    with zipfile.ZipFile(main_zip, "w", zipfile.ZIP_DEFLATED) as z:
        n = add_tree(z, ROOT, "koreport-skill")
        if ex and ex.resolve() != (ROOT / "koreport/examples/revision").resolve():
            n += add_tree(z, ex, "koreport-skill/koreport/examples/revision")
        names = z.namelist()
    assert sum(1 for x in names if x.endswith("/SKILL.md")) == 1, "SKILL.md가 1개가 아님"
    print(f"{main_zip.name}: {n}개 파일" + ("" if any("examples/revision/" in x for x in names) else " (사례 폴더 없음)"))

    pub = OUT / "koreport-revise"
    if pub.exists():
        shutil.rmtree(pub)
    (pub / "references").mkdir(parents=True)
    (pub / "scripts").mkdir()
    skill = (ROOT / "revise/SKILL.template.md").read_text(encoding="utf-8")
    (pub / "SKILL.md").write_text(skill, encoding="utf-8")
    for src, dst in REVISE_REFS.items():
        shutil.copyfile(ROOT / src, pub / dst)
    print(f"{pub.name}/: 공개 배포용 폴더 (사례 제외)")

    rev_zip = OUT / "koreport-revise.zip"
    with zipfile.ZipFile(rev_zip, "w", zipfile.ZIP_DEFLATED) as z:
        z.write(ROOT / "revise/SKILL.template.md", "koreport-revise/SKILL.md")
        for src, dst in REVISE_REFS.items():
            z.write(ROOT / src, f"koreport-revise/{dst}")
        n = len(REVISE_REFS) + 1
        if ex:
            n += add_tree(z, ex, "koreport-revise/examples")
        else:
            print("경고: 사례 폴더가 없어 koreport-revise.zip에 examples/가 빠짐", file=sys.stderr)
    print(f"{rev_zip.name}: {n}개 파일")
    return 0


if __name__ == "__main__":
    sys.exit(main())
