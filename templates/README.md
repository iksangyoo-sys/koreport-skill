# templates

`onepage_spec_template.md`(가로 row 스타일 문안), `col_spec_template.md`(세로 A4 부록5 스타일 문안), `report_spec_template.md`(여러 장 문안), `notice_spec_template.md`(안내문·공지 문안, `scripts/spec_to_notice.py`용 — 회사 양식 파일 없이도 동작) 빈 양식이 들어 있습니다.

회사 장표 양식 파일은 회사 내부 자료라서 저장소에 올리지 않았습니다. 스킬을 쓰려면 각자의 양식을 아래 이름으로 이 폴더에 넣으세요.

| 파일 | 용도 |
|---|---|
| `row.pptx` | 가로 양식 (`spec_to_onepage.py`가 3번째 장의 레이아웃 '3_제목 및 내용'을 씀) |
| `col.pptx` | A4 세로 1장 양식 |
| `bullet.pptx` | 가로 도형·레이아웃 견본 |

다른 이름의 양식을 쓰려면 `scripts/spec_to_onepage.py`·`spec_to_company.py`의 `--template <파일>`로 직접 지정합니다. 양식 없이도 `scripts/spec_to_pptx.py`(고정 블루 양식)는 동작합니다.
