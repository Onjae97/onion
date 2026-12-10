# Date 관리 CI 점검 — 날짜별 형상물 관리 방법 (v1.2)

> **로그인·서버 주소는 모든 도구 공통 (2026-12-10~)** — 로그인 정보는 `automation\set_login.bat` 한 번만 입력, 서버 주소(Confluence·Codebeamer·Jira·CI List 페이지)는 `automation\servers.json` 한 파일. 저장 확인: `python ..\common_login.py --show`

CI list에서 **Control Method가 `Date`인 CI**가 형상물 관리 방법(일자 기준 관리)을 지키는지 확인합니다.

Date 산출물은 Revision history의 Version으로 관리하지 않고, 산출물마다 **날짜**로 관리합니다.

| 방법 | 내용 |
|---|---|
| 방법 1 | Revision history + 하위 Tracker **Item 제목에 날짜** |
| 방법 2 | Revision history + 하위 Tracker Item에 **날짜가 붙은 파일 첨부** |

우수사례
- 방법 1: [Review_Functional Safety Concept](https://codebeamer.example.com/cb/tracker/1001) — 'Review Results (2026-11-06)' 같은 **날짜 붙은 상위 Item** 아래에 Review Report·Check List·Defect List 하위 Item
- 방법 2: [Review_Hardware Architectural Design Specification_PRODUCT](https://codebeamer.example.com/cb/tracker/1002) — Revision history Version `-` / 'Review results' Item에 `..._260630.xlsx` 등 날짜 붙은 첨부

## 확인 항목
| 확인 | 내용 | NOK |
|---|---|---|
| ① 날짜별 관리 | Tracker(+하위 Tracker)의 Revision history가 아닌 Item마다 제목 또는 첨부 파일 이름에 날짜가 있는가 | 날짜 없는 첨부 / 제목·첨부 모두 날짜 없음 / 관리 Item 0개 |
| ② Revision history | Revision history 표를 읽어 근거로 남김 — **Version 값이 있어도 OK** (2026-12-10 변경, ~~값 있으면 NOK~~) | (NOK 없음) |
| ③ 날짜 대응 | Revision history의 Date마다 같은 날짜의 Item 제목·첨부가 있는가 | (NOK 없음, 없으면 Conditional OK) |

CL2(`../CL2_Revision_history`)와는 **별개 도구**입니다. 설정·로그인 세션·결과 파일도 따로 둡니다.

## 처음 한 번만
1. `config.json`은 CL2와 같은 Confluence·Codebeamer 값을 씁니다 (이미 만들어 둠)
2. `setup.bat` → `doctor.bat`
   - `automation\set_login.bat`으로 저장한 공통 ID/PW를 씁니다
   - `doctor.bat`은 Date CI 앞 3개에서 **관리 단위·Revision history 판정 내용을 화면에 보여 줍니다** → Codebeamer 화면과 같은지 확인

## 매번
- `run_date.bat` 더블클릭 → `output\CL2_DateControl_프로젝트_날짜_시각.xlsx`
- 일부 CI만: `run_date.bat --ci CI_ID1 --ci CI_ID2`
- 진행 중에는 `[#########      ] 46% 진행중 (12/26) · 남은 시간 약 1분 10초` 처럼 진행률이 표시됩니다

## 판정 방법
- **대상 CI**: 최신 CI list에서 Control Method가 `Date`인 CI 전부 — **PBL 여부 무관** (사용자 결정 2026-12-09)
- **검사 Tracker**: Path in Repository의 Tracker + 그 아래 하위 Tracker 전부 (`date_control.include_child_trackers`)
- **관리 단위** = Revision history·템플릿·안내 Item이 아닌 **최상위 Item** (부모 없는 Item)
  - 하위 Item(예: Review Report·Check List)은 부모 단위에 묶음 — 하위 Item 첨부도 부모 단위의 첨부로 봄
  - 안내 Item(`Introduction`, `Information`/`Infomation`, `Filling Guide`, `작성지침`)은 **제외** — 관리 단위 탭에 '제외'로 표시 (`date_control.exclude_item_keywords`, 이름에 날짜가 있으면 제외 안 함)
  - 제목에 날짜 → 방법 1, OK
  - 제목에 날짜 없음 → 첨부 파일 이름 확인. 모두 날짜 있음 → 방법 2, OK / 날짜 없는 첨부가 하나라도 있음 → NOK
  - 첨부도 없으면 하위 Item 제목이 모두 날짜일 때 방법 1, OK / 그 외 NOK
- **날짜 형식**: 날짜로 읽히면 모두 인정 (사용자 결정 2026-12-09) — `2026-06-30`, `20260630`, `2026.06.30`, `2026_06_30`, `260630`, `26-06-30` 등
  - 6자리(`YYMMDD`)는 오인 방지를 위해 2015~2040년만 날짜로 봄 (`date_control.yy_range`)
- **Revision history**: 있으면 OK — ~~Version 칸이 모두 비어야 OK~~ → **Version 값이 있어도 OK** (사용자 결정 2026-12-10). **없으면 `-`** — 하위 Tracker가 날짜로 관리되면 종합 OK (사용자 결정 2026-12-09)
  - Version 열이 있는 표를 못 찾으면 Conditional OK (표 형식 확인)
  - Date 칸이 비었거나 날짜가 아니면 그 행만 Conditional OK로 표시
- **종합**: ①②③ 중 가장 나쁜 결과 (NOK > 확인불가 > 수동 확인 > Conditional OK > OK)
- Codebeamer Tracker가 아닌 경로(Confluence·SVN 등) = 수동 확인, 경로 없음 = NOK
- **N/A**: CI name·Tracker Key 또는 Path의 **Tracker 이름**에 `Confirmation Measure`가 든 CI — Tracker에 모아 보관하므로 별도 절차로 확인, 이 점검에서는 판정하지 않음 (`date_control.na_ci_name_keywords`, 사용자 결정 2026-12-09)

## 결과 엑셀
| 탭 | 내용 |
|---|---|
| 요약 | 종합·①②③별 결과 수, 관리 방법(방법 1·2·혼합)별 CI 수 |
| Overview | CI별 결과, 관리 방법, 관리 단위 수·날짜 없음 수, Revision history 위치(링크), 검사한 Tracker, 근거 |
| NOK | NOK 항목과 사유 |
| 확인 필요 | Conditional OK · 확인불가 · 수동 확인 — 사람이 확인 후 마지막 열 기입 |
| 관리 단위 | **근거** — Item마다 제목 날짜, 첨부(날짜 있음/없음), 방법, 판정 |
| Revision history | **근거** — 읽은 표 그대로 |
| Remark | **판정에 반영하지 않는** 사소한 지적 — 수정 요청용. 현재: 제목 날짜와 Item 본문 앞부분 날짜가 다름 (예: 'Review Results (2026-11-06)' 본문이 2026-07-22) |
| 조회 기록 | 어느 Tracker에서 Item을 몇 개 보고 무엇을 찾았는지 |
| 실행정보 | 실행 시각, CI list 파일, 판정 규칙 전문 |

## 원칙
- 읽기 전용(GET). Codebeamer·Confluence를 바꾸지 않음
- 조회 실패 = **확인불가** (OK/NOK로 넘기지 않음)
- 결과는 항상 새 파일. 공식 산출물 반영은 담당자가 검토 후 직접

## 문제가 생기면
| 증상 | 조치 |
|---|---|
| `Control Method 열을 찾지 못함` | CI list 엑셀의 열 이름 확인 (공백·대소문자는 무시하고 `ControlMethod`로 비교) |
| 날짜가 있는데 NOK | 관리 단위 탭에서 제목·첨부 이름 확인 → 형식이 특이하면 Claude에게 예시 전달 |
| 관리 Item이 너무 많음(예: 요구사항 Tracker) | 조회 기록 탭 확인, `date_control.max_units` 조정 |
| 그 밖의 문제 | `../CL2_Revision_history/README.md`의 '문제가 생기면' 표와 같음 (로그인·DRM·브라우저) |

## 파일 구성
- `date_check.py` 본체 · `config.json` 설정 · `SKILL.md` AI 에이전트용 규칙
- `state\` 로그인 세션·CI list 사본·debug 파일 (**공유 금지**) · `output\` 결과
- `test\run_offline.py` — 가짜 데이터(우수사례 형식 포함)로 판정·엑셀 시험: `python test\run_offline.py`
