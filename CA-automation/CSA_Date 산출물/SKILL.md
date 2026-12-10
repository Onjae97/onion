---
name: date-control-check
description: CI list에서 Control Method가 Date인 CI마다 Codebeamer Tracker(+하위 Tracker)가 일자 기준 관리(제목 날짜 또는 날짜 붙은 첨부)를 지키는지 점검해 결과 엑셀을 만든다. Date 산출물 형상 관리 방법 확인 요청 시 사용.
version: 1.2
---

# Date 관리 CI 점검 — 날짜별 형상물 관리 방법

AI 에이전트(Claude·Codex 등)가 이 도구를 실행·수정할 때 따르는 규칙이다.
CL2(`../CL2_Revision_history`)와 **별개로 관리**한다 — 코드·설정·state를 공유하지 않는다 (로그인 정보·서버 주소만 공통 `../common_login.py`·`../servers.json` 사용, 2026-12-10).

## 기준 (사용자 정의 2026-12-09)
Date 산출물은 Revision history의 Version으로 관리하지 않고 산출물마다 일자 기준으로 관리한다.
- 방법 1: Revision history로 관리하고(Version 값 유무 무관, 2026-12-10), 하위 Tracker를 통해 관리 (제목에 날짜)
- 방법 2: Revision history로 관리하고(Version 값 유무 무관, 2026-12-10), 하위 Tracker에 첨부파일을 첨부해 관리 (첨부 제목에 날짜)
- 우수사례(방법 1): `/cb/tracker/1001` (SYS1_10 Review_Functional Safety Concept) — 최상위 Item 'Review Results (YYYY-MM-DD)' 3개, 각각 하위 Item Review Report·Review Check List·Review Defect List(제목에 날짜 없음, 첨부 없음). 안내 Item 'Introduction'(Filling Guide)·'Infomation'(작성지침). Revision history Version 1.0·2.0·3.0 → 사용자: "버전만 삭제하면 완벽한 예시" → 2026-12-10 기준 변경으로 ② OK.
- 우수사례(방법 2): `/cb/tracker/1002` (HWE2_R_HADS) — 방법 2. Item 'Review results'(제목에 날짜 없음)에 `VR report__..._260630.xlsx` 등 첨부, 'Revision history' 표 Version `-`(Wiki `~-`), Date YYYY-MM-DD, 빈 양식 행 다수. 하위 Tracker는 없고 같은 Tracker 안 Item으로 관리.

## 판정 규칙
1. CI list = Confluence CI List 페이지 첨부 중 **가장 최근 업로드된 엑셀**. 대상 = **Control Method가 Date인 CI 전부, PBL 무관** (사용자 결정 2026-12-09). 열 이름 비교는 `norm()`(영문·숫자 소문자), 값은 `date_control.control_method_values`.
2. 검사 범위 = Path의 Tracker + 트리상 하위 Tracker 전부. "하위 Tracker"는 실측상 같은 Tracker 안 Item일 수도 있어 둘 다 본다 (Claude 판단, 우수사례 근거).
3. **① 날짜별 관리** — 관리 단위 = Revision history·템플릿·안내 Item이 아닌 **최상위 Item**(API `parent` 없음, 또는 부모가 검사 범위 밖). 하위 Item은 부모 단위에 묶고 첨부도 합친다 (1001 실측 근거). Revision history·안내 Item 아래의 Item은 관리 단위 아님.
   - 안내 Item 제외: `exclude_item_keywords`(Introduction·Information·Infomation·Filling Guide·작성지침) — 이름 전체 일치(8자 이상 키워드는 포함)이고 이름에 날짜가 없을 때만. Claude 판단, 사용자 확인 대기.
   - 제목·첨부 모두 날짜가 없으면 하위 Item 제목이 모두 날짜일 때 방법 1 OK.
   - 제목에 날짜 → 방법 1 OK. 아니면 첨부 이름: 전부 날짜 → 방법 2 OK, 날짜 없는 첨부 있음 → NOK, 첨부 없음 → NOK. 관리 단위 0개 → NOK.
   - 날짜 형식: **날짜로 읽히면 모두 OK** (사용자 결정 2026-12-09). 8자리(YYYY + 구분자 `-._/ ` 또는 없음) 먼저, 6자리 YYMMDD/YY-MM-DD는 연도 2015~2040만(`yy_range`, Claude 판단 — 오인 방지).
4. **② Revision history** — ~~Version 칸이 모두 비어야 함, 한 행이라도 값이 있으면 NOK (2026-12-09)~~ → **Version 값이 있어도 OK** (사용자 결정 2026-12-10). 표는 근거로 기록, Version 값 있는 행 수는 사유에 표시. 모든 칸이 빈 행은 양식 여백으로 무시.
   - **Revision history Item이 없으면 `-`** — 하위 관리가 날짜로 되면 종합 OK (사용자 결정 2026-12-09).
   - Version 열 있는 표를 못 찾음 / 기록 0행 = Conditional OK (Claude 판단, 사용자 확인 대기).
   - Date 칸이 날짜가 아닌 행 = Conditional OK 표시 (Claude 판단).
5. **③ 날짜 대응** (Claude 제안, 사용자 확인 대기) — Revision history Date마다 같은 날짜의 Item 제목·첨부가 있는가. 없으면 Conditional OK, NOK로는 판정하지 않음.
6. **Remark** (사용자 결정 2026-12-09): 사소한 지적은 판정에 반영하지 않고 Remark 탭에만 기록 → 담당자에게 따로 수정 요청. 현재 항목: 관리 단위 제목 날짜 ≠ Item 본문 앞부분(500자, 표 제외) 날짜 (실측 1001 'Review Results (2026-11-06)' 본문 2026-07-22).
7. **종합** = ①②③ 중 가장 나쁜 결과 (NOK > 확인불가 > 수동 확인 > Conditional OK > OK, `-` 제외).
8. **N/A** (사용자 결정 2026-12-09): CI name·Tracker Key·Path의 Tracker 이름 중 하나에 `Confirmation Measure`(`na_ci_name_keywords`)가 든 CI는 판정 제외 (SYS1_07은 CI list 이름에는 없고 Tracker 이름에만 있었음) — Tracker에 모아 보관하므로 확인 절차를 분리할 예정. 실측 SYS1_07 'Confirmation Measure_Hazard Analysis and Risk Assessment'(1003).
9. Codebeamer Tracker가 아닌 경로 = 수동 확인, 경로 없음·Tracker 404 = NOK, 조회 실패 = 확인불가.

## 원칙
- **조회 실패 = 확인불가.** **읽기 전용(GET).** **결과는 새 파일.** 공식 반영·서명은 사람이.
- 결과에 근거를 남긴다: 관리 단위 탭(Item·첨부별 날짜), Revision history 탭(읽은 표), 조회 기록 탭.
- 비밀번호는 Windows 자격 증명 관리자의 공통 저장값(`AUTO-CA common`, `../common_login.py`)에만. 입력은 `automation\set_login.bat` 하나. AI는 비밀번호를 묻거나 받지 않는다.
- 코드를 고치면 `test/run_offline.py` 통과 후 반영. 규칙을 바꾸면 이 파일과 README를 함께 고친다.
- 오래 걸리므로 진행률(`[####   ] 46% 진행중 (n/N) · 남은 시간`)을 표시한다 (사용자 요청 2026-11-26).

## 미결정 (테스트 후 반영)
- **Information 표의 날짜** (doctor 실측 2026-12-09, SYS1_06 1004): 관리 단위 'Review_HARA' 제목·첨부에 날짜가 없고 Item 안 Information 표에 날짜가 있음 → 현재 ① NOK. OK로 볼지는 사용자가 상급자에게 문의 후 알려 주기로 함. 바꾸게 되면 Item 본문 표의 날짜 칸을 날짜 출처로 추가.
- 폴더 이름: 사용자가 `CSA_Date 산출물`로 변경 (2026-12-09). 결과 파일 이름은 아직 `CL2_DateControl_…xlsx`.
- ②에서 표 없음/기록 0행, ③ 날짜 대응 규칙 유지 여부.
- 첨부 중 날짜 없는 보조 파일(예: 체크리스트 양식)을 예외로 둘지.

## 실행
- 점검 `doctor.bat` · 전체 `run_date.bat` · 일부 `--ci <CI ID>` / `--limit N`
