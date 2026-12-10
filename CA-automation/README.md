# CA-automation

형상 감사(CA, Configuration Audit) 대비 CM 업무 자동화 도구 모음.

| 도구 | 설명 | 사용 기술 |
| --- | --- | --- |
| [CL6_Traceability](CL6_Traceability/) | CI list의 CI(Codebeamer Tracker, 하위 Tracker 포함)마다 연결이 없는 Item을 전수 조사해 추적성 Gap Matrix 엑셀 생성. 로그인 세션 재사용·자동 로그인, DRM 엑셀 읽기 지원 | Python, Playwright, openpyxl, pywin32, keyring |
| [CL1_Repo_baseline](CL1_Repo_baseline/) | 체크리스트 CL1 — CI list의 CI가 등록 저장소(Path in Repository)에서 실제로 관리되는지, 최신 PBL Baseline 대상 산출물에 포함되는지 점검해 NOK 목록 엑셀 생성. 추적성 도구와 별개 관리 | Python, Playwright, openpyxl, pywin32, keyring |
| [CL2_Revision_history](CL2_Revision_history/) | 체크리스트 CL2 — CI마다 Codebeamer Tracker(Category 포함)의 Revision history Item을 찾아 ① 존재·관리 ② 필수 항목(Version·Date·Description·Author·Approver) 빈칸 ③ Version Rule(vX.Yz 형식·순서·건너뜀)을 판정하고, 읽은 표를 근거 탭으로 남기는 엑셀 생성 | Python, Playwright, openpyxl, pywin32, keyring |
| [CL3_Status](CL3_Status/) | 체크리스트 CL3 (v1.0, 실사용 보완 중) — ① 상위+하위 Tracker Item Status가 Accepted인지(Information·Folder 제외, Obsolete 등은 개수만) ② `Review_<상위 Tracker>` Tracker로 Verification Review 수행 여부 ③ Review Item의 Codebeamer Defect·Jira·첨부 Defect List 해결 여부(잠정 기준). 전체/빠른 검사 | Python, Playwright, openpyxl, pywin32, keyring |
| [CL6_Traceability_ByTracker](CL6_Traceability_ByTracker/) | CL6 보조 — 항목 1개를 Tracker별·장별 탭으로 나눠 추적성 결과 엑셀 생성 (판정은 CL6 모듈 사용) | Python, Playwright, openpyxl |
| [CSA_Date 산출물](CSA_Date%20산출물/) | Control Method가 Date인 CI의 일자 기준 관리 점검 (v1.2) — ① Item 제목·첨부 이름의 날짜 ② Revision history 기록(Version 값 있어도 OK) ③ Revision history Date와 Item 날짜 대응 | Python, Playwright, openpyxl, pywin32, keyring |

## 폴더 이름 규칙
체크리스트 항목별로 `CL<번호>_<항목>` (예: `CL1_Repo_baseline`, `CL6_Traceability`). CL1~CL11 자동화가 끝나면 합본으로 묶을 예정.

## 공통 원칙
- 조회는 읽기 전용, 조회 실패는 **확인불가**로 남긴다 (연결/미연결로 넘기지 않음)
- 결과는 항상 새 파일, 공식 산출물 반영·저장은 담당자가 검토 후 직접
- **서버 주소·CI list 페이지·프로젝트는 모든 도구 공통 `servers.json`(Git 제외)** 한 파일. 저장소에는 `servers.example.json`(가짜 값)만 올린다. 도구별 `config.json`(Git 제외)에는 도구 전용 설정만
- **로그인 정보는 모든 도구 공통** — `set_login.bat` 한 번 입력 → Windows 자격 증명 관리자(`AUTO-CA common`)에만 저장 (파일·저장소에 남기지 않음). 공통 코드: `common_login.py`
- 오류가 나면 원인·조치를 알아보기 쉽게 안내 (서버 접속 불가, 연결 끊김, 브라우저 창 충돌 등)

## 다른 PC에서 쓰기
```
git clone https://github.com/Onjae97/onion
cd onion\CA-automation
copy servers.example.json servers.json   (실제 서버 주소·CI list 페이지 입력 — 모든 도구 공통)
set_login.bat                            (로그인 ID/PW 입력 — 모든 도구 공통, 한 번만)
cd CL6_Traceability      (CL1은 CL1_Repo_baseline, CL2는 CL2_Revision_history, CL3는 CL3_Status, Date 점검은 "CSA_Date 산출물")
copy config.example.json config.json     (도구 전용 설정)
setup.bat → doctor.bat → run_traceability.bat   (CL1은 run_cl1.bat, CL2는 run_cl2.bat, CL3는 run_cl3.bat, Date 점검은 run_date.bat)
```
