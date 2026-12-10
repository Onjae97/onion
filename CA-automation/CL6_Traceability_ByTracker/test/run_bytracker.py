"""종단 시험 (CL6 가짜 서버 재사용): CI 선택 → 최상위 Tracker 범위 → Tracker별 탭 → CL6 전체 검사 결과와 숫자 일치"""
import builtins, json, shutil, sys
from pathlib import Path
here = Path(__file__).resolve().parent
root = here.parent
cl6 = root.parent / "CL6_Traceability"
sys.path.insert(0, str(cl6 / "test"))
sys.path.insert(0, str(root))
import mock_servers as M
import traceability_bytracker as B
import openpyxl

T = B.tr
M.start()
for d in ("state", "output"):
    shutil.rmtree(root / d, ignore_errors=True)
cfg = json.loads((cl6 / "config.example.json").read_text(encoding="utf-8"))
cfg["confluence"]["base"] = "http://127.0.0.1:8101"; cfg["codebeamer"]["base"] = "http://127.0.0.1:8102/cb"; cfg["browser"]["channel"] = ""
tc = here / "config.test.json"; tc.write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf-8")
builtins.input = lambda *a: (_ for _ in ()).throw(AssertionError("input"))
T.get_cred = lambda name: M.CRED
T.Client.__init__.__defaults__ = (10, 3, lambda s: None, None)

# 1) 대화형 선택: 'SYS' 검색(여러 개) → 번호로 고르기 (CI-SYS5-05 = 전체 목록 기준 번호)
answers = iter(["없는항목", "SYS", "7"])
asked = []
def ask(prompt=""):
    v = next(answers); asked.append(v); return v
assert B.main(["--config", str(tc)], ask=ask) == 0, "interactive"
assert asked == ["없는항목", "SYS", "7"], asked
f1 = next((root / "output").glob("*CI-SYS5-05*.xlsx"))
import time; time.sleep(1.1)

# 2) --ci 지정 (일부만 입력해도 하나로 좁혀지면 OK)
assert B.main(["--config", str(tc), "--headless", "--ci", "ci-sys5"]) == 0
f2 = [x for x in (root / "output").glob("*CI-SYS5-05*.xlsx") if x != f1][0]

# 3) 여러 개에 걸리면 실행하지 않음
try:
    B.main(["--config", str(tc), "--headless", "--ci", "SYS"]); raise SystemExit("ambiguous not rejected")
except T.ApiError as e:
    print("모호한 지정 거부 OK:", e)

for f in (f1, f2):
    wb = openpyxl.load_workbook(f)
    print(f.name, wb.sheetnames)
    tabs = [s for s in wb.sheetnames if s[:2].isdigit()]
    assert len(tabs) == 4, tabs  # 3000(최상위) · 3001 · 3002(등록) · 3003(손자) — 형제 2999 제외
    ov = list(wb["Overview"].iter_rows(values_only=True))
    kv = {r[0]: r[1] for r in ov[:17]}
    assert kv["탭 나누기"] == "Tracker별", kv
    assert (kv["분모(판정대상)"], kv["미추적"]) == (55, 3), kv  # CL6 run_scope.py 기대값과 동일
    per = {}
    for s in tabs:
        rows = list(wb[s].iter_rows(min_row=3, values_only=True))
        per[s] = [r[7] for r in rows if r and len(r) > 7 and r[7]]
    print(" 탭별 미추적:", per)
    assert sorted(x for v in per.values() for x in v) == ["TC-GROUP-B-1-33001", "TCA-31002", "TCB-32005"], per
    assert per[tabs[0]] == [] and per[tabs[1]] == ["TCA-31002"], per
    summ = [r for r in ov[18:] if r[0] is not None]
    assert summ[-1][0] == "합계" and summ[-1][7] == 3, summ[-1]
    # Overview Sheet 링크가 탭으로 이동
    assert wb["Overview"].cell(20, 2).hyperlink.location or wb["Overview"].cell(20, 2).hyperlink.target

# 3-1) Tracker 1개인 CI(CI-SYS1-01, Tracker 1001) → 자동으로 장(최상위 Item)별 탭
assert B.main(["--config", str(tc), "--headless", "--ci", "CI-SYS1-01"]) == 0
f3 = next((root / "output").glob("*CI-SYS1-01*.xlsx"))
wb = openpyxl.load_workbook(f3)
print(f3.name, wb.sheetnames)
tabs = [s for s in wb.sheetnames if s[:2].isdigit()]
assert tabs == ["01 Introduction", "02 Functional view", "03 Standalone req"], tabs
ov = list(wb["Overview"].iter_rows(values_only=True))
kv = {r[0]: r[1] for r in ov[:17]}
assert kv["탭 나누기"].startswith("장"), kv
per = {s: [(r[5], r[6], r[7], r[8]) for r in wb[s].iter_rows(min_row=3, values_only=True) if r and len(r) > 7 and r[7]]
       for s in tabs}
for s in tabs:
    print(" ", s, per[s])
ids1 = [x[2] for x in per["01 Introduction"]]
assert ids1 == ["SYS1_01-12", "SYS1_01-15", "SYS1_01-50", "SYS1_01-51"], ids1  # 아웃라인 순서 (12 → 12 아래 15 → 50 → 51)
assert per["01 Introduction"][1][:2] == ("1 Introduction", "1 Introduction > 1.1 Req A"), per["01 Introduction"][1]
ids2 = [x[2] for x in per["02 Functional view"]]
assert ids2 == ["SYS1_01-57"], ids2  # 16·18 은 Folder/Information(제외), 53·55 확인불가
assert per["03 Standalone req"] == [], per["03 Standalone req"]
summ = {r[0]: r for r in ov[19:] if r[0] is not None}
tot = summ["합계"]
assert (tot[6], tot[7]) == (kv["분모(판정대상)"], kv["미추적"]) == (10, 5), (tot, kv)
# CL6 전체 검사와 같은 숫자인지
shutil.rmtree(cl6 / "output", ignore_errors=True); shutil.rmtree(cl6 / "state", ignore_errors=True)
assert T.main(["--config", str(tc), "--headless", "--ci", "CI-SYS1-01"]) == 0
cw = openpyxl.load_workbook(next((cl6 / "output").glob("*.xlsx")))
row = [r for r in cw["Overview"].iter_rows(values_only=True) if r[0] == "CI-SYS1-01"][0]
assert (row[5], row[6]) == (10, 5), row
# --group tracker 로 강제하면 Tracker 탭 1개 (장·위치는 열로)
assert B.main(["--config", str(tc), "--headless", "--ci", "CI-SYS1-01", "--group", "tracker"]) == 0
f4 = [x for x in (root / "output").glob("*CI-SYS1-01*.xlsx") if x != f3][0]
wb = openpyxl.load_workbook(f4)
tabs = [s for s in wb.sheetnames if s[:2].isdigit()]
assert len(tabs) == 1, tabs
assert sorted(r[5] for r in wb[tabs[0]].iter_rows(min_row=3, values_only=True) if r and len(r) > 7 and r[7]) == \
    ["1 Introduction"] * 4 + ["2 Functional view"], "chapter column"

# 4) 기존 CL6 전체 검사와 숫자 비교 (같은 판정 모듈)
shutil.rmtree(cl6 / "output", ignore_errors=True); shutil.rmtree(cl6 / "state", ignore_errors=True)
assert T.main(["--config", str(tc), "--headless", "--ci", "CI-SYS5-05"]) == 0
cw = openpyxl.load_workbook(next((cl6 / "output").glob("*.xlsx")))
row = [r for r in cw["Overview"].iter_rows(values_only=True) if r[0] == "CI-SYS5-05"][0]
assert (row[5], row[6]) == (55, 3), row
shutil.rmtree(cl6 / "output", ignore_errors=True); shutil.rmtree(cl6 / "state", ignore_errors=True)
tc.unlink()
print("Tracker별 시험 OK")
