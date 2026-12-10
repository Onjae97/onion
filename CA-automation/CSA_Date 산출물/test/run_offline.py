#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""가짜 Codebeamer 데이터로 판정·엑셀 생성 시험 (브라우저·네트워크 없이). 실행: python test/run_offline.py"""
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import date_check as D  # noqa: E402

# 우수사례(/cb/tracker/1002) 실측 형식을 줄인 Revision history 본문 — Version '~-'(= '-'), 빈 양식 행 포함
RH_BEST = """[{Table style='border-collapse:collapse;'

|(border:0.5pt;width:11%)Version
|(width:12%)Date
|(width:40%)Description
|(width:15%)Author
|(width:20%)Approver

|~-
|2026~-06~-30
|Initial release
|작성자C\\\\
|승인자D

|~-
|2026~-10~-19
|VR Report for HADS~_PRODUCT v2.0
|작성자C
|승인자D

|~-
|2026~-12~-01
|%%(color:rgb(0, 0, 0);display:inline !important;)VR Report v3.0%!
|작성자C
|승인자D

|\\\\
|\\\\
|\\\\
|\\\\
|\\\\}]"""

RH_M1 = "[{Table style='border-collapse:collapse;width:674pt;' dataStyle='padding:0px;'\r\n\r\n|(border:0.5pt solid windowtext;color:white;background:rgb(0, 180, 237);width:7.6%)Version\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)Date\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)Description\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)Author\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)Approver\r\n\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)1.0\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)2026~-01~-26\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)Initial release\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)작성자A\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)승인자B\r\n\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)%%(color:rgb(0, 0, 0);font-style:normal;text-align:center;background-color:rgb(255, 255, 255);display:inline !important;float:none;)2.0%!\\\\\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)2026~-07~-22\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)2nd release\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)작성자A\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)승인자B\r\n\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)%%(color:rgb(0, 0, 0);font-style:normal;text-align:center;background-color:rgb(255, 255, 255);display:inline !important;float:none;)3.0%!\\\\\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)%%(color:rgb(0, 0, 0);font-style:normal;text-align:center;background-color:rgb(255, 255, 255);display:inline !important;float:none;)2026~-11~-06%!\\\\\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)%%(color:rgb(0, 0, 0);font-style:normal;text-align:center;background-color:rgb(255, 255, 255);display:inline !important;float:none;)3rd release%!\\\\\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)%%(color:rgb(0, 0, 0);font-style:normal;text-align:center;background-color:rgb(255, 255, 255);display:inline !important;float:none;)작성자A%!\\\\\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)%%(color:rgb(0, 0, 0);font-style:normal;text-align:center;background-color:rgb(255, 255, 255);display:inline !important;float:none;)승인자B%!\\\\\r\n\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)\\\\\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)\\\\\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)\\\\\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)\\\\\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)\\\\\r\n\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)\\\\\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)\\\\\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)\\\\\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)\\\\\r\n|(border-width:medium 0.5pt 0.5pt;border-style:none solid solid;color:black;text-align:center;width:7.6%)\\\\}]"
RH_M1_NOVER = RH_M1.replace(")1.0\r", ")~-\r").replace(")2.0%!", ")~-%!").replace(")3.0%!", ")~-%!")

RH_VER = RH_BEST.replace("|~-\n|2026~-10~-19", "|v2.0\n|2026~-10~-19")

TRACKERS = {  # id: (이름, {item id: (이름, 본문, 첨부)})
    "100": ("Review_HADS (우수사례·방법2)", {
        "1": ("Review results", "", ["VR report_HADS_CAN_260630.xlsx", "VR report_HADS_261019.xlsx", "VR report_HADS_261201.xlsx"]),
        "2": ("Revision history", RH_BEST, []),
    }),
    "200": ("회의록 (방법1)", {
        "3": ("2026-06-30 정기회의", "", []),
        "4": ("회의록_20261019", "", []),
        "5": ("Revision history", RH_BEST.replace("2026~-12~-01", "2026~-11~-11"), []),
    }),
    "300": ("Version 남음·날짜 없는 첨부", {
        "6": ("Review results", "", ["VR report_260630.xlsx", "VR report_final.xlsx"]),
        "7": ("Revision history", RH_VER, []),
    }),
    "400": ("RH 없음·하위 Tracker로 관리", {}),
    "401": ("하위 Tracker", {"8": ("Report 2026.06.30", "", [])}),
    "500": ("Item 없음", {"9": ("Revision history", RH_BEST, [])}),
    "600": ("날짜 없음", {"10": ("Test report", "", [])}),
    "700": ("Review_FSC (방법1 예시 1001 구조)", {
        "20": ("Review Results (2026-11-06)", "2026~-07~-22", []), "21": ("Review Report", "", []), "22": ("Review Check List", "", []),
        "23": ("Review Defect List", "", []),
        "30": ("Review Results (2026-07-22)", "2026~-07~-22", []), "31": ("Review Report", "", []), "32": ("Review Check List", "", []),
        "40": ("Review Results (2026-01-26)", "", []), "41": ("Review Report", "", []), "42": ("Review Check List", "", []),
        "50": ("Introduction", "Filling Guide", []), "51": ("Infomation", "작성지침", []),
        "52": ("Revision history", RH_M1, []),
    }),
    "800": ("방법1 예시에서 Version만 삭제", {
        "60": ("Review Results (2026-11-06)", "", []), "61": ("Review Report", "", []),
        "62": ("Review Results (2026-07-22)", "", []), "63": ("Review Results (2026-01-26)", "", []),
        "64": ("Introduction", "", []), "65": ("Revision history", RH_M1_NOVER, []),
    }),
    "950": ("Confirmation Measure_Hazard Analysis and Risk Assessment", {"90": ("[참고] Document view", "", ["1706795339789.png"])}),
    "900": ("하위 Item 날짜 없음", {"70": ("Review Results", "", []), "71": ("Review Report", "", [])}),
}
PARENT = {"21": "20", "22": "20", "23": "20", "31": "30", "32": "30", "41": "40", "42": "40", "61": "60", "71": "70"}
TREE = [{"text": "폴더", "isFolder": True, "children": [
    {"trackerId": 100}, {"trackerId": 200}, {"trackerId": 300},
    {"trackerId": 400, "children": [{"trackerId": 401}]}, {"trackerId": 500}, {"trackerId": 600},
    {"trackerId": 700}, {"trackerId": 800}, {"trackerId": 900}, {"trackerId": 950}]}]
ITEMS = {iid: (tid, v) for tid, (_, its) in TRACKERS.items() for iid, v in its.items()}


class FakeClient:
    def get_many(self, paths):
        return [self._one(p) for p in paths]

    def get(self, path):
        ok, v = self._one(path)
        if not ok:
            raise D.ApiError(v)
        return v

    def _one(self, p):
        p = p.split("?")[0] if "/trackers/tree" not in p else p
        if p.startswith("/api/v3/trackers/tree"):
            return True, TREE
        parts = p.strip("/").split("/")
        if parts[2] == "trackers":
            tid = parts[3]
            if tid not in TRACKERS:
                return False, "HTTP 404"
            if len(parts) == 4:
                return True, {"id": tid, "name": TRACKERS[tid][0], "project": {"id": 171}}
            refs = [{"id": i, "name": v[0]} for i, v in TRACKERS[tid][1].items()]
            return True, {"page": 1, "total": len(refs), "itemRefs": refs}
        if parts[2] == "items":
            tid, (name, desc, atts) = ITEMS[parts[3]]
            if len(parts) == 5:
                return True, [{"name": a} for a in atts]
            v = {"id": parts[3], "name": name, "description": desc, "descriptionFormat": "Wiki"}
            if parts[3] in PARENT:
                v["parent"] = {"id": int(PARENT[parts[3]]), "name": "부모"}
            return True, v
        return False, "HTTP 404"


class FakeSession:
    def fetch_text(self, url):
        return 404, "", url


CFG = {"codebeamer": {"base": "https://cb.example.com/cb"}, "confluence": {"base": "https://cf.example.com"},
       "date_control": {}}


def run(tid, path=None):
    ci = {"ciId": f"CI_{tid}", "category": "HWE.2", "ciName": TRACKERS.get(tid, ("x",))[0], "author": "a",
          "repository": "Codebeamer", "path": path or f"https://cb.example.com/cb/tracker/{tid}", "trackerId": "" if path else tid,
          "controlMethod": "Date"}
    k = D.repo_kind(ci, CFG)
    return dict(ci, kind=k, **D.check_ci(ci, k, FakeClient(), FakeSession(), CFG))


def main():
    fails = []

    def expect(name, got, want):
        mark = "✔" if got == want else "✖"
        print(f"{mark} {name}: {got} (기대 {want})")
        if got != want:
            fails.append(name)

    # 날짜 읽기
    for s, want in [("VR report_HADS_260630.xlsx", ["2026-06-30"]), ("2026-06-30 회의", ["2026-06-30"]),
                    ("회의록_20261019", ["2026-10-19"]), ("Report 2026.06.30", ["2026-06-30"]),
                    ("PRODUCT-A v2.0", []), ("VR report_final.xlsx", []), ("Item 123456", []), ("26-12-01 결과", ["2026-12-01"])]:
        expect(f"날짜 '{s}'", [d.isoformat() for d, _ in D.dates_in(s)], want)

    rs = {t: run(t) for t in ("100", "200", "300", "400", "500", "600", "700", "800", "900")}
    expect("우수사례 종합", rs["100"]["result"], "OK")
    expect("우수사례 방법", rs["100"]["method"], "방법 2 (첨부)")
    expect("우수사례 ② Version", rs["100"]["rh"]["result"], "OK")
    expect("우수사례 RH 행 수(빈 양식 행 제외)", len(rs["100"]["rh_rows"]), 3)
    expect("우수사례 ③ 날짜 대응", rs["100"]["match"]["result"], "OK")
    expect("방법1 ①", rs["200"]["manage"]["result"], "OK")
    expect("방법1 ③ (RH 2026-11-11 대응 Item 없음)", rs["200"]["match"]["result"], D.COND)
    expect("Version 남음 ② (허용)", rs["300"]["rh"]["result"], "OK")
    expect("날짜 없는 첨부 ①", rs["300"]["manage"]["result"], "NOK")
    expect("RH 없음 + 하위 Tracker 날짜 관리 종합", rs["400"]["result"], "OK")
    expect("RH 없음 ②", rs["400"]["rh"]["result"], D.NA)
    expect("관리 Item 없음 ①", rs["500"]["manage"]["result"], "NOK")
    expect("날짜 없음 ①", rs["600"]["result"], "NOK")
    expect("Tracker 없음", run("999")["result"], "NOK")
    # 방법 1 예시 (실측 1001 구조 — 버전만 지우면 완벽한 예시)
    m1 = rs["700"]
    expect("방법1 예시 관리 단위 수(최상위 Item만)", len(m1["units"]), 3)
    expect("방법1 예시 제외 Item", sorted(x["name"] for x in m1["excluded"]), ["Infomation", "Introduction"])
    expect("방법1 예시 ①", m1["manage"]["result"], "OK")
    expect("방법1 예시 방법", m1["method"], "방법 1 (제목)")
    expect("방법1 예시 RH 행 수", len(m1["rh_rows"]), 3)
    expect("방법1 예시 RH Version 값", [x["values"]["Version"] for x in m1["rh_rows"]], ["1.0", "2.0", "3.0"])
    expect("방법1 예시 RH Date", [x["values"]["Date"] for x in m1["rh_rows"]], ["2026-01-26", "2026-07-22", "2026-11-06"])
    expect("방법1 예시 ② (Version 있어도 OK)", m1["rh"]["result"], "OK")
    expect("방법1 예시 ③", m1["match"]["result"], "OK")
    expect("방법1 예시 종합", m1["result"], "OK")
    expect("Remark 제목·본문 날짜 다름", [x["id"] for x in m1["remarks"]], ["20"])
    expect("Remark는 판정 미반영 (①)", m1["manage"]["result"], "OK")
    expect("Version 삭제 후 종합", rs["800"]["result"], "OK")
    cm = run("950")
    expect("Tracker 이름 Confirmation Measure → 종합 N/A", cm["result"], D.NAPP)
    expect("하위 Item만 있고 날짜 없음", rs["900"]["result"], "NOK")
    expect("제외 판정 'Introduction'", D.is_excluded("Introduction", D.EXCLUDE_DEFAULT), True)
    expect("제외 판정 'Info Review 2026-01-01'", D.is_excluded("Information Review 2026-01-01", D.EXCLUDE_DEFAULT), False)
    expect("Confluence 경로", run("x", "https://cf.example.com/pages/1")["result"], "수동 확인")
    expect("N/A Confirmation Measure", bool(D.na_reason({"ciName": "Confirmation Measure_Hazard Analysis and Risk Assessment"}, D.NA_DEFAULT)), True)
    expect("N/A Tracker 이름만 해당", bool(D.na_reason({"ciName": "HARA 확인 보고서"}, D.NA_DEFAULT, "Confirmation Measure_HARA")), True)
    expect("N/A 아님", bool(D.na_reason({"ciName": "Review_Functional Safety Concept"}, D.NA_DEFAULT)), False)
    expect("Control Method 'Date'", D.is_date_control("Date", ["Date"]), True)
    expect("Control Method 'Version'", D.is_date_control("Version", ["Date"]), False)

    results = list(rs.values())
    na = {"ciId": "SYS1_07", "category": "SYS.1", "ciName": "Confirmation Measure_HARA", "author": "a", "path": "", "controlMethod": "Date",
          "manage": {"result": D.NAPP, "reason": "N/A"}, "rh": {"result": D.NA, "reason": ""}, "match": {"result": D.NA, "reason": ""},
          "result": D.NAPP, "tried": [], "units": [], "rh_rows": [], "rh_where": "", "rh_url": "", "scopes": "", "method": "",
          "excluded": [], "remarks": []}
    results.append(na)
    wb = D.build_workbook(results, {"실행 시각": "test"})
    out = Path(tempfile.gettempdir()) / "CL2_DateControl_test.xlsx"
    wb.save(out)
    expect("엑셀 탭", wb.sheetnames, ["요약", "Overview", "NOK", "확인 필요", "관리 단위", "Revision history", "Remark", "조회 기록", "실행정보"])
    print(f"\n엑셀: {out}")
    print(D.progress(46, 100, __import__("time").time() - 30))
    print("\n결과:", "전부 통과" if not fails else f"실패 {len(fails)}개: {fails}")
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
