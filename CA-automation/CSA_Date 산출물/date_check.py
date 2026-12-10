#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Date 관리 CI 점검 — 날짜별 형상물 관리 방법 준수 여부 (v1.2)

Control Method가 'Date'인 CI(산출물)는 Revision history의 Version으로 관리하지 않고 산출물마다 일자 기준으로 관리한다.
  방법 1: Revision history(Version 칸 비움) + 하위 Tracker Item 제목에 날짜
  방법 2: Revision history(Version 칸 비움) + 하위 Tracker Item에 날짜가 붙은 파일 첨부
CI마다 세 가지를 확인한다.
  ① 날짜별 관리: Revision history가 아닌 Item(관리 단위)마다 제목 또는 첨부 파일 이름에 날짜가 있는가
  ② Revision history: 표 기록 확인 (Version 값은 있어도 OK — 2026-12-10, RH 없으면 '-')
  ③ 날짜 대응(Claude 제안): Revision history Date마다 같은 날짜의 Item·첨부가 있는가 (없으면 Conditional OK)

흐름: Confluence 최신 CI list → Control Method = Date CI 선별 → Path in Repository Tracker(+하위 Tracker)
      → Item 목록·첨부 목록·Revision history 표 → 판정 → 엑셀(요약·Overview·NOK·확인 필요·관리 단위·Revision history·조회 기록·실행정보)

CL2_Revision_history와 별개 도구. 로그인·CI list·Wiki 표 읽기 코드는 CL2를 복사해 사용.
우수사례: codebeamer /cb/tracker/1002 (방법 2)
원칙: 읽기 전용(GET) · 조회 실패 = 확인불가 · 결과는 항상 새 파일

사용:   python date_check.py              # 전체
        python date_check.py --doctor     # 연결·판정 점검 (앞 3개 Tracker CI)
        python date_check.py --ci CI_ID   # 일부 CI만
"""
import argparse
import base64
import datetime as dt
import io
import json
import re
import sys
import time
from pathlib import Path

VERSION = "1.2"
HERE = Path(__file__).resolve().parent
STATE = HERE / "state"




def log(msg=""):
    print(time.strftime("%H:%M:%S"), msg, flush=True)


# =====================================================================
# 1. 판정 규칙 (순수 함수)
# =====================================================================
def norm(s):
    return re.sub(r"[^a-z0-9]", "", str(s or "").lower())


def category_of(v):
    """Category에서 detail을 뺀 단위 (예: 'SYS.2.1 System ...' → 'SYS.2')"""
    s = str(v or "").strip()
    m = re.search(r"([A-Za-z]{2,5})\s*\.?\s*(\d+)((?:\s*[&/,]\s*\d+)*)", s)
    if not m:
        return s or "(미분류)"
    extra = re.findall(r"\d+", m.group(3))  # 'HWE.3&4' → 'HWE.3&4' (detail '.1'은 버림)
    return f"{m.group(1).upper()}.{m.group(2)}" + "".join(f"&{e}" for e in extra)


def tracker_id_of(path):
    """Tracker 번호. Codebeamer Category(CMDB, /cb/category/번호)도 API상 Tracker라 같은 방식으로 읽는다 (실측 SWE6_03, 2026-11-24)"""
    m = re.search(r"/(?:tracker|category)/(\d+)", path or "")
    return m.group(1) if m else ""


def is_codebeamer(ci):
    return bool(re.search("codebeamer", ci["repository"], re.I)
                or re.search(r"codebeamer|/cb/tracker/", ci["path"], re.I))

# =====================================================================
# 1-1. 로그인 정보 (Windows 자격 증명 관리자 — 파일에 저장하지 않음)
# =====================================================================
def _load_common():
    """공통 로그인·서버 설정(automation/common_login.py): 같은 폴더 → 한 단계 위 폴더 (2026-12-10)"""
    for d in (HERE, HERE.parent):
        if (d / "common_login.py").exists():
            if str(d) not in sys.path:
                sys.path.insert(0, str(d))
            import common_login  # noqa: E402
            return common_login
    raise SystemExit("✖ common_login.py를 찾지 못했습니다. 이 도구 폴더 바로 위(automation 폴더)에 common_login.py가 있어야 합니다.")


_common = _load_common()
CRED_SERVICE = _common.COMMON_SERVICE
get_cred, set_login, clear_login = _common.get_cred, _common.set_login, _common.clear_login


# =====================================================================
# 2. CI list 읽기
# =====================================================================
COLS = {"category": "category", "ciId": "ciid", "trackerKey": "trackerkey", "ciName": "ciname",
        "author": "author", "repository": "repository", "path": "pathinrepository",
        "controlMethod": "controlmethod"}


def col_index(letter):
    n = 0
    for ch in letter.upper():
        n = n * 26 + ord(ch) - 64
    return n - 1


def _cellstr(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _formula_link(f):
    m = re.search(r'HYPERLINK\(\s*"([^"]+)"', str(f or ""), re.I)
    return m.group(1) if m else ""


def grid_openpyxl(xlsx_bytes):
    """일반 xlsx → [(시트명, 행 목록)] / 셀 = (값, 링크). 열 위치는 A열=0 기준."""
    from openpyxl import load_workbook
    wb_v = load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    wb_f = load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
    out = []
    for ws in wb_v.worksheets:
        wf = wb_f[ws.title]
        rows = []
        for r in ws.iter_rows():
            row = []
            for c in r:
                link = c.hyperlink.target if c.hyperlink and c.hyperlink.target else ""
                if not link:
                    link = _formula_link(wf.cell(row=c.row, column=c.column).value)
                row.append((_cellstr(c.value), link))
            rows.append(row)
        out.append((ws.title, rows))
    return out


def _as2d(v):
    if v is None:
        return ((None,),)
    if not isinstance(v, tuple):
        return ((v,),)
    return v


def grid_excel(path, visible=True, max_rows=5000, excel_factory=None):
    """DRM(Fasoo) 파일 → PC의 엑셀로 읽기 전용으로 열어 값·링크만 읽고 저장 없이 닫는다."""
    if excel_factory is None:
        import pythoncom
        import win32com.client as w32
        pythoncom.CoInitialize()
        excel_factory = lambda: w32.DispatchEx("Excel.Application")  # noqa: E731  사용자가 연 엑셀과 분리된 새 인스턴스
    xl = excel_factory()
    out = []
    wb = None
    try:
        xl.DisplayAlerts = False
        xl.Visible = visible
        wb = xl.Workbooks.Open(str(path), 0, True)  # UpdateLinks=0, ReadOnly=True
        for ws in wb.Worksheets:
            ur = ws.UsedRange
            r0, c0 = ur.Row, ur.Column
            nrows, ncols = ur.Rows.Count, ur.Columns.Count
            rng = ur if nrows <= max_rows else ws.Range(ws.Cells(r0, c0), ws.Cells(r0 + max_rows - 1, c0 + ncols - 1))
            vals, forms = _as2d(rng.Value), _as2d(rng.Formula)
            links = {}
            for h in ws.Hyperlinks:
                try:
                    links[(h.Range.Row, h.Range.Column)] = h.Address or ""
                except Exception:  # noqa
                    pass
            rows = []
            for i, vr in enumerate(vals):
                row = [("", "")] * (c0 - 1)
                for j, v in enumerate(vr):
                    link = links.get((r0 + i, c0 + j)) or _formula_link(forms[i][j] if i < len(forms) and j < len(forms[i]) else "")
                    row.append((_cellstr(v), link))
                rows.append(row)
            out.append((ws.Name, rows))
    finally:
        try:
            if wb is not None:
                wb.Close(False)  # 저장하지 않음
        finally:
            xl.Quit()
    return out


def is_drm(data):
    return not data[:2] == b"PK"


def read_ci_list(data, cfg, saved_path=None, excel_factory=None):
    if is_drm(data):
        head = data[:64].decode("latin-1", "replace")
        if saved_path is None:
            raise ValueError("DRM 파일인데 저장 경로가 없습니다.")
        kind = "Fasoo DRM" if ("DRMONE" in head or "Fasoo" in head) else "알 수 없는 형식"
        log(f"   CI list가 {kind} 파일 → PC의 엑셀로 읽기 전용으로 열어 읽습니다 (저장 안 함)")
        sheets = grid_excel(saved_path, visible=cfg.get("excel", {}).get("visible", True), excel_factory=excel_factory)
    else:
        sheets = grid_openpyxl(data)
    return ci_from_grid(sheets, cfg)


def ci_from_grid(sheets, cfg):
    c = cfg["ci_list"]
    for title, rows in sheets:
        hi = next((i for i, r in enumerate(rows[:60])
                   if {"ciid", "pathinrepository"} <= {norm(x[0]) for x in r}), None)
        if hi is None:
            continue
        h = [norm(x[0]) for x in rows[hi]]
        idx = {k: (h.index(v) if v in h else -1) for k, v in COLS.items()}
        missing = [k for k in ("category", "ciId", "ciName", "author", "path") if idx[k] < 0]
        if missing:
            raise ValueError(f"CI list 필수 열 없음: {missing}")
        pbl_h = norm(c.get("pbl_header", "PBL"))
        pbl = h.index(pbl_h) if pbl_h in h else col_index(c.get("pbl_fallback_column", "O"))
        pbl_label = rows[hi][pbl][0] if pbl < len(rows[hi]) and rows[hi][pbl][0] else f"({c.get('pbl_fallback_column', 'O')}열)"

        all_cis = []
        prev_cat = ""
        for r in rows[hi + 1:]:
            def g(j):
                return "" if j < 0 or j >= len(r) else r[j][0]
            ci = {k: g(idx[k]) for k in COLS}
            ci["pbl"] = g(pbl)
            if not (ci["ciId"] or ci["path"]):
                continue
            if "/tracker/" not in ci["path"]:
                j = idx["path"]
                if j < len(r) and r[j][1]:
                    ci["path"] = r[j][1]
            if ci["category"]:
                prev_cat = ci["category"]
            else:  # 병합 셀: 맨 윗줄에만 값이 있음 → 위 행 값 이어받기
                ci["category"] = prev_cat
            ci["category"] = category_of(ci["category"])
            ci["trackerId"] = tracker_id_of(ci["path"])
            all_cis.append(ci)
        cis = [x for x in all_cis if x["pbl"]] if c.get("pbl_only", True) else all_cis
        info = {"sheet": title, "total": len(all_cis), "pbl_column": str(pbl_label),
                "no_pbl": len(all_cis) - len(cis), "targets": len(cis)}
        return cis, info
    raise ValueError("CI ID와 Path in Repository 열이 있는 시트를 찾지 못했습니다.")

# =====================================================================
# 3. 조회 계층 (fetch_json: url 목록 → [{s,b}|{s,html}|{s:0,e}])
# =====================================================================
class NeedLogin(Exception):
    pass


class ApiError(Exception):
    pass


class Client:
    def __init__(self, fetch_json, base, batch=10, retry=3, sleep=time.sleep, relogin=None):
        self.fetch_json, self.base, self.batch, self.retry, self.sleep = fetch_json, base.rstrip("/"), batch, retry, sleep
        self.relogin = relogin

    def get_many(self, paths):
        """paths 순서대로 (ok, json|에러문구) 반환. 일시 오류는 재시도."""
        out = [None] * len(paths)
        pending = list(range(len(paths)))
        for attempt in range(self.retry + 1):
            nxt = []
            for k in range(0, len(pending), self.batch):
                chunk = pending[k:k + self.batch]
                urls = [self.base + paths[i] for i in chunk]
                res = self.fetch_json(urls)
                if self.relogin and any(r.get("html") or r.get("s") in (401, 403) for r in res):
                    log("   세션 만료 → 다시 로그인 후 이어서 진행")
                    self.relogin()
                    res = self.fetch_json(urls)
                for i, r in zip(chunk, res):
                    s = r.get("s", 0)
                    if r.get("html") or s in (401, 403):
                        raise NeedLogin(paths[i])
                    if "b" in r and 200 <= s < 300:
                        out[i] = (True, r["b"])
                    elif (s == 0 or s == 429 or s >= 500) and attempt < self.retry:
                        nxt.append(i)
                    else:
                        out[i] = (False, f"HTTP {s} {r.get('e', '')}".strip())
            if not nxt:
                break
            pending = nxt
            self.sleep(1.5 * (attempt + 1))
        return out

    def get(self, path):
        ok, v = self.get_many([path])[0]
        if not ok:
            raise ApiError(f"{v} — {path.split('?')[0]}")
        return v


# =====================================================================
# 5. 브라우저 세션 (Playwright, 로그인 재사용)
# =====================================================================
JS_FETCH = """async (urls) => Promise.all(urls.map(async u => {
  try {
    const r = await fetch(u, {credentials: 'include', headers: {Accept: 'application/json'}});
    const ct = r.headers.get('content-type') || '';
    if (!r.ok) return {s: r.status};
    if (!ct.includes('json')) return {s: r.status, html: true};
    return {s: r.status, b: await r.json()};
  } catch (e) { return {s: 0, e: String(e)}; }
}))"""

JS_BYTES = """async (u) => {
  const r = await fetch(u, {credentials: 'include'});
  if (!r.ok) return {s: r.status};
  const ct = r.headers.get('content-type') || '';
  if (ct.includes('text/html')) return {s: r.status, html: true};
  const b = new Uint8Array(await r.arrayBuffer());
  let bin = ''; for (let i = 0; i < b.length; i += 0x8000) bin += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000));
  return {s: r.status, b64: btoa(bin)};
}"""


def is_login_html(html, url=""):
    """로그인 화면인가: 비밀번호 입력칸이 있고, 주소나 폼이 로그인용 (전자서명 창 등의 비밀번호 칸과 구분)"""
    if not re.search(r"<input[^>]*type=[\"']?password", html or "", re.I):
        return False
    return bool(re.search(r"log_?in|signin|sso", url or "", re.I)
                or re.search(r"<form[^>]*action=[\"'][^\"']*(log_?in|signin|sso|j_security)", html or "", re.I)
                or len(html or "") < 30000)


JS_TEXT = """async (u) => {
  try {
    const r = await fetch(u, {credentials: 'include'});
    return {s: r.status, t: await r.text(), u: r.url};
  } catch (e) { return {s: 0, t: String(e), u: u}; }
}"""


class ServerUnreachable(Exception):
    """서버 접속 실패 — 사람이 읽을 안내를 담는다 (2026-12-10)"""


def explain_error(e, server=""):
    """흔한 오류 → 알아보기 쉬운 안내. 모르는 오류면 None."""
    m = str(e)
    who = f"{server} 서버" if server else "서버"
    if re.search(r"ERR_CONNECTION_TIMED_OUT|ERR_CONNECTION_REFUSED|ERR_CONNECTION_RESET|ERR_CONNECTION_CLOSED|"
                 r"ERR_ADDRESS_UNREACHABLE|ERR_NETWORK_CHANGED|ERR_INTERNET_DISCONNECTED|ERR_TIMED_OUT|"
                 r"Timeout \d+ms exceeded", m):
        return (f"{who}에 접속할 수 없습니다 (응답 없음).\n"
                "   → 브라우저(Chrome)에서 직접 열리는지 확인하세요. 브라우저에서도 안 열리면 서버 점검 또는 사내망·VPN 연결 문제입니다.\n"
                "   → 접속이 정상화된 뒤 다시 실행하세요. (도구 문제가 아닙니다)")
    if "ERR_NAME_NOT_RESOLVED" in m:
        return (f"{who} 주소를 찾을 수 없습니다.\n"
                "   → 사내망·VPN에 연결되어 있는지 확인하세요.\n"
                "   → 계속되면 config.json의 서버 주소가 맞는지 확인하세요.")
    if "ERR_CERT" in m:
        return (f"{who}의 보안 인증서 오류입니다.\n"
                "   → 브라우저에서 같은 경고가 나오는지 확인하고, 사내 IT 안내에 따라 인증서를 설치하세요.")
    if "Failed to fetch" in m or "NetworkError" in m:
        return (f"{who} 조회 중 연결이 끊겼습니다.\n"
                "   → 네트워크(사내망·VPN) 상태를 확인하고 다시 실행하세요.")
    if re.search(r"user data directory is already in use|ProcessSingleton|"
                 r"Target page, context or browser has been closed|Browser closed|browser has disconnected", m, re.I):
        return ("자동화용 브라우저 창이 닫혔거나, 이전 실행의 창이 아직 열려 있습니다.\n"
                "   → 열려 있는 자동화 Chrome 창을 모두 닫고 다시 실행하세요. 실행 중에는 그 창을 닫지 마세요.")
    if re.search(r"Executable doesn't exist|chrome.*not found|Chromium distribution 'chrome' is not found", m, re.I):
        return ("Chrome을 찾을 수 없습니다.\n"
                "   → PC에 Chrome이 설치되어 있는지 확인하고, setup.bat을 다시 실행하세요.")
    return None


class Session:
    def __init__(self, ctx, name, home_url, login_url="", interactive=True, cred=None):
        self.name, self.home, self.login_url, self.interactive, self.cred = name, home_url, login_url, interactive, cred
        self.page = ctx.new_page()
        try:
            self.page.goto(home_url, wait_until="domcontentloaded")
        except Exception as e:  # noqa
            msg = explain_error(e, name)
            if msg:
                raise ServerUnreachable(f"{msg}\n   (주소: {home_url})") from e
            raise

    def _eval(self, js, arg):
        """화면이 이동 중이면(로그인 직후 리다이렉트 등) 안정될 때까지 기다렸다 재시도"""
        last = None
        for attempt in range(8):
            try:
                return self.page.evaluate(js, arg)
            except Exception as e:  # noqa
                msg = str(e)
                if not re.search(r"context was destroyed|navigat|Target closed|frame was detached", msg, re.I):
                    raise
                last = e
                try:
                    self.page.wait_for_load_state("load", timeout=15000)
                except Exception:  # noqa
                    pass
                time.sleep(1 + attempt)
        raise ApiError(f"{self.name} 화면이 계속 이동 중이라 조회하지 못했습니다 ({last})")

    def pin(self, url):
        """조회 전용 탭: 스스로 이동하지 않는 같은 사이트 주소에 고정 (화면 스크립트의 리다이렉트 영향 제거)"""
        try:
            self.page.goto(url, wait_until="load")
        except Exception:  # noqa
            pass

    def fetch_json(self, urls):
        return self._eval(JS_FETCH, urls)

    def fetch_text(self, url):
        """화면(HTML) 그대로 받기 — Baseline 목록·속성 화면 해석용. 반환 (HTTP 코드, 본문, 최종 주소)
        실측(2026-11-24): API는 로그인 상태인데 화면 요청만 로그인 화면이 오는 경우가 있음
        → 새 탭에서 주소를 직접 열고, 로그인 화면이면 저장된 ID/PW로 로그인한 뒤 다시 연다."""
        r = self._eval(JS_TEXT, url)
        s, t, u = r.get("s", 0), r.get("t", ""), r.get("u", url)
        if s != 200 or not is_login_html(t, u):
            return s, t, u
        log(f"   {self.name} 화면 요청에 로그인 화면이 와서 브라우저로 직접 열어 다시 시도합니다")
        pg = self.page.context.new_page()
        try:
            pg.goto(url, wait_until="load")
            html, final = pg.content(), pg.url
            if is_login_html(html, final) and self.cred:
                log(f"   {self.name} 화면 다시 로그인 ({self.cred[0]})")
                for lu in [x for x in (self.login_url, url) if x]:
                    if self._fill_login(lu, pg):
                        break
                pg.goto(url, wait_until="load")
                html, final = pg.content(), pg.url
            return (401 if is_login_html(html, final) else 200), html, final
        except Exception as e:  # noqa
            return 0, str(e), url
        finally:
            pg.close()

    def fetch_bytes(self, url):
        r = self._eval(JS_BYTES, url)
        if r.get("html") or r.get("s") in (401, 403):
            raise NeedLogin(url)
        if "b64" not in r:
            raise ApiError(f"다운로드 실패 HTTP {r.get('s')}")
        return base64.b64decode(r["b64"])

    def _fill_login(self, url, page=None):
        page = page or self.page
        page.goto(url, wait_until="domcontentloaded")
        pwd = page.locator("input[type=password]").first
        try:
            pwd.wait_for(state="visible", timeout=10000)
        except Exception:  # noqa
            return False
        form = pwd.locator("xpath=ancestor::form[1]")
        scope = form if form.count() else page
        users = scope.locator("input[type=text], input[type=email], input:not([type])")
        user_box = next((users.nth(i) for i in range(users.count()) if users.nth(i).is_visible()), None)
        if user_box is None:
            return False
        user_box.fill(self.cred[0])
        pwd.fill(self.cred[1])
        pwd.press("Enter")
        try:
            page.wait_for_load_state("load", timeout=30000)
        except Exception:  # noqa
            pass
        time.sleep(1.5)
        return True

    def auto_login(self):
        """저장된 ID/PW로 로그인 화면을 채운다. 로그인 주소에 입력칸이 없으면 첫 화면에서 다시 찾음."""
        if not self.cred:
            return False
        log(f"   {self.name} 자동 로그인 ({self.cred[0]})")
        for url in [u for u in (self.login_url, self.home) if u]:
            if self._fill_login(url):
                return True
        log(f"   ⚠ {self.name} 로그인 입력칸을 찾지 못했습니다")
        return False

    def ensure_login(self, base, probe, logged_in):
        """probe 응답으로 로그인 여부 판단. 미로그인 → 자동 로그인(저장된 ID/PW) → 안 되면 창에서 직접 로그인."""
        last = None
        auto_tries = 0
        for attempt in range(5):
            r = self.fetch_json([base + probe])[0]
            last = r
            if "b" in r and logged_in(r["b"]):
                return
            need = r.get("html") or r.get("s") in (401, 403, 404) or ("b" in r)
            if not need:
                raise ApiError(f"{self.name} 접속 실패 HTTP {r.get('s')} {r.get('e', '')} — {base + probe}")
            if self.cred and auto_tries < 2:
                auto_tries += 1
                if self.auto_login():
                    continue
            if self.cred and auto_tries >= 2:
                log(f"   ⚠ {self.name} 자동 로그인 실패 — ID/PW가 바뀌었다면 automation 폴더의 set_login.bat을 다시 실행하세요")
            if not self.interactive:
                raise NeedLogin(self.name)
            self.page.bring_to_front()
            if attempt:
                log(f"   아직 로그인이 확인되지 않습니다 (HTTP {r.get('s')}).")
            log(f"▶ 브라우저 창에서 {self.name}에 로그인한 뒤, 이 검은 창으로 돌아와 Enter를 누르세요.")
            input()
            if self.page.url.startswith(base):
                self.page.reload(wait_until="domcontentloaded")
            else:
                self.page.goto(self.home, wait_until="domcontentloaded")
        raise ApiError(f"{self.name} 로그인 확인 실패 (마지막 응답 HTTP {last.get('s')}) — {base + probe}")


def latest_xlsx(attachments, base):
    rows = []
    for a in attachments.get("results", []):
        if not re.search(r"\.xls[xm]$", a.get("title", ""), re.I):
            continue
        when = (a.get("version") or {}).get("when", "")
        try:
            ts = dt.datetime.fromisoformat(when.replace("Z", "+00:00")).timestamp()
        except ValueError:
            ts = 0
        link_base = (attachments.get("_links") or {}).get("base") or base
        rows.append({"title": a["title"], "when": when, "ts": ts,
                     "by": ((a.get("version") or {}).get("by") or {}).get("displayName", ""),
                     "url": link_base + (a.get("_links") or {}).get("download", "")})
    rows.sort(key=lambda x: -x["ts"])
    return rows


from html.parser import HTMLParser  # noqa: E402


class _Tables(HTMLParser):
    """HTML의 표를 (표 번호, 행 목록)으로 모은다. 중첩 표는 가장 안쪽 표에 행을 넣는다.
    각 행 = {"cells": [셀 텍스트], "links": [(href, 텍스트)]}"""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables, self.stack, self.row, self.cell, self.a = [], [], None, None, None

    def handle_starttag(self, tag, attrs):
        at = dict(attrs)
        if tag == "table":
            self.tables.append([])
            self.stack.append(len(self.tables) - 1)
        elif tag == "tr":
            self.row = {"cells": [], "links": [], "table": self.stack[-1] if self.stack else None}
        elif tag in ("td", "th") and self.row is not None:
            self.cell = []
        elif tag == "a":
            self.a = [at.get("href", ""), []]
        elif tag == "br" and self.cell is not None:
            self.cell.append(" ")

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self.row is not None and self.cell is not None:
            txt = re.sub(r"\s+", " ", "".join(self.cell)).strip()
            self.row["cells"].append(re.sub(r"\s+([_)\]])", r"\1", txt))  # 줄바꿈(<br>) 뒤 '_ADCU50' 앞 공백 제거
            self.cell = None
        elif tag == "tr" and self.row is not None:
            if self.row["table"] is not None and (self.row["cells"] or self.row["links"]):
                self.tables[self.row["table"]].append(self.row)
            self.row = None
        elif tag == "table" and self.stack:
            self.stack.pop()
        elif tag == "a" and self.a is not None:
            if self.row is not None:
                self.row["links"].append((self.a[0], re.sub(r"\s+", " ", "".join(self.a[1])).strip()))
            self.a = None

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(data)
        if self.a is not None:
            self.a[1].append(data)


def html_tables(html):
    p = _Tables()
    try:
        p.feed(html or "")
    except Exception:  # noqa  깨진 HTML — 읽은 데까지 사용
        pass
    return p.tables


def _wiki_clean(s):
    s = re.sub(r"\[([^\]|]*)\|[^\]]*\]", r"\1", s)   # [표시|링크] → 표시
    s = re.sub(r"\[([^\]]*)\]", r"\1", s)
    s = re.sub(r"(\*|__|'{2,3}|~~)", "", s)
    return re.sub(r"\s+", " ", s).strip()



# =====================================================================
# 저장소 종류
# =====================================================================
def repo_kind(ci, cfg):
    path, repo = ci.get("path", ""), ci.get("repository", "")
    conf_host = re.sub(r"https?://([^/]+).*", r"\1", cfg["confluence"]["base"])
    cb_host = re.sub(r"https?://([^/]+).*", r"\1", cfg["codebeamer"]["base"])
    if ci.get("trackerId"):
        return "cb_tracker"
    if re.match(r"https?://", path or ""):
        if cb_host and cb_host in path:
            return "cb_page"
        if conf_host and conf_host in path:
            return "confluence"
    if re.search("codebeamer", repo, re.I):
        return "cb_page" if path else "none"
    if re.search("confluence", repo, re.I):
        return "confluence" if path else "none"
    return "other" if path else "none"


_TREES = {}


def _tid(n):
    if not isinstance(n, dict) or n.get("isFolder"):
        return None
    t = n.get("trackerId") or (n.get("tracker") or {}).get("id")
    return str(t) if t is not None else None


def _tname(n):
    return str(n.get("text") or n.get("name") or (n.get("tracker") or {}).get("name") or "")


def _kids(n):
    return (n.get("children") or n.get("nodes") or []) if isinstance(n, dict) else []


def tracker_tree(cl, pid):
    """프로젝트 Tracker 트리 (실패 시 None). 한 번 받으면 이번 실행 동안 재사용"""
    if pid not in _TREES:
        try:
            r = cl.get(f"/api/v3/trackers/tree?projectId={pid}")
            _TREES[pid] = r if isinstance(r, list) else (r.get("children") or r.get("nodes") or r.get("items") or [r])
            try:  # 실제 트리 구조 확인용 (프로젝트 구조만, 개인정보 없음)
                (STATE / "debug").mkdir(parents=True, exist_ok=True)
                (STATE / "debug" / f"tracker_tree_{pid}.json").write_text(json.dumps(r, ensure_ascii=False, indent=1), encoding="utf-8")
            except Exception:  # noqa
                pass
        except ApiError:
            _TREES[pid] = None
    return _TREES[pid]


def project_trackers(cl, pid):
    """프로젝트의 Tracker 이름 목록 [(id, 이름)] — 이름이 다른 위치에서 관리되는지 찾을 때 사용"""
    nodes = tracker_tree(cl, pid)
    if nodes is None:
        return None
    out = []

    def walk(ns):
        for n in ns or []:
            if _tid(n):
                out.append((_tid(n), _tname(n) or tracker_name(cl, _tid(n))))
            walk(_kids(n))
    walk(nodes)
    return out


def tracker_ancestors(cl, pid, tid):
    """등록 Tracker 위의 노드들 [(id, 이름)] — 가까운 상위부터 트리 최상단까지.
    실측(2026-11-24): API 트리에서는 화면상 상위 Tracker(예: 'System Qualification Test Specfication_ADCU50')가
    Tracker가 아닌 폴더처럼 표시될 수 있음 → 노드 종류와 무관하게 모든 상위 노드의 이름을 비교 대상으로 쓴다.
    트리를 못 읽으면 None, 트리에서 못 찾으면 []"""
    nodes = tracker_tree(cl, pid)
    if nodes is None:
        return None

    def find(ns, path):
        for n in ns or []:
            if not isinstance(n, dict):
                continue
            p2 = path + [n]
            if _tid(n) == str(tid) or (str(n.get("id", "")) == str(tid) and not n.get("isFolder")):
                return p2
            got = find(_kids(n), p2)
            if got:
                return got
        return None
    path = find(nodes, []) or []
    out = []
    for n in reversed(path[:-1]):
        t, name = _tid(n), _tname(n)
        if t and not name:  # 실측: 트리의 Tracker 노드에는 이름 없이 trackerId만 있음 → Tracker 정보로 이름 조회
            name = tracker_name(cl, t)
        if name:
            out.append((t or "폴더", name))
    return out


_TNAMES = {}


def tracker_name(cl, tid):
    if tid not in _TNAMES:
        ok, v = cl.get_many([f"/api/v3/trackers/{tid}"])[0]
        _TNAMES[tid] = (v.get("name") or "") if ok and isinstance(v, dict) else ""
    return _TNAMES[tid]


# =====================================================================
# Revision history 표 읽기 (CL2와 같은 코드) (Wiki 표 / HTML 표)
# =====================================================================
COND = "Conditional OK"
UNK = "확인불가"
FIELDS = ("Version", "Date", "Description", "Author", "Approver")
# 헤더 이름 → 필드 (소문자·영문/숫자/한글만 남긴 값으로 비교)
SYNONYMS = {
    "Version": ("version", "ver", "rev", "revision", "버전", "개정번호", "revno"),
    "Date": ("date", "일자", "날짜", "작성일", "개정일", "변경일", "revisiondate"),
    "Description": ("description", "desc", "내용", "설명", "변경내용", "개정내용", "changes", "change", "changedescription", "remark", "remarks"),
    "Author": ("author", "작성자", "writer", "editor", "createdby"),
    "Approver": ("approver", "승인자", "approvedby", "approval", "승인"),
}


def hkey(s):
    return re.sub(r"[^0-9a-z가-힣]", "", str(s or "").lower())


AUTHOR_APPROVER = "Author+Approver"


def field_of(header):
    k = hkey(header)
    if not k:
        return None
    # 'Author (Approver)'처럼 한 열에 둘 다 (사용자 확인 HWE4_03, 2026-11-24)
    if any(x in k for x in ("author", "작성자")) and any(x in k for x in ("approver", "승인자", "approval")):
        return AUTHOR_APPROVER
    for f, syn in SYNONYMS.items():
        if k in syn:
            return f
    for f, syn in SYNONYMS.items():  # 'Version No.', 'Date (YYYY-MM-DD)' 등
        if any(k.startswith(x) for x in syn if len(x) >= 4):
            return f
    return None


def _protect(s):
    """[링크|주소], [{Plugin ...}], {{...}} 안의 '|'는 칸 구분이 아님 → 임시 문자로 바꿈"""
    out, depth = [], 0
    for ch in s:
        if ch in "[{":
            depth += 1
        elif ch in "]}" and depth:
            depth -= 1
        out.append("\x00" if ch == "|" and depth else ch)
    return "".join(out)


def _strip_styles(s):
    """%%(css)글자%! 스타일 표기 제거 — css 안의 rgb(…) 괄호까지 짝 맞춰 지움"""
    while True:
        i = s.find("%%(")
        if i < 0:
            break
        depth, j = 0, i + 2
        while j < len(s):
            depth += s[j] == "("
            depth -= s[j] == ")"
            j += 1
            if depth == 0:
                break
        s = s[:i] + s[j:]
    return s.replace("%!", "").replace("/%", "")


def _wclean(s):
    s = _strip_styles(s.replace("\x00", "|")).replace("\\\\", "\n")
    s = re.sub(r"\[\{[^\]]*\}\]", "", s)              # 플러그인 호출
    s = re.sub(r"\[([^\]|]*)\|[^\]]*\]", r"\1", s)    # [표시|링크] → 표시
    s = re.sub(r"\[([^\]]*)\]", r"\1", s)
    s = re.sub(r"(\*\*|__|'{2,3}|~~|%%[\w-]*|/%)", "", s)
    return "\n".join(re.sub(r"[ \t]+", " ", x).strip() for x in s.split("\n")).strip()


def wiki_tables(text):
    """Codebeamer Wiki(JSPWiki) 표 → [[셀 목록]] 목록.
    헤더 행 '||a||b||', 일반 행 '|a|b|' (일반 행의 '||'는 빈칸). 표 다음 줄이 '|'로 시작하지 않으면 앞 칸에 이어 붙임(여러 줄 셀)."""
    tables, cur = [], None
    for raw in str(text or "").replace("\r\n", "\n").split("\n"):
        line = raw.rstrip()
        st = line.lstrip()
        if st.startswith("|"):
            p = _protect(st)
            if p.startswith("||"):
                cells = p[2:].split("||")
            else:
                cells = p[1:].split("|")
            if cells and cells[-1].strip() == "" and p.rstrip().endswith("|"):
                cells = cells[:-1]
            cells = [_wclean(c.lstrip("|")) for c in cells]
            if cur is None:
                cur = []
                tables.append(cur)
            cur.append(cells)
        elif cur is not None and st and not re.match(r"^(!{1,3}|----|\[\{|\}\]|<)", st):
            if cur[-1]:
                cur[-1][-1] = (cur[-1][-1] + "\n" + _wclean(_protect(st))).strip()
        else:
            cur = None
    return tables


def _plugin_cell(s):
    """[{Table}] 셀: 앞의 '(스타일)' 제거, '~' 이스케이프 해제"""
    s = s.strip()
    if s.startswith("("):
        depth = 0
        for i, ch in enumerate(s):
            depth += ch == "("
            depth -= ch == ")"
            if depth == 0:
                s = s[i + 1:]
                break
    s = re.sub(r"~(.)", lambda m: chr(0xF0000 + ord(m.group(1))), s, flags=re.S)  # 이스케이프 글자는 표기 해석에서 빼 둠
    s = re.sub(r"\n{2,}", "\n", _wclean(_protect(s)))
    return re.sub("[\U000F0000-\U000FFFFF]", lambda m: chr(ord(m.group()) - 0xF0000), s)


def plugin_table(body):
    """Codebeamer [{Table ...}] 플러그인 표 (실측 2026-11-24): 셀마다 한 줄 '|(스타일)값', 행은 빈 줄로 구분.
    '|'로 시작하지 않는 줄은 앞 셀에 이어 붙임(여러 줄 셀)"""
    rows, cur = [], None
    for line in body.split("\n"):
        st = line.strip()
        if not st:
            if cur:
                rows.append(cur)
            cur = None
            continue
        if st.startswith("|"):
            cur = cur if cur is not None else []
            cur.append(st.lstrip("|"))
        elif cur:
            cur[-1] += "\n" + st
    if cur:
        rows.append(cur)
    return [[_plugin_cell(c) for c in r] for r in rows]


def wiki_tables_all(text):
    """Wiki 본문의 표 전부 — [{Table}] 플러그인 표와 일반 '|' 표를 나온 순서대로"""
    text = str(text or "").replace("\r\n", "\n")
    out, pos = [], 0
    for m in re.finditer(r"\[\{Table[^\n]*\n(.*?)\}\]", text, re.S):
        out += wiki_tables(text[pos:m.start()])
        t = plugin_table(m.group(1))
        if t:
            out.append(t)
        pos = m.end()
    return out + wiki_tables(text[pos:])


class _Grid(HTMLParser):
    """HTML 표 → 행렬. rowspan·colspan(병합 셀)을 펼쳐 아래 행·옆 칸에 같은 값을 채운다. 중첩 표는 따로."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables, self.stack = [], []

    def handle_starttag(self, tag, attrs):
        at = dict(attrs)
        if tag == "table":
            self.stack.append({"rows": [], "row": None, "cell": None})
        elif not self.stack:
            return
        t = self.stack[-1]
        if tag == "tr":
            t["row"] = []
        elif tag in ("td", "th") and t["row"] is not None:
            def num(k):
                try:
                    return max(1, int(re.sub(r"\D", "", at.get(k) or "1") or 1))
                except ValueError:
                    return 1
            t["cell"] = {"txt": [], "rs": num("rowspan"), "cs": num("colspan")}
        elif tag in ("br", "p", "div", "li") and t["cell"] is not None:
            t["cell"]["txt"].append("\n")

    def handle_endtag(self, tag):
        if not self.stack:
            return
        t = self.stack[-1]
        if tag in ("td", "th") and t["cell"] is not None and t["row"] is not None:
            c = t["cell"]
            txt = "\n".join(re.sub(r"[ \t\xa0]+", " ", x).strip() for x in "".join(c["txt"]).split("\n"))
            t["row"].append((re.sub(r"\n{2,}", "\n", txt).strip(), c["rs"], c["cs"]))
            t["cell"] = None
        elif tag == "tr" and t["row"] is not None:
            t["rows"].append(t["row"])
            t["row"] = None
        elif tag == "table":
            self.stack.pop()
            self.tables.append(_expand(t["rows"]))

    def handle_data(self, data):
        if self.stack and self.stack[-1]["cell"] is not None:
            self.stack[-1]["cell"]["txt"].append(data)


def _expand(rows):
    grid, carry = [], {}  # carry[열] = (값, 남은 행 수)
    for r in rows:
        out, j = [], 0
        cells = list(r)
        while cells or any(k >= j for k in carry):
            if j in carry:
                v, n = carry[j]
                out.append(v)
                carry[j] = (v, n - 1)
                if n - 1 <= 0:
                    del carry[j]
                j += 1
                continue
            if not cells:
                break
            v, rs, cs = cells.pop(0)
            for k in range(cs):
                out.append(v)
                if rs > 1:
                    carry[j + k] = (v, rs - 1)
            j += cs
        if any(x for x in out):
            grid.append(out)
    return grid


def html_grid(html):
    p = _Grid()
    try:
        p.feed(html or "")
    except Exception:  # noqa  깨진 HTML — 읽은 데까지
        pass
    return [t for t in p.tables if t]


def any_tables(text):
    """본문이 HTML이면 HTML 표(병합 셀 펼침), 아니면 Wiki 표([{Table}] 플러그인 포함)"""
    if re.search(r"<t[dhr][\s>]", str(text or ""), re.I):
        return html_grid(text)
    return wiki_tables_all(text)


def find_rh_table(tables):
    """Revision history 표 고르기: 헤더 행(표의 앞 3행 안)에서 Version 열이 있고 필수 열이 가장 많이 맞는 표.
    반환 None 또는 {"cols": {필드: 열 번호}, "header": [...], "rows": [[...]], "missing": [필드], "table": 번호}"""
    best = None
    for ti, t in enumerate(tables):
        for hi, row in enumerate(t[:3]):
            cols = {}
            for j, c in enumerate(row):
                f = field_of(c)
                if f == AUTHOR_APPROVER:
                    cols.setdefault("Author", j)
                    cols.setdefault("Approver", j)
                elif f and f not in cols:
                    cols[f] = j
            if "Version" not in cols or len(cols) < 2:
                continue
            score = (len(cols), -ti)
            ncand = (best[1]["candidates"] if best else 0) + 1
            if best:
                best[1]["candidates"] = ncand
            if best is None or score > best[0]:
                best = (score, {"cols": cols, "header": row, "rows": t[hi + 1:], "table": ti,
                                "missing": [f for f in FIELDS if f not in cols], "candidates": ncand,
                                "combined": cols.get("Author") is not None and cols.get("Author") == cols.get("Approver")})
            break
    return best[1] if best else None




# =====================================================================
# Revision history Item 찾기·표 읽기 (CL2와 같은 방식)
# =====================================================================
def is_rh_name(name, keys):
    k = hkey(name)
    return not dates_in(name) and any(hkey(x) and hkey(x) == k for x in keys) or (
        not dates_in(name) and any(len(hkey(x)) >= 8 and hkey(x) in k for x in keys))


def tracker_items(cl, tid, page_size=500, max_pages=200):
    """Tracker의 Item 목록 [(id, 이름)] — 페이지 단위로 전부"""
    out, page = [], 1
    while page <= max_pages:
        v = cl.get(f"/api/v3/trackers/{tid}/items?page={page}&pageSize={page_size}")
        refs = (v.get("itemRefs") or v.get("items") or []) if isinstance(v, dict) else (v or [])
        out += [(str(x.get("id")), x.get("name") or "") for x in refs if isinstance(x, dict)]
        total = v.get("total") if isinstance(v, dict) else None
        if not refs or len(refs) < page_size or (total is not None and len(out) >= total):
            break
        page += 1
    return out


def is_template(name):
    return bool(re.search(r"template|템플릿|양식", str(name or ""), re.I))


def pick_rh_item(items, keys):
    """이름이 Revision history인 Item. 문서 이력 우선(이름에 template·템플릿·양식이 든 Item은 뒤로, 사용자 결정 2026-11-24),
    그다음 정확히 'Revision history'인 것. 여럿이면 첫 번째 + 나머지는 근거에 남김"""
    hits = [(i, n) for i, n in items if is_rh_name(n, keys)]
    hits.sort(key=lambda x: (is_template(x[1]), hkey(x[1]) not in {hkey(k) for k in keys}, len(x[1])))
    return hits


def read_item_tables(ccb, cbs, cb_base, iid, log_tried, debug=None):
    """Item 본문(description)에서 표 → 없으면 Item 화면에서 표. 반환 (표 목록, 출처)"""
    ok, v = ccb.get_many([f"/api/v3/items/{iid}"])[0]
    if not ok:
        raise ApiError(f"Item {iid} 조회 실패 ({v})")
    if debug is not None:
        debug.append((f"rh_item_{iid}.json", json.dumps(v, ensure_ascii=False, indent=1)))
    desc = v.get("description") or ""
    fmt = v.get("descriptionFormat") or ""
    tables = any_tables(desc)
    t = find_rh_table(tables)
    log_tried(f"Item {iid} 본문({fmt or '형식 미상'}, {len(desc)}자) → 표 {len(tables)}개{', Revision history 표 있음' if t else ''}")
    if t:
        log_tried(f"선택한 표 헤더: {t['header']} (Version 열 있는 표 {t['candidates']}개 중 필수 열이 가장 많은 것)")
        return t, f"Item 본문({fmt or 'Wiki'})"
    url = f"{cb_base}/issue/{iid}"
    s, html, final = cbs.fetch_text(url)
    if debug is not None:
        debug.append((f"rh_item_{iid}.html", html or ""))
    if s == 200 and not is_login_html(html, final):
        tables = any_tables(html)
        t = find_rh_table(tables)
        log_tried(f"Item {iid} 화면 → 표 {len(tables)}개{', Revision history 표 있음' if t else ''}")
        if t:
            log_tried(f"선택한 표 헤더: {t['header']} (Version 열 있는 표 {t['candidates']}개 중 필수 열이 가장 많은 것)")
            return t, "Item 화면"
        return None, "본문·화면 모두 표 없음"
    log_tried(f"Item {iid} 화면 조회 실패 (HTTP {s})")
    return None, f"본문에 표 없음, 화면 조회 실패(HTTP {s})"



# =====================================================================
# D-1. 날짜 읽기 (제목·첨부 파일명)
# =====================================================================
COND = "Conditional OK"
UNK = "확인불가"
NA = "-"
NAPP = "N/A"
RANK = {NAPP: -2, NA: -1, "OK": 0, COND: 1, "확인 필요": 2, "수동 확인": 2, UNK: 3, "NOK": 4}


def worst(*rs):
    rs = [r for r in rs if r]
    return max(rs, key=lambda r: RANK.get(r, 0)) if rs else NA


# 8자리(YYYY MM DD, 구분자 - . _ / 공백 또는 없음) 먼저, 그다음 6자리(YYMMDD, YY-MM-DD)
_D8 = re.compile(r"(?<!\d)(20\d{2})([-._/ ]?)(0[1-9]|1[0-2])\2(0[1-9]|[12]\d|3[01])(?!\d)")
_D6 = re.compile(r"(?<!\d)(\d{2})([-._]?)(0[1-9]|1[0-2])\2(0[1-9]|[12]\d|3[01])(?!\d)")


def dates_in(text, yy_min=15, yy_max=40):
    """문자열 속 날짜 전부 [(date, 원문)]. '날짜로 읽히면 모두 OK' (사용자 결정 2026-12-09):
    YYYY-MM-DD · YYYYMMDD · YYYY.MM.DD · YYYY_MM_DD · YYMMDD · YY-MM-DD 등.
    6자리는 오인을 줄이려 연도 2015~2040만 날짜로 본다 (config date_control.yy_range)."""
    s = str(text or "")
    out, masked = [], s
    for m in _D8.finditer(s):
        try:
            out.append((dt.date(int(m.group(1)), int(m.group(3)), int(m.group(4))), m.group(0), m.start()))
            masked = masked[:m.start()] + "#" * len(m.group(0)) + masked[m.end():]
        except ValueError:
            pass
    for m in _D6.finditer(masked):
        yy = int(m.group(1))
        if not (yy_min <= yy <= yy_max):
            continue
        try:
            out.append((dt.date(2000 + yy, int(m.group(3)), int(m.group(4))), m.group(0), m.start()))
        except ValueError:
            pass
    out.sort(key=lambda x: x[2])
    return [(d, raw) for d, raw, _ in out]


def parse_cell_date(s):
    """Revision history Date 칸 → date (없으면 None)"""
    got = dates_in(s, 0, 99)
    return got[0][0] if got else None


EMPTY_VERSION = {"", "-", "–", "—", "_", "n/a", "na", "none", "/", "x"}


def is_empty_version(v):
    return str(v or "").strip().lower() in EMPTY_VERSION


EXCLUDE_DEFAULT = ["Introduction", "Information", "Infomation", "Filling Guide", "작성지침", "작성 지침"]


def is_excluded(name, keys):
    """안내·작성지침 Item (실측 1001: 'Introduction'(Filling Guide), 'Infomation'(작성지침)) — 관리 단위에서 제외"""
    k = hkey(name)
    return not dates_in(name) and any(hkey(x) and hkey(x) == k for x in keys) or (
        not dates_in(name) and any(len(hkey(x)) >= 8 and hkey(x) in k for x in keys))


NA_DEFAULT = ["Confirmation Measure"]


def na_reason(ci, keys, tracker_name=""):
    """CI name(또는 Path의 Tracker 이름)에 키워드가 든 CI = N/A
    (사용자 결정 2026-12-09: Confirmation Measure는 Tracker에 모아 보관 → 확인 절차 분리).
    실측(2026-12-09 doctor): SYS1_07은 CI list CI name에는 키워드가 없고 Tracker 이름
    'Confirmation Measure_Hazard Analysis and Risk Assessment'에만 있어 Tracker 이름도 본다."""
    hkeys = [(x, hkey(x)) for x in keys if hkey(x)]
    for label, val in (("CI name", ci.get("ciName")), ("Tracker Key", ci.get("trackerKey")), ("Tracker 이름", tracker_name)):
        k = hkey(val)
        hit = next((x for x, hx in hkeys if hx in k), None)
        if hit:
            return f"{label}에 '{hit}' 포함 — 별도 확인 절차 대상, 이 점검에서는 판정하지 않음 (date_control.na_ci_name_keywords)"
    return ""


def is_date_control(v, values):
    k = norm(v)
    return bool(k) and any(norm(x) and norm(x) in k for x in values)


# =====================================================================
# D-2. 관리 단위(하위 Tracker의 Item) 판정
# =====================================================================
def judge_unit(name, attachments, yy, child_titles=()):
    """관리 단위 하나 (Revision history가 아닌 Item).
    방법 1: Item 제목에 날짜 → OK
    방법 2: 제목에 날짜가 없으면 첨부 파일 이름에 날짜 → 모든 첨부에 날짜 OK / 날짜 없는 첨부 있음 NOK
    제목·첨부 모두 날짜 없음 = NOK. (하위 Item만 있을 때) 하위 Item 제목이 모두 날짜면 방법 1 OK.
    attachments = 이 Item과 하위 Item의 첨부 전부"""
    td = dates_in(name, *yy)
    dated, undated = [], []
    for a in attachments:
        (dated if dates_in(a, *yy) else undated).append(a)
    u = {"title_dates": [raw for _, raw in td], "dates": [d for d, _ in td], "dated": dated, "undated": undated}
    for a in dated:
        u["dates"] += [d for d, _ in dates_in(a, *yy)]
    if td:
        u.update(method="방법 1 (제목)", result="OK", reason=f"제목에 날짜 {', '.join(u['title_dates'])}")
        return u
    if attachments and not undated:
        u.update(method="방법 2 (첨부)", result="OK", reason=f"첨부 {len(dated)}개 모두 파일명에 날짜")
        return u
    if attachments:
        u.update(method="방법 2 (첨부)", result="NOK",
                 reason=f"첨부 {len(attachments)}개 중 {len(undated)}개 파일명에 날짜 없음: {', '.join(undated[:5])}"
                        + (" …" if len(undated) > 5 else ""))
        return u
    kd = [c for c in child_titles if dates_in(c, *yy)]
    if child_titles and len(kd) == len(child_titles):
        for c in kd:
            u["dates"] += [d for d, _ in dates_in(c, *yy)]
        u.update(method="방법 1 (제목)", result="OK", reason=f"하위 Item {len(kd)}개 제목 모두 날짜")
        return u
    u.update(method="-", result="NOK", reason="제목에 날짜 없음 · 첨부 파일 없음"
             + (f" · 하위 Item {len(child_titles)}개 중 {len(child_titles) - len(kd)}개 제목에 날짜 없음" if child_titles else ""))
    return u


def remark_desc_date(title, desc, yy, head=500):
    """Remark (판정에 반영하지 않음, 사용자 결정 2026-12-09): 제목에 날짜가 있는데 Item 본문 앞부분의 날짜가 그와 다르면 기록.
    실측 1001: 'Review Results (2026-11-06)' 본문이 '2026~-07~-22' (복사 후 미수정 추정)"""
    td = {d for d, _ in dates_in(title, *yy)}
    if not td:
        return ""
    text = re.sub(r"~(.)", r"\1", str(desc or ""))
    text = re.sub(r"\[\{Table[^\n]*", "", text)[:head]
    dd = [(d, raw) for d, raw in dates_in(text, *yy)]
    if not dd or td & {d for d, _ in dd}:
        return ""
    return (f"제목 날짜 {', '.join(sorted(x.isoformat() for x in td))} ↔ 본문 날짜 "
            f"{', '.join(sorted({d.isoformat() for d, _ in dd}))} — 본문 수정 요청 대상 (판정에는 반영 안 함)")


def judge_rh(t):
    """Revision history 표 → 판정 + 행 목록.
    ~~Version 칸에 값이 한 행이라도 있으면 NOK (2026-12-09)~~ → Version 값이 있어도 OK (사용자 결정 2026-12-10).
    Version 값은 근거로만 기록. Date 칸 문제는 행 단위 표시만 (② 결과에는 반영 안 함, 기존과 같음)."""
    if t is None:
        return {"result": NA, "reason": "", "rows": []}
    cols, rows = t["cols"], []
    for no, r in enumerate(t["rows"], 1):
        vals = {f: (r[j] if j is not None and j < len(r) else "") for f, j in
                (("Version", cols.get("Version")), ("Date", cols.get("Date")), ("Description", cols.get("Description")),
                 ("Author", cols.get("Author")), ("Approver", cols.get("Approver")))}
        if not any(str(x).strip() for x in r) or all(is_empty_version(x) and not str(x).strip("-–— ") for x in r):
            continue  # 양식 여백 행
        issues = []
        d = parse_cell_date(vals["Date"])
        if not d:
            issues.append((COND, "Date 칸이 비었거나 날짜로 읽히지 않음"))
        rows.append({"no": no, "values": vals, "date": d, "issues": issues})
    if not rows:
        return {"result": COND, "reason": "Revision history 표에 기록이 없음 (헤더만 있음)", "rows": rows}
    nv = sum(not is_empty_version(r["values"]["Version"]) for r in rows)
    return {"result": "OK", "rows": rows,
            "reason": f"{len(rows)}행 기록" + (f" (Version 값 있는 행 {nv}개 — 허용)" if nv else "")}


def judge_match(rh_rows, units):
    """(Claude 제안) Revision history Date와 관리 단위 날짜 대응 — 기록된 날짜마다 같은 날짜의 Item 제목·첨부가 있는가.
    없으면 Conditional OK (사람 확인). NOK로는 판정하지 않는다."""
    if not rh_rows:
        return {"result": NA, "reason": "Revision history 없음 — 비교하지 않음"}
    have = set()
    for u in units:
        have.update(u["dates"])
    dates = [r["date"] for r in rh_rows if r["date"]]
    if not dates:
        return {"result": COND, "reason": "Revision history Date를 읽을 수 없어 비교하지 못함"}
    miss = sorted({d for d in dates if d not in have})
    if miss:
        return {"result": COND, "reason": f"Revision history 날짜 {len(set(dates))}개 중 {len(miss)}개는 같은 날짜의 Item·첨부 없음: "
                                          + ", ".join(d.isoformat() for d in miss[:6])}
    return {"result": "OK", "reason": f"Revision history 날짜 {len(set(dates))}개 모두 같은 날짜의 Item·첨부 있음"}


# =====================================================================
# D-3. Tracker 조회 (하위 Tracker 포함)
# =====================================================================
def tracker_descendants(cl, pid, tid):
    """등록 Tracker 아래의 하위 Tracker [(id, 이름)] (트리 못 읽으면 None)"""
    nodes = tracker_tree(cl, pid)
    if nodes is None:
        return None

    def find(ns):
        for n in ns or []:
            if not isinstance(n, dict):
                continue
            if _tid(n) == str(tid):
                return n
            got = find(_kids(n))
            if got:
                return got
        return None
    node, out = find(nodes), []

    def walk(ns):
        for n in ns or []:
            t = _tid(n)
            if t:
                out.append((t, _tname(n) or tracker_name(cl, t)))
            walk(_kids(n))
    if node:
        walk(_kids(node))
    return out


def attachments_of(cl, ids):
    """Item별 첨부 파일 이름 {id: [이름] | 에러문구}"""
    res = cl.get_many([f"/api/v3/items/{i}/attachments" for i in ids])
    out = {}
    for i, (ok, v) in zip(ids, res):
        if not ok:
            out[i] = str(v)
            continue
        lst = v if isinstance(v, list) else (v.get("attachments") or v.get("items") or []) if isinstance(v, dict) else []
        out[i] = [str(a.get("name") or a.get("fileName") or "") for a in lst if isinstance(a, dict)]
    return out


def check_ci(ci, kind, ccb, cbs, cfg, debug=None):
    dc = cfg.get("date_control", {})
    keys = dc.get("rh_item_keywords") or ["Revision history", "Revision histroy", "개정 이력", "변경 이력"]
    yy = tuple(dc.get("yy_range") or (15, 40))
    max_units = int(dc.get("max_units", 300))
    ex_keys = dc.get("exclude_item_keywords") or EXCLUDE_DEFAULT
    cb_base = cfg["codebeamer"]["base"].rstrip("/")
    tried = []
    r = {"tried": tried, "units": [], "excluded": [], "remarks": [], "rh_rows": [], "rh_where": "", "rh_url": "", "scopes": "", "method": "",
         "manage": {"result": NA, "reason": ""}, "rh": {"result": NA, "reason": ""}, "match": {"result": NA, "reason": ""}}

    def done(g, reason, key="manage"):
        r[key] = {"result": g, "reason": reason}
        if g == NAPP:
            r["result"] = NAPP
            return r
        r["result"] = worst(r["manage"]["result"], r["rh"]["result"], r["match"]["result"])
        return r

    if kind == "none":
        return done("NOK", "CI list에 Path in Repository가 비어 있음")
    if kind in ("other", "confluence", "cb_page"):
        return done("수동 확인", f"Codebeamer Tracker 경로가 아님({ci.get('repository') or kind}) — 날짜별 관리 여부 직접 확인")

    tid = ci["trackerId"]
    ok, tv = ccb.get_many([f"/api/v3/trackers/{tid}"])[0]
    if not ok:
        if str(tv).startswith("HTTP 404"):
            return done("NOK", f"경로의 Tracker({tid})가 없음 (HTTP 404)")
        return done(UNK, f"Tracker {tid} 조회 실패 ({tv})")
    nr = na_reason(ci, dc.get("na_ci_name_keywords") or NA_DEFAULT, tv.get("name", ""))
    if nr:
        tried.append(nr)
        return done(NAPP, nr)
    scopes = [(tid, tv.get("name", ""), False)]
    if dc.get("include_child_trackers", True):
        pid = tv.get("projectId") or (tv.get("project") or {}).get("id")
        kids = tracker_descendants(ccb, pid, tid) if pid else None
        if kids is None:
            tried.append("Tracker 트리를 읽지 못해 하위 Tracker는 확인하지 않음")
        scopes += [(k, n, True) for k, n in (kids or [])]
    r["scopes"] = ", ".join(f"{'하위 ' if sub else ''}'{n}'({i})" for i, n, sub in scopes)

    rh_hits, cands, excluded = [], [], []
    for sid, sname, sub in scopes:
        try:
            items = tracker_items(ccb, sid, int(dc.get("page_size", 500)))
        except ApiError as e:
            tried.append(f"{'하위 ' if sub else ''}Tracker '{sname}'({sid}) Item 목록 조회 실패 ({e})")
            if not sub:
                return done(UNK, f"Tracker {tid} Item 목록 조회 실패 ({e})")
            continue
        hits = pick_rh_item(items, keys)
        ids_rh = {i for i, _ in hits}
        ex = [(i, n, sid, sname) for i, n in items if i not in ids_rh and (is_template(n) or is_excluded(n, ex_keys))]
        ids_ex = {i for i, *_ in ex}
        cs = [(i, n, sid, sname) for i, n in items if i not in ids_rh and i not in ids_ex]
        tried.append(f"{'하위 ' if sub else ''}Tracker '{sname}'({sid}) Item {len(items)}개 → Revision history {len(hits)}개, "
                     f"안내·양식 제외 {len(ex)}개" + (f"({', '.join(n for _, n, *_ in ex[:4])})" if ex else "") + f", 나머지 {len(cs)}개")
        rh_hits += [(i, n, sid, sname) for i, n in hits]
        excluded += ex
        cands += cs
    r["excluded"] = [{"id": i, "name": n, "tracker": f"'{sn}'({si})", "url": f"{cb_base}/issue/{i}"} for i, n, si, sn in excluded]

    # Revision history (있으면 Version 칸 확인, 없어도 하위 관리가 날짜로 되면 OK — 사용자 결정 2026-12-09)
    rh_doc = [h for h in rh_hits if not is_template(h[1])] or rh_hits
    if rh_doc:
        iid, iname, sid, sname = rh_doc[0]
        r["rh_url"] = f"{cb_base}/issue/{iid}"
        r["rh_where"] = f"'{sname}'({sid}) › '{iname}'({iid})" + (f" (같은 이름 {len(rh_doc)}개 중 첫 번째)" if len(rh_doc) > 1 else "")
        try:
            t, src = read_item_tables(ccb, cbs, cb_base, iid, tried.append, debug)
        except ApiError as e:
            t, src = None, None
            r["rh"] = {"result": UNK, "reason": f"Revision history 조회 실패 ({e})"}
        if src is not None:
            if t is None:
                r["rh"] = {"result": COND, "reason": f"Revision history Item은 있으나 Version 열이 있는 표가 없음 ({src}) — 표 형식 확인"}
            else:
                j = judge_rh(t)
                r["rh"] = {"result": j["result"], "reason": f"{j['reason']} ({src})"}
                r["rh_rows"] = j["rows"]
    else:
        r["rh"] = {"result": NA, "reason": "Revision history Item 없음 — 하위 관리 단위로만 판정"}

    # 관리 단위 (방법 1: 제목 날짜 / 방법 2: 첨부 파일명 날짜)
    # 실측(2026-12-09, 방법 1 예시 /cb/tracker/1001): 'Review Results (2026-11-06)' 아래에 Review Report·Check List·Defect List
    # 하위 Item이 있음 → 최상위 Item(부모 없음)을 관리 단위로 보고, 하위 Item의 첨부·제목은 그 단위에 묶는다.
    if not cands:
        r["match"] = {"result": NA, "reason": "관리 단위 없음"}
        return done("NOK", f"Tracker {r['scopes']}에 Revision history·안내 외 관리 Item(날짜별 산출물)이 없음")
    checked = cands[:max_units]
    if len(cands) > max_units:
        tried.append(f"Item {len(cands)}개 중 앞 {max_units}개만 확인 (config date_control.max_units)")
    ids = [i for i, *_ in checked]
    parent, descs = {}, {}
    for i, (ok, v) in zip(ids, ccb.get_many([f"/api/v3/items/{i}" for i in ids])):
        if ok and isinstance(v, dict) and isinstance(v.get("parent"), dict) and v["parent"].get("id") is not None:
            parent[i] = str(v["parent"]["id"])
        if ok and isinstance(v, dict):
            descs[i] = v.get("description") or ""
    skip = {str(i) for i, *_ in rh_hits} | {str(i) for i, *_ in excluded}
    known = set(ids)

    def top_of(i):
        seen = set()
        while i in parent and i not in seen:
            seen.add(i)
            p = parent[i]
            if p in skip:
                return None  # Revision history·안내 Item 아래 → 관리 단위 아님
            if p not in known:
                return i
            i = p
        return i
    atts = attachments_of(ccb, ids)
    groups = {}
    for iid, name, sid, sname in checked:
        t = top_of(iid)
        if t is None:
            continue
        groups.setdefault(t, []).append((iid, name, sid, sname))
    by_id = {i: (i, n, si, sn) for i, n, si, sn in checked}
    for t, members in groups.items():
        _, name, sid, sname = by_id[t]
        kids = [m for m in members if m[0] != t]
        all_att, fail = [], []
        for m in members:
            a = atts.get(m[0])
            if isinstance(a, str):
                fail.append(f"{m[1]}({m[0]}) {a}")
            else:
                all_att += a
        u = judge_unit(name, all_att, yy, [k[1] for k in kids])
        if fail and u["result"] != "OK":
            u.update(result=UNK, reason=f"첨부 목록 조회 실패: {'; '.join(fail[:3])}")
        u.update(id=t, name=name, tracker=f"'{sname}'({sid})", url=f"{cb_base}/issue/{t}",
                 children=", ".join(k[1] for k in kids[:6]) + (" …" if len(kids) > 6 else ""))
        r["units"].append(u)
        rm = remark_desc_date(name, descs.get(t, ""), yy)
        if rm:
            r["remarks"].append({"id": t, "name": name, "url": u["url"], "kind": "제목·본문 날짜 다름", "text": rm})
    if not r["units"]:
        r["match"] = {"result": NA, "reason": "관리 단위 없음"}
        return done("NOK", f"Tracker {r['scopes']}에 Revision history·안내 외 관리 Item(날짜별 산출물)이 없음")
    us = r["units"]
    bad = [u for u in us if u["result"] == "NOK"]
    methods = sorted({u["method"] for u in us if u["method"] != "-"})
    r["method"] = " + ".join(methods) if methods else "-"
    g = worst(*[u["result"] for u in us])
    if bad:
        reason = (f"관리 단위 {len(us)}개 중 {len(bad)}개 날짜 관리 안 됨: "
                  + "; ".join(f"'{u['name']}'({u['id']}) {u['reason']}" for u in bad[:4]) + (" …" if len(bad) > 4 else ""))
    else:
        reason = f"관리 단위 {len(us)}개 모두 날짜로 관리 ({r['method']})"
    r["match"] = judge_match(r["rh_rows"], us)
    return done(g, reason)


# =====================================================================
# D-4. 진행률 표시
# =====================================================================
def progress(n, total, t0, width=30):
    pct = n / total if total else 1
    fill = int(width * pct)
    el = time.time() - t0
    left = el / n * (total - n) if n else 0
    eta = f" · 남은 시간 약 {int(left // 60)}분 {int(left % 60)}초" if n < total else ""
    return f"[{'#' * fill}{' ' * (width - fill)}] {pct * 100:3.0f}% 진행중 ({n}/{total}){eta}"


# =====================================================================
# D-5. 결과 엑셀
# =====================================================================
KEYS = (("① 날짜별 관리", "manage"), ("② Revision history", "rh"), ("③ 날짜 대응", "match"))


def build_workbook(results, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    HF, HFont = PatternFill("solid", fgColor="00B0F0"), Font(bold=True, color="FFFFFF")
    LINK = Font(color="0563C1", underline="single")
    WRAP = Alignment(wrap_text=True, vertical="top")
    FILL = {"NOK": PatternFill("solid", fgColor="FFC7CE"), COND: PatternFill("solid", fgColor="FFF2CC"),
            "확인 필요": PatternFill("solid", fgColor="FFF2CC"), UNK: PatternFill("solid", fgColor="E7E6E6"),
            "수동 확인": PatternFill("solid", fgColor="DDEBF7"), "OK": PatternFill("solid", fgColor="C6EFCE"),
            NAPP: PatternFill("solid", fgColor="D9D9D9")}

    def sheet(wb, title, header, widths):
        ws = wb.create_sheet(title)
        ws.append(header)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
            ws.cell(1, i).fill, ws.cell(1, i).font = HF, HFont
            ws.cell(1, i).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"
        return ws

    def link(cell, url, text=None):
        cell.value = text if text is not None else url
        if url and re.match(r"https?://", url):
            cell.hyperlink, cell.font = url, LINK

    def paint(cell):
        f = FILL.get(str(cell.value or ""))
        if f:
            cell.fill = f

    wb = Workbook()
    wb.remove(wb.active)
    order = ("OK", COND, "NOK", UNK, "수동 확인", NAPP, NA)
    sm = sheet(wb, "요약", ["구분"] + list(order) + ["계"], [22, 8, 14, 8, 10, 10, 6, 6, 8])
    for label, key in (("종합", None),) + KEYS:
        cnt = {}
        for r in results:
            g = r["result"] if key is None else r[key]["result"]
            cnt[g] = cnt.get(g, 0) + 1
        sm.append([label] + [cnt.get(k, 0) for k in order] + [len(results)])
    sm.append([])
    sm.append(["Remark(판정 미반영)", sum(len(r.get("remarks", [])) for r in results)])
    sm.append(["N/A = 판정 제외 (CI name에 Confirmation Measure 등 포함 — 별도 확인 절차)"])
    sm.append(["'-' = 해당 없음 (② Revision history Item이 없음 / ③ 비교할 Revision history 없음)"])
    meth = {}
    for r in results:
        meth[r["method"] or "-"] = meth.get(r["method"] or "-", 0) + 1
    sm.append([])
    sm.append(["관리 방법", "CI 수"])
    for k, v in sorted(meth.items()):
        sm.append([k, v])

    ov = sheet(wb, "Overview", ["CI ID", "Category", "CI name", "Author", "Control Method", "Path in Repository", "종합",
                                "① 날짜별 관리", "② Revision history", "③ 날짜 대응", "관리 방법", "관리 단위 수", "날짜 없음",
                                "Revision history 위치", "RH 행 수", "RH 최신 Date", "검사 Tracker", "① 근거", "② 근거", "③ 근거", "Remark"],
               [20, 10, 38, 12, 12, 40, 14, 14, 14, 14, 22, 10, 10, 45, 8, 12, 45, 60, 50, 50, 8])
    for r in results:
        dates = [x["date"] for x in r["rh_rows"] if x["date"]]
        ov.append([r["ciId"], r["category"], r["ciName"], r["author"], r.get("controlMethod"), None, r["result"],
                   r["manage"]["result"], r["rh"]["result"], r["match"]["result"], r["method"] or None,
                   len(r["units"]) or None, sum(u["result"] == "NOK" for u in r["units"]) or None,
                   None, len(r["rh_rows"]) or None, max(dates).isoformat() if dates else None, r["scopes"] or None,
                   r["manage"]["reason"], r["rh"]["reason"], r["match"]["reason"], len(r.get("remarks", [])) or None])
        n = ov.max_row
        link(ov.cell(n, 6), r["path"])
        link(ov.cell(n, 14), r["rh_url"], r["rh_where"] or None)
        for c in (7, 8, 9, 10):
            paint(ov.cell(n, c))
    ov.auto_filter.ref = ov.dimensions

    nk = sheet(wb, "NOK", ["CI ID", "Category", "CI name", "Author", "위치", "NOK 항목", "사유"], [20, 10, 38, 12, 40, 16, 90])
    ck = sheet(wb, "확인 필요", ["CI ID", "Category", "CI name", "위치", "항목", "결과", "내용", "확인 결과(사람 기입)"],
               [20, 10, 38, 40, 16, 14, 80, 20])
    for r in results:
        for label, key in KEYS:
            g = r[key]["result"]
            url = r["rh_url"] if key == "rh" and r["rh_url"] else r["path"]
            txt = r["rh_where"] if key == "rh" and r["rh_where"] else r["path"]
            if g == "NOK":
                nk.append([r["ciId"], r["category"], r["ciName"], r["author"], None, label, r[key]["reason"]])
                link(nk.cell(nk.max_row, 5), url, txt)
                nk.cell(nk.max_row, 7).alignment = WRAP
            elif g not in ("OK", NA, NAPP):
                ck.append([r["ciId"], r["category"], r["ciName"], None, label, g, r[key]["reason"], None])
                link(ck.cell(ck.max_row, 4), url, txt)
                paint(ck.cell(ck.max_row, 6))
    nk.auto_filter.ref = nk.dimensions
    ck.auto_filter.ref = ck.dimensions

    us = sheet(wb, "관리 단위", ["CI ID", "CI name", "Tracker", "Item", "Item 제목", "하위 Item", "제목 날짜", "첨부 수",
                              "첨부(날짜 있음)", "첨부(날짜 없음)", "방법", "판정", "사유"],
               [20, 30, 34, 10, 45, 40, 14, 8, 60, 50, 14, 10, 60])
    for r in results:
        for u in r["units"]:
            us.append([r["ciId"], r["ciName"], u["tracker"], None, u["name"], u.get("children") or None,
                       ", ".join(u["title_dates"]) or None,
                       (len(u["dated"]) + len(u["undated"])) or None, "\n".join(u["dated"]) or None,
                       "\n".join(u["undated"]) or None, u["method"], u["result"], u["reason"]])
            n = us.max_row
            link(us.cell(n, 4), u["url"], u["id"])
            paint(us.cell(n, 12))
            for c in (6, 9, 10, 13):
                us.cell(n, c).alignment = WRAP
            if u["undated"]:
                us.cell(n, 10).fill = FILL["NOK"]
        for x in r.get("excluded", []):
            us.append([r["ciId"], r["ciName"], x["tracker"], None, x["name"], None, None, None, None, None, "-", "제외",
                       "안내·작성지침·양식 Item — 관리 단위 아님 (date_control.exclude_item_keywords)"])
            link(us.cell(us.max_row, 4), x["url"], x["id"])
    us.auto_filter.ref = us.dimensions

    rh = sheet(wb, "Revision history", ["CI ID", "CI name", "표 행", "Version", "Date", "Description", "Author", "Approver", "행 판정", "지적"],
               [20, 30, 6, 10, 12, 60, 14, 14, 12, 60])
    for r in results:
        for row in r["rh_rows"]:
            g = worst("OK", *[s for s, _ in row["issues"]])
            v = row["values"]
            rh.append([r["ciId"], r["ciName"], row["no"], v["Version"], v["Date"], v["Description"], v["Author"], v["Approver"],
                       g, " / ".join(m for _, m in row["issues"]) or None])
            n = rh.max_row
            paint(rh.cell(n, 9))
            rh.cell(n, 6).alignment = WRAP
    rh.auto_filter.ref = rh.dimensions

    rk = sheet(wb, "Remark", ["CI ID", "Category", "CI name", "Author", "Item", "Item 제목", "구분", "내용", "조치(사람 기입)"],
               [20, 10, 34, 12, 10, 40, 18, 80, 20])
    for r in results:
        for x in r.get("remarks", []):
            rk.append([r["ciId"], r["category"], r["ciName"], r["author"], None, x["name"], x["kind"], x["text"], None])
            link(rk.cell(rk.max_row, 5), x["url"], x["id"])
            rk.cell(rk.max_row, 8).alignment = WRAP
    rk.auto_filter.ref = rk.dimensions

    tr = sheet(wb, "조회 기록", ["CI ID", "조회"], [20, 120])
    for r in results:
        for t in r["tried"] or ["-"]:
            tr.append([r["ciId"], t])

    inf = sheet(wb, "실행정보", ["항목", "값"], [28, 110])
    for k, v in meta.items():
        inf.append([k, str(v)])
        inf.cell(inf.max_row, 2).alignment = WRAP
    return wb


# =====================================================================
# D-6. 실행
# =====================================================================
RULE_TEXT = {
    "대상": "최신 CI list에서 Control Method가 'Date'인 CI 전부 (PBL 여부 무관)",
    "① 날짜별 관리": "Path in Repository의 Tracker와 하위 Tracker에서 Revision history가 아닌 Item(관리 단위)마다 — "
                  "방법 1: Item 제목에 날짜 → OK / 방법 2: 제목에 날짜가 없으면 첨부 파일 이름에 날짜, 모든 첨부에 날짜 → OK. "
                  "날짜 없는 첨부가 있음·제목·첨부 모두 날짜 없음·관리 단위 0개 = NOK. "
                  "날짜는 YYYY-MM-DD·YYYYMMDD·YYYY.MM.DD·YYMMDD 등 날짜로 읽히면 모두 인정",
    "② Revision history": "Revision history 표의 Version 칸은 값이 있어도 OK (2026-12-10 변경, 이전: 값 있으면 NOK). "
                    "Revision history Item이 없으면 '-' (①이 OK면 OK). Version 열이 있는 표가 없으면 Conditional OK",
    "③ 날짜 대응": "(Claude 제안) Revision history의 Date마다 같은 날짜의 Item 제목·첨부가 있는가 — 없으면 Conditional OK (사람 확인)",
    "Codebeamer Tracker가 아닌 경로": "수동 확인 · 경로 없음 = NOK",
    "N/A": "CI name에 'Confirmation Measure'(date_control.na_ci_name_keywords)가 든 CI — Tracker에 모아 보관하므로 별도 절차로 확인, 이 점검에서는 판정하지 않음",
}


def main(argv=None):
    ap = argparse.ArgumentParser(description="Date 관리 CI 점검 — 날짜별 형상물 관리 방법 준수 여부")
    ap.add_argument("--doctor", action="store_true", help="연결·판정 점검 (앞 3개 Tracker CI, 결과 파일 없음)")
    ap.add_argument("--ci", action="append", help="이 CI ID만 검사 (여러 번 지정 가능)")
    ap.add_argument("--limit", type=int, help="앞에서 N개 CI만 (시험용)")
    ap.add_argument("--headless", action="store_true", help="브라우저 창 숨김 (로그인 저장된 뒤에만)")
    ap.add_argument("--config", default=str(HERE / "config.json"))
    ap.add_argument("--set-login", action="store_true", help="로그인 ID/PW 저장 (Windows 자격 증명 관리자)")
    ap.add_argument("--clear-login", action="store_true", help="저장된 로그인 정보 삭제")
    a = ap.parse_args(argv)
    if a.set_login:
        set_login(); return 0
    if a.clear_login:
        clear_login(); return 0
    cfg_path = Path(a.config)
    if not cfg_path.exists():
        raise ValueError(f"설정 파일이 없습니다: {cfg_path.name} — config.example.json을 복사해 config.json을 만들고 실제 값을 넣어 주세요.")
    cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
    cfg = _common.apply_servers(cfg)  # 서버 주소: automation/servers.json
    dc = cfg.setdefault("date_control", {})
    cfg.setdefault("ci_list", {})["pbl_only"] = False  # Date CI는 PBL 여부 무관 (사용자 결정 2026-12-09)
    for d in (STATE, STATE / "ci_list", STATE / "debug"):
        d.mkdir(exist_ok=True)
    out_dir = HERE / cfg.get("output_dir", "output")
    out_dir.mkdir(exist_ok=True)
    t0 = time.time()
    values = dc.get("control_method_values") or ["Date"]

    from playwright.sync_api import sync_playwright
    log(f"Date 관리 CI 점검 v{VERSION} 시작{' (점검 모드)' if a.doctor else ''}")
    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            str(STATE / "browser-profile"), channel=cfg["browser"].get("channel") or None,
            headless=a.headless, viewport={"width": 1280, "height": 860})
        try:
            cf = cfg["confluence"]
            pid = cf["ci_list_page_id"]
            conf = Session(ctx, "Confluence", f"{cf['base']}/pages/viewpage.action?pageId={pid}",
                           cf["base"] + cf.get("login_path", "/login.action"), not a.headless, get_cred("Confluence"))
            conf.ensure_login(cf["base"], "/rest/api/user/current",
                              lambda b: b.get("type") != "anonymous" and bool(b.get("username") or b.get("userKey") or b.get("displayName")))
            ccf = Client(conf.fetch_json, cf["base"])
            try:
                pg = ccf.get(f"/rest/api/content/{pid}")
            except ApiError as e:
                raise ApiError(f"CI list 페이지(pageId {pid})를 열 수 없습니다 — 페이지 번호·열람 권한 확인. ({e})")
            log(f"1. Confluence 로그인 확인 — 페이지 '{pg.get('title', '')}'")
            atts = latest_xlsx(ccf.get(f"/rest/api/content/{pid}/child/attachment?expand=version&limit=200"), cf["base"])
            if not atts:
                raise ApiError("CI list 페이지에 엑셀 첨부 파일이 없습니다.")
            latest = atts[0]
            log(f"1. 최신 CI list: {latest['title']} (업로드 {latest['when'][:16].replace('T', ' ')} {latest['by']})")
            data = conf.fetch_bytes(latest["url"])
            saved = STATE / "ci_list" / f"{time.strftime('%Y%m%d_%H%M')}_{latest['title']}"
            saved.write_bytes(data)
            all_cis, info = read_ci_list(data, cfg, saved_path=saved)
            if not any(c.get("controlMethod") for c in all_cis):
                raise ValueError("CI list에서 'Control Method' 열을 찾지 못했거나 값이 모두 비어 있습니다 — 열 이름 확인")
            cis = [c for c in all_cis if is_date_control(c.get("controlMethod"), values)]
            kinds = {}
            for c in all_cis:
                kinds[c.get("controlMethod") or "(빈칸)"] = kinds.get(c.get("controlMethod") or "(빈칸)", 0) + 1
            log(f"2. 시트 '{info['sheet']}' 전체 {info['total']}행 → Control Method "
                + ", ".join(f"{k} {v}" for k, v in sorted(kinds.items())) + f" → 검사 대상(Date) {len(cis)}개")
            if a.ci:
                want = {x.strip() for x in a.ci}
                cis = [c for c in cis if c["ciId"] in want]
                miss = want - {c["ciId"] for c in cis}
                if miss:
                    log(f"   ⚠ Date 대상에 없는 CI: {', '.join(sorted(miss))}")
            if a.limit:
                cis = cis[:a.limit]
            if not cis:
                raise ApiError("검사할 CI가 없습니다.")

            cb = cfg["codebeamer"]
            cbs = Session(ctx, "Codebeamer", cb["base"], cb["base"] + cb.get("login_path", "/login.spr"),
                          not a.headless, get_cred("Codebeamer"))
            probe = dc.get("login_probe") or "/api/v3/projects"

            def cb_login():
                cbs.ensure_login(cb["base"], probe, lambda b: isinstance(b, (list, dict)) and not (isinstance(b, dict) and b.get("type") == "anonymous"))
                cbs.pin(cb["base"] + probe)
            cb_login()
            log("3. Codebeamer 로그인 확인")
            ccb = Client(cbs.fetch_json, cb["base"], batch=cfg.get("batch_size", 10), relogin=cb_login)

            na_keys = dc.get("na_ci_name_keywords") or NA_DEFAULT
            n_na = sum(bool(na_reason(c, na_keys)) for c in cis)
            if n_na:
                log(f"   N/A(판정 제외) {n_na}개 — CI name에 {', '.join(na_keys)} 포함")
            if a.doctor:
                picks, skipped = [], []
                for c in [c for c in cis if repo_kind(c, cfg) == "cb_tracker" and not na_reason(c, na_keys)]:
                    rr = check_ci(c, "cb_tracker", ccb, cbs, cfg)
                    if rr["result"] == NAPP:
                        skipped.append(c)
                        log(f"   [{c['ciId']}] N/A — {rr['manage']['reason']} (CI name: '{c['ciName']}')")
                        continue
                    picks.append((c, rr))
                    if len(picks) >= 3:
                        break
                for c, rr in picks:
                    log(f"   [{c['ciId']}] CI name: '{c['ciName']}'")
                    for t in rr["tried"]:
                        log(f"   조회 [{c['ciId']}] {t}")
                    for u in rr["units"][:8]:
                        log(f"   [{c['ciId']}] 관리 단위 '{u['name']}' → {u['method']} {u['result']} ({u['reason'][:80]})")
                    for row in rr["rh_rows"][:5]:
                        log(f"   [{c['ciId']}] RH {row['no']}행 Version='{row['values']['Version']}' Date='{row['values']['Date']}'")
                    log(f"   [{c['ciId']}] 종합 {rr['result']} — ① {rr['manage']['result']} ② {rr['rh']['result']} ③ {rr['match']['result']}")
                log("✔ 점검 완료 — 위 내용이 Codebeamer 화면과 같으면 run_date.bat 으로 실행하세요.")
                return 0

            results = []
            for n, c in enumerate(cis, 1):
                k = repo_kind(c, cfg)
                dbg = []
                nr = na_reason(c, na_keys)
                try:
                    if nr:
                        rr = {"manage": {"result": NAPP, "reason": nr}, "rh": {"result": NA, "reason": ""},
                              "match": {"result": NA, "reason": ""}, "result": NAPP, "tried": [nr], "units": [],
                              "rh_rows": [], "rh_where": "", "rh_url": "", "scopes": "", "method": "", "excluded": [], "remarks": []}
                    else:
                        rr = check_ci(c, k, ccb, cbs, cfg, dbg)
                    if rr["result"] not in ("OK", NAPP):
                        for name, body in dbg:
                            (STATE / "debug" / f"{c['ciId']}_{name}").write_text(body, encoding="utf-8")
                except NeedLogin:
                    raise
                except Exception as e:  # noqa
                    rr = {"manage": {"result": UNK, "reason": f"조회 중 오류: {e}"}, "rh": {"result": NA, "reason": ""},
                          "match": {"result": NA, "reason": ""}, "result": UNK, "tried": [f"오류: {e}"], "units": [],
                          "rh_rows": [], "rh_where": "", "rh_url": "", "scopes": "", "method": "", "excluded": [], "remarks": []}
                results.append(dict(c, kind=k, **rr))
                log(f"4. {progress(n, len(cis), t0)}  {c['ciId']:<22} {rr['result']:<14} "
                    f"① {rr['manage']['result']:<6} ② {rr['rh']['result']:<6} ③ {rr['match']['result']}")
        finally:
            ctx.close()

    meta = {
        "실행 시각": time.strftime("%Y-%m-%d %H:%M:%S"),
        "도구": f"Date 관리 점검 date_check.py v{VERSION}",
        "CI list 파일": f"{latest['title']} (Confluence 업로드 {latest['when']} {latest['by']})",
        "CI 선별": f"전체 {info['total']} / Control Method {', '.join(values)} {len(results)}개 검사"
                 + (" (일부 CI만 지정 실행)" if a.ci or a.limit else ""),
        "우수사례": "codebeamer.example.com/cb/tracker/1002 (HWE2 Review_HADS: Revision history Version '-' + 'Review results' Item에 날짜 붙은 VR report 첨부 = 방법 2)",
        **RULE_TEXT,
        "종합 판정": "①②③ 중 가장 나쁜 결과 (NOK > 확인불가 > 수동 확인 > Conditional OK > OK, '-'는 제외)",
        "원칙": "조회 실패 = 확인불가 · 읽기 전용(GET) · 결과는 새 파일",
        "소요 시간": f"{time.time() - t0:.0f}초",
        "주의": "자동 생성 초안입니다. 공식 산출물 반영·저장은 담당자가 검토 후 직접 합니다.",
    }
    wb = build_workbook(results, meta)
    out = out_dir / f"CL2_DateControl_{cfg.get('project', '')}_{time.strftime('%Y-%m-%d_%H%M')}.xlsx"
    wb.save(out)
    cnt = {g: sum(r["result"] == g for r in results) for g in ("OK", COND, "NOK", UNK, "수동 확인", NAPP)}
    log("5. 완료 — CI {} 개 · ".format(len(results)) + " · ".join(f"{k} {v}" for k, v in cnt.items() if v))
    log(f"   결과 파일: {out}")
    return 0


if __name__ == "__main__":
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:  # noqa
            pass
    try:
        sys.exit(main())
    except NeedLogin as e:
        log(f"✖ 로그인이 필요합니다 ({e}). 창이 보이는 모드로 다시 실행해 로그인해 주세요.")
        sys.exit(2)
    except (ApiError, ValueError) as e:
        log(f"✖ {e}")
        sys.exit(1)
    except ServerUnreachable as e:
        log(f"✖ {e}")
        sys.exit(3)
    except KeyboardInterrupt:
        log("중단됨")
        sys.exit(130)
    except Exception as e:  # noqa  — 흔한 오류는 안내로, 모르는 오류는 원문 그대로
        msg = explain_error(e)
        if not msg:
            log("✖ 예상하지 못한 오류입니다. 아래 내용을 그대로 복사해 Claude에게 전달해 주세요.")
            raise
        log(f"✖ {msg}")
        log(f"   (원래 오류: {str(e).strip().splitlines()[0][:200]})")
        sys.exit(3)
