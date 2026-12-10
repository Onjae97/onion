"""CA 자동화 도구 공통 — 로그인 정보 · 서버 주소 (2026-12-10)

모든 도구(CL1·CL2·CL3·CL6·CL6_ByTracker·Date 점검)가 이 파일 하나를 같이 쓴다.
- 로그인 ID/PW: Windows 자격 증명 관리자의 공통 이름 하나(COMMON_SERVICE)에 저장 → 비밀번호가 바뀌면 한 번만 다시 입력
- 서버 주소: 이 폴더의 servers.json 하나 (Git 제외, 공개용은 servers.example.json)

사용:
  set_login.bat                    → 로그인 정보 입력 (Confluence · Codebeamer · Jira)
  python common_login.py --show    → 저장된 계정 확인 (비밀번호는 표시 안 함)
  python common_login.py --clear-legacy → 예전 도구별 저장값 삭제 (공통 저장 후)
"""
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
SERVERS = HERE / "servers.json"
SERVER_KEYS = ("project", "confluence", "codebeamer", "jira")
PLACEHOLDER_HINTS = ("example.com", "MYPROJECT", "000000000")  # config.example.json의 가짜 값 → servers.json 값을 씀

COMMON_SERVICE = "AUTO-CA common"
# 예전 도구별 저장 이름 — 공통 저장값이 없을 때만 차례로 읽음 (전환 기간용)
LEGACY_SERVICES = ("AUTO-CL3 status-review", "AUTO-CL2 revision-history", "AUTO-CL1 ci-baseline",
                   "AUTO-001 traceability", "AUTO-CL2D date-control")
NAMES = ("Confluence", "Codebeamer", "Jira")


# ---------------------------------------------------------------------
# 로그인 정보
# ---------------------------------------------------------------------
def _read(keyring, svc, name):
    user = keyring.get_password(svc, f"{name}:user")
    pw = keyring.get_password(svc, f"{name}:{user}") if user else None
    return (user, pw) if user and pw else None


def find_cred(name):
    """(user, pw, 저장 이름) 또는 None. 공통 → 예전 도구별 순서. Jira 값이 없으면 Confluence 값."""
    try:
        import keyring
        for svc in (COMMON_SERVICE,) + LEGACY_SERVICES:
            c = _read(keyring, svc, name)
            if c:
                return c[0], c[1], svc
        return find_cred("Confluence") if name == "Jira" else None
    except Exception:  # noqa  keyring 미설치·접근 실패 → 수동 로그인
        return None


def get_cred(name):
    c = find_cred(name)
    return (c[0], c[1]) if c else None


def _need_keyring():
    try:
        import keyring  # noqa: F401
        return True
    except ImportError:
        print("✖ keyring 패키지가 없습니다. 아무 도구 폴더의 setup.bat을 먼저 실행한 뒤 다시 시도하세요.")
        return False


def _save(keyring, name, u, p):
    old = keyring.get_password(COMMON_SERVICE, f"{name}:user")
    if old and old != u:
        try:
            keyring.delete_password(COMMON_SERVICE, f"{name}:{old}")
        except Exception:  # noqa
            pass
    keyring.set_password(COMMON_SERVICE, f"{name}:user", u)
    keyring.set_password(COMMON_SERVICE, f"{name}:{u}", p)


def set_login():
    import getpass
    if not _need_keyring():
        return
    import keyring
    print("CA 자동화 공통 로그인 정보 저장 — 모든 도구(CL1·CL2·CL3·CL6·Date 점검)가 같이 씁니다.")
    print("Windows 자격 증명 관리자에 암호화되어 이 Windows 계정에서만 읽힙니다.")
    print("(비밀번호는 입력해도 화면에 표시되지 않습니다 · Enter만 누르면 그 항목은 건너뜀)\n")
    saved = {}
    for name in NAMES:
        if name != "Confluence" and "Confluence" in saved:
            if input(f"{name}도 Confluence와 같은 ID/PW를 씁니까? (Y/n): ").strip().lower() in ("", "y", "yes", "ㅛ"):
                saved[name] = saved["Confluence"]
        if name not in saved:
            u = input(f"{name} ID: ").strip()
            p = getpass.getpass(f"{name} PW: ") if u else ""
            if not u or not p:
                print(f"  {name}: 입력이 비어 건너뜀 (기존 저장값 유지)")
                continue
            saved[name] = (u, p)
        _save(keyring, name, *saved[name])
        print(f"  ✔ {name} 저장 ({saved[name][0]})")
    print("\n완료. 비밀번호·계정이 바뀌면 automation 폴더의 set_login.bat을 한 번만 다시 실행하세요.")
    print("예전 도구별 저장값을 지우려면: python common_login.py --clear-legacy")


def show_login():
    if not _need_keyring():
        return
    print(f"저장된 로그인 정보 (공통 이름: {COMMON_SERVICE})")
    for name in NAMES:
        c = find_cred(name)
        if not c:
            print(f"  {name:<11} 없음 → 실행 시 브라우저 창에서 직접 로그인")
        else:
            src = "공통" if c[2] == COMMON_SERVICE else f"예전 도구별 저장값 '{c[2]}' (공통 저장 필요)"
            print(f"  {name:<11} {c[0]}  [{src}]")


def clear_login(legacy=False):
    if not _need_keyring():
        return
    import keyring
    svcs = LEGACY_SERVICES if legacy else (COMMON_SERVICE,)
    for svc in svcs:
        for name in NAMES:
            u = keyring.get_password(svc, f"{name}:user")
            for k in ([f"{name}:{u}"] if u else []) + [f"{name}:user"]:
                try:
                    keyring.delete_password(svc, k)
                except Exception:  # noqa
                    pass
    print("예전 도구별 로그인 정보를 삭제했습니다." if legacy else "공통 로그인 정보를 삭제했습니다.")


# ---------------------------------------------------------------------
# 서버 주소
# ---------------------------------------------------------------------
def _is_placeholder(v):
    s = json.dumps(v, ensure_ascii=False)
    return any(h in s for h in PLACEHOLDER_HINTS)


def apply_servers(cfg):
    """servers.json의 project·confluence·codebeamer·jira를 도구 설정에 채운다.
    도구 config.json에 실제 값이 직접 적혀 있으면 그 값을 우선 (시험용 가짜 서버 등).
    도구 쪽 값이 없거나 config.example.json의 가짜 값이면 servers.json 값을 쓴다."""
    if not SERVERS.exists():
        missing = [k for k in ("confluence", "codebeamer") if k not in cfg or _is_placeholder(cfg[k])]
        if missing:
            raise ValueError(f"서버 설정 파일이 없습니다: {SERVERS} — servers.example.json을 복사해 servers.json을 만들고 "
                             "Confluence·Codebeamer 주소와 CI list 페이지 번호를 넣어 주세요.")
        return cfg
    srv = json.loads(SERVERS.read_text(encoding="utf-8"))
    out = dict(cfg)
    for k in SERVER_KEYS:
        if k not in srv:
            continue
        mine = cfg.get(k)
        if isinstance(srv[k], dict) and isinstance(mine, dict):
            # 항목별로: 도구 쪽 실제 값 우선, 없거나 가짜 값이면 servers.json 값
            merged = dict(srv[k])
            merged.update({f: v for f, v in mine.items() if not _is_placeholder(v)})
            out[k] = merged
        elif mine is None or _is_placeholder(mine):
            out[k] = srv[k]
    return out


if __name__ == "__main__":
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:  # noqa
            pass
    arg = sys.argv[1] if len(sys.argv) > 1 else "--set-login"
    if arg == "--set-login":
        set_login()
    elif arg == "--show":
        show_login()
    elif arg == "--clear":
        clear_login()
    elif arg == "--clear-legacy":
        clear_login(legacy=True)
    else:
        print(__doc__)
