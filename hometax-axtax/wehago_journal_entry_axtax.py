# -*- coding: utf-8 -*-
r"""위하고 일반전표입력(SABK0102)에 새 전표를 입력표 엑셀대로 넣는다 (2026-12-10 케이엔태경이엔씨 건설중인자산 대체용, 화면지도 섹션 41).
python -I wehago_journal_entry_axtax.py 입력표.xlsx --firm 상호 [--slips 전표1] [--apply]
- 입력표 시트 '입력표': 전표 | 일자(YYYY-MM-DD) | 구분(차변/대변) | 계정코드(앞 5자리 숫자) | 계정과목 | 금액 | 적요. '보류' 줄은 건너뜀.
- 기본=미리보기(쓰기 없음): 전표별 차대 검사 → 그 날짜 조회 → 맨 아래 새 줄에서 계정코드를 쳐 보고 나온 이름이 계정과목과 같은지 본 뒤 취소(cancel, 저장 안 됨).
- --apply: 맨 아래 새 줄(created)에 월·일 → 구분 → 계정 → 적요 → 금액(금액 Enter 때 저장) 순서로 한 줄씩. 줄마다 재조회 확인, 끝나면 전표 하나로 묶였는지·차대 같은지 확인.
  ★쓰기 — 미리보기를 사람에게 보이고 '실제 입력' 이라고 한 뒤에만. 같은 날 같은 적요 전표가 이미 있으면 멈춤(두 번 넣기 방지). 지난 연도 날짜는 거부.
"""
import sys, os, re, argparse, datetime
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright

sys.stdout.reconfigure(encoding="utf-8")
Stop = W.Stop
GUBN = {"차변": "3", "대변": "4"}
COL = {"차변": "mn_bungae1", "대변": "mn_bungae2"}


def load(path, only):
    slips = {}
    for r in openpyxl.load_workbook(path, data_only=True)["입력표"].iter_rows(min_row=2, values_only=True):
        if not r or not r[0] or r[0] == "보류" or (only and r[0] not in only):
            continue
        dt = re.match(r"(\d{4})-(\d{2})-(\d{2})$", str(r[1]).strip())
        if not dt:
            raise Stop(f"{r[0]} 일자 '{r[1]}' 가 YYYY-MM-DD 아님 — 입력표에서 정할 것")
        if int(dt.group(1)) != datetime.date.today().year:
            raise Stop(f"{r[0]} 일자 {r[1]} — 올해 아님(지난 연도 수정 금지)")
        code = re.match(r"\d{5}", str(r[3]))
        if not code or r[2] not in GUBN or not isinstance(r[5], int) or r[5] <= 0:
            raise Stop(f"{r[0]} 줄 값 이상: {r}")
        slips.setdefault(r[0], {"date": dt.groups(), "lines": []})["lines"].append(
            {"side": r[2], "code": code.group(0), "name": str(r[4]).strip(), "amt": r[5], "remark": str(r[6] or "").strip(),
             "trade": str(r[7]).strip() if len(r) > 7 and r[7] else ""})   # 8번째 칸(선택) = 거래처코드
    for k, s in slips.items():
        ch = sum(x["amt"] for x in s["lines"] if x["side"] == "차변"); da = sum(x["amt"] for x in s["lines"] if x["side"] == "대변")
        if ch != da:
            raise Stop(f"{k} 차대 다름")
    return slips


def rows_of(sa):
    return sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")


def new_row(sa):
    st = sa.evaluate("() => { const dp = Grids.getActiveGrid().getDataProvider(); const a = []; for (let i = 0; i < dp.getRowCount(); i++) a.push(dp.getRowState(i)); return a; }")
    c = [i for i, s in enumerate(st) if s == "created"]
    if len(c) != 1 or c[0] != len(st) - 1:
        raise Stop(f"맨 아래 새 줄이 하나가 아님 {c}")
    return c[0]


def _unused_probe_acct(sa, i, code3):
    """새 줄 계정 칸에 코드를 쳐 보고 추천 목록 글자를 읽은 뒤 취소(저장 안 함)."""
    sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {i}, column: 'cd_acctit'}}); }}"); sa.wait_for_timeout(600)
    sa.evaluate("() => Grids.getActiveGrid().showEditor()"); sa.wait_for_timeout(600)
    sa.keyboard.insert_text(code3); sa.wait_for_timeout(1800)
    txt = sa.evaluate("""() => [...document.querySelectorAll('div,li,tr')].filter(e => e.offsetParent && e.children.length < 6
        && /\\b\\d{5}\\b/.test(e.innerText) && e.innerText.length < 60).map(e => e.innerText.replace(/\\s+/g, ' ').trim())""")
    sa.evaluate("() => Grids.getActiveGrid().cancel()"); sa.wait_for_timeout(800)
    return sorted(set(txt))


def same_slip_exists(rows, mmdd, remark):
    return [r for r in rows if str(r.get("da_date", ""))[4:] == mmdd and remark and str(r.get("nm_remark") or "") == remark]


def put_line(sa, ln, mm, dd, probe=False):
    i = new_row(sa)
    cur = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
    for col, val in (("month", str(int(mm))), ("day", str(int(dd)))):
        if str(cur.get(col) or "") != val:
            W.edit(sa, i, col, str(cur.get(col) or ""), val)
    cur = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
    if str(cur.get("ty_gubn") or "") != GUBN[ln["side"]]:
        W.edit(sa, i, "ty_gubn", str(cur.get("ty_gubn") or ""), GUBN[ln["side"]])
    W.edit(sa, i, "cd_acctit", str(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})").get("cd_acctit") or ""), ln["code"][:3])
    got = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
    if str(got.get("cd_acctit")) != ln["code"]:
        raise Stop(f"계정이 {got.get('cd_acctit')} {got.get('nm_acctit')} — {ln['code']} 아님")
    if probe:   # 미리보기: 계정 이름만 보고 끝(금액 전이라 저장 안 됨, 재조회하면 사라짐)
        return got.get("nm_acctit")
    # 자동완성이 앞 줄 거래처를 끌어옴(2026-12-11 3/17 농협체크) — 거래처코드 칸에 정한 코드, 없는데 끌려왔으면 멈춤
    if ln["trade"]:
        W.edit(sa, i, "cd_trade", str(got.get("cd_trade") or ""), ln["trade"])
        t = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
        if not str(t.get("cd_trade") or "").endswith(ln["trade"].zfill(5)):
            raise Stop(f"거래처가 {t.get('cd_trade')} {t.get('nm_trade')} — {ln['trade']} 아님")
    elif got.get("cd_trade"):
        raise Stop(f"거래처 {got.get('nm_trade')} 가 자동으로 들어옴 — 입력표 8번째 칸에 거래처코드를 정할 것")
    col = COL[ln["side"]]
    saved = lambda: sa.expect_response(lambda r: "/smarta/sabk0102" in r.url and r.request.method in ("POST", "PUT"), timeout=15000)
    # 적요 칸이 금액 뒤에 있는 화면 배치(로그인 계정마다 다름)면 setCurrent 로 못 감 → 금액 먼저, 적요는 저장된 줄에서
    sa.evaluate(f"() => Grids.getActiveGrid().setCurrent({{dataRow: {i}, column: 'nm_remark'}})"); sa.wait_for_timeout(500)
    remark_first = sa.evaluate("() => Grids.getActiveGrid().getCurrent().fieldName") == "nm_remark"
    if remark_first:
        W.edit(sa, i, "nm_remark", str(got.get("nm_remark") or ""), ln["remark"])
    cur_amt = str(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})").get(col) or "").replace(",", "")
    with saved() as rr:
        W.edit(sa, i, col, "" if cur_amt in ("", "0") else cur_amt, ln["amt"])
    if rr.value.status != 200:
        raise Stop(f"저장 응답 {rr.value.status}")
    if not remark_first:
        with saved() as rr:
            W.edit(sa, i, "nm_remark", str(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})").get("nm_remark") or ""), ln["remark"])
        if rr.value.status != 200:
            raise Stop(f"적요 저장 응답 {rr.value.status}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx"); ap.add_argument("--firm", required=True)
    ap.add_argument("--slips", default=""); ap.add_argument("--apply", action="store_true")
    a = ap.parse_args()
    W.FIRM = a.firm
    slips = load(a.xlsx, set(filter(None, a.slips.split(","))))
    d = lambda v: f"{len(str(v))}자리"
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
        sa = W.open_slip(c); sa.bring_to_front()
        for name, s in slips.items():
            y, mm, dd = s["date"]
            rows = W.show_period(sa, mm + dd, mm + dd)
            print(f"== {name} {y}-{mm}-{dd} (그날 기존 {len(rows) - 1}줄)")
            for ln in s["lines"]:
                print(f"  {ln['side']} {ln['code']} {ln['name']} {d(ln['amt'])} | {ln['remark']}")
            if same_slip_exists(rows, mm + dd, s["lines"][0]["remark"]):
                raise Stop(f"{name}: 같은 날 같은 적요 전표가 이미 있음 — 두 번 넣기 방지로 멈춤")
            if not a.apply:
                writes = []
                sa.on("request", lambda r: writes.append(r.url) if r.method in ("POST", "PUT", "DELETE") and "sabk0102" in r.url else None)
                for ln in s["lines"]:
                    try:
                        nm = put_line(sa, ln, mm, dd, probe=True)
                    finally:
                        try:
                            sa.evaluate("() => Grids.getActiveGrid().cancel()")
                        except Exception:
                            pass
                        W.show_period(sa, mm + dd, mm + dd)   # 저장 안 된 새 줄 버림
                    ok = nm and nm.replace(" ", "") == ln["name"].replace(" ", "")
                    print(f"  계정 확인 {ln['code']}: 화면 '{nm}' — {'맞음' if ok else '★다름'}")
                    if not ok:
                        raise Stop(f"{ln['code']} 화면 이름 '{nm}' ≠ 입력표 '{ln['name']}'")
                left = [r for r in rows_of(sa) if not r.get("da_date") and (r.get("month") or r.get("cd_acctit"))]
                print(f"  미리보기 중 저장 요청 {len(writes)}건, 남은 새 줄 값 {len(left)}")
                if writes or left:
                    raise Stop("미리보기인데 저장 요청이 나갔거나 새 줄 값이 남음 — 사람 확인")
                continue
            before = {(r.get("no_acct")) for r in rows if r.get("da_date")}
            for ln in s["lines"]:
                put_line(sa, ln, mm, dd)
                sa.wait_for_timeout(1500)
            rows = W.show_period(sa, mm + dd, mm + dd)
            mine = [r for r in rows if r.get("no_acct") not in before and r.get("da_date")]
            nos = {r.get("no_acct") for r in mine}
            want = sorted((GUBN[l["side"]], l["code"], l["amt"]) for l in s["lines"])
            have = sorted((str(r.get("ty_gubn")), str(r.get("cd_acctit")), int(r.get(COL["차변" if str(r.get("ty_gubn")) == "3" else "대변"]) or 0)) for r in mine)
            print(f"  재조회: 새 전표 번호 {sorted(nos)}, 줄 {len(mine)} — {'입력표와 같음' if have == want and len(nos) == 1 else '★다름 — 사람 확인'}")
            if have != want or len(nos) != 1:
                raise Stop(f"{name} 재조회 결과가 입력표와 다름")
    print("끝 (" + ("실제 입력" if a.apply else "미리보기 — 쓰기 없음") + ")")


if __name__ == "__main__":
    try:
        main()
    except Stop as e:
        print(f"멈춤 — {e}"); sys.exit(1)
