# -*- coding: utf-8 -*-
"""명령: "한국대학봉사회 임대차정리" (2026-12-08 사용자 지정, 화면지도 섹션 35)
위하고 한 번 붙어서 매입매출전표(SABK0103, 매출 'NNN호임대료') + 일반전표(SABK0102, 임대보증금 29400·선수보증금 26300·미수금 12000)를 읽고
바탕화면 한국대학봉사회_임대차정리_YYYYMMDD.xlsx 한 파일에 정리, 저장 뒤 재검사.
  시트 퇴거입주   거래처별 1~12월 청구 ●, 입주/퇴거/계속, 임대보증금 받음·반환, 확인할 점(빨강)
  시트 보증금후보 미수금 중 임대보증금 짐작 줄(100만↑·10만 단위, 같은 금액 보증금 있거나 월세 배수 아님. 뺌: 3달 넘게 입금·차입·부원모터스)
  시트 코드다름   보증금 줄이 같은 호수·이름 매출 거래처와 다른 코드
  시트 거래처빈줄 임대보증금 거래처 빈 줄(새 임차인 짐작 — 거래처 등록은 사람)
사용: python -I rental_tidy_axtax.py                     읽기만(약 2~3분, 매입매출전표는 오늘 받은 것 있으면 다시 안 읽음 → 약 50초)
      python -I rental_tidy_axtax.py --fresh             매입매출전표도 다시 읽기
      python -I rental_tidy_axtax.py --apply acct|code   ★쓰기(사람이 보증금후보·코드다름 시트를 보고 승인한 뒤) [--max 1 먼저]
      python -I rental_tidy_axtax.py --back 20260131:10,…  임대보증금 → 미수금 되돌림(날짜:전표)
쓰기는 같은 세션의 그리드에서 바로(맞는 줄이 딱 하나·편집칸 값이 예상값일 때만), 끝에 재조회 대조 후 엑셀 다시 만듦.
부품: debug_explore\\채권채무코드\\ move_inout_sheet(build·save) · deposit_fix(plan_acct·plan_code·apply_on)."""
import sys, os, re, json, argparse, datetime, collections
HERE = os.path.dirname(os.path.abspath(__file__))
LIB = os.path.join(HERE, "debug_explore", "채권채무코드")
sys.path.insert(0, HERE); sys.path.insert(0, LIB)
import openpyxl
from openpyxl.styles import Font
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
import ilove_slip_axtax as L
import move_inout_sheet as MS
import deposit_fix as F

sys.stdout.reconfigure(encoding="utf-8")
FIRM = "한국대학봉사회"
W.FIRM = FIRM
DEP = ("29400", "26300")
say = W.say


def read_slips(sa, year, upto):
    """같은 탭을 SABK0103 으로 옮겨 1~upto월 한 달씩(반년은 응답이 커서 못 읽음) → 목록. 열면 '월별'이라 '기간' 먼저."""
    L.YEAR = year
    sa.evaluate("() => { location.hash = location.hash.replace(/SABK\\d{4}/, 'SABK0103'); }"); sa.wait_for_timeout(7000)
    if "SABK0103" not in sa.url:
        raise W.Stop("매입매출전표입력으로 못 옮김")
    L.cancel_cfg(sa)
    sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)
    rows = []
    for m in range(1, upto + 1):
        r, _ = L.query(sa, m); rows += r; sa.wait_for_timeout(2000)
    return rows


def sheets(G, S, path):
    D = [r for r in G if str(r.get("cd_acctit", ""))[:3] in ("294", "263", "120")]
    rows, last, rent = MS.build(S, [r for r in D if r["cd_acctit"] in DEP])
    MS.save(rows, last, path)
    acct, code = F.plan_acct(D, S), F.plan_code(D, S)
    blank = sorted([r for r in D if r["cd_acctit"] == "29400" and not (r.get("cd_trade") or "").strip()], key=lambda r: (r["da_date"], r["no_acct"]))
    wb = openpyxl.load_workbook(path)
    for name, items, extra in (("보증금후보", [t[0] for t in acct], "→ 29400 임대보증금"), ("코드다름", [t[0] for t in code], "→ 매출 거래처 코드"),
                               ("거래처빈줄", blank, "거래처 등록 뒤 사람이")):
        ws = wb.create_sheet(name)
        ws.append(["날짜", "전표", "계정", "구분(3출금·4입금)", "적요", "거래처코드", "거래처", "금액", "바꿀 것", "새 코드" if name == "코드다름" else ""])
        new = {id(t[0]): t[3] for t in code}
        for r in items:
            ws.append([r["da_date"], r["no_acct"], r["cd_acctit"], r["ty_gubn"], r.get("nm_remark"), MS.c10(r.get("cd_trade")), r.get("nm_trade"),
                       F.a_(r), extra, new.get(id(r), "")])
        for c in ws[1]: c.font = Font(bold=True)
        for c in ws["H"][1:]: c.number_format = "#,##0"
        for col, w in zip("ABCDEFGHIJ", (10, 6, 7, 8, 22, 12, 24, 13, 20, 12)): ws.column_dimensions[col].width = w
    wb.save(path)
    # 저장 뒤 재검사
    wb = openpyxl.load_workbook(path)
    got = list(wb["퇴거입주"].iter_rows(min_row=2, values_only=True))
    assert len(got) == len(rows) and sum(r[19] or 0 for r in got) == sum(int(s.get("mn_sum") or 0) for s in rent), "퇴거입주 임대료 합 다름"
    gin = sum(int(r.get("mn_bungae2") or 0) for r in D if r["cd_acctit"] == "29400" and (r.get("cd_trade") or "").strip())
    assert sum(r[20] or 0 for r in got) == gin, "퇴거입주 보증금 받음 합 다름"
    for name, n in (("보증금후보", len(acct)), ("코드다름", len(code)), ("거래처빈줄", len(blank))):
        assert wb[name].max_row - 1 == n, f"{name} 줄 수 다름"
    chk = collections.Counter(x.split(" 0")[0] if x.startswith("보증금은") else x for r in rows for x in r["확인"].split("; ") if x)
    return {"last": last, "상태": dict(collections.Counter(r["상태"] for r in rows)), "확인": dict(chk),
            "보증금후보": len(acct), "코드다름": len(code), "거래처빈줄": len(blank)}, acct, code, D


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--year", type=int, default=datetime.date.today().year)
    ap.add_argument("--fresh", action="store_true", help="매입매출전표를 오늘 받은 것이 있어도 다시 읽기")
    ap.add_argument("--apply", choices=["acct", "code"])
    ap.add_argument("--back", help="임대보증금 → 미수금 되돌릴 줄 날짜:전표,…")
    ap.add_argument("--max", type=int)
    a = ap.parse_args()
    t0 = datetime.datetime.now()
    today = f"{datetime.date.today():%m%d}" if a.year == datetime.date.today().year else "1231"
    stamp = f"{datetime.date.today():%Y%m%d}"
    sj = os.path.join(LIB, f"sabk0103_목록_{FIRM}_{a.year}.json")
    out = os.path.join(os.path.expanduser("~"), "Desktop", f"{FIRM}_임대차정리_{stamp}.xlsx")
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
        sa = W.open_slip(c); sa.bring_to_front()
        reuse = not a.fresh and os.path.exists(sj) and datetime.date.fromtimestamp(os.path.getmtime(sj)) == datetime.date.today()
        if reuse:
            S = json.load(open(sj, encoding="utf-8")); say(f"매입매출전표 오늘 받은 것 씀 {len(S)}줄 (--fresh 면 다시 읽음)")
        else:
            S = read_slips(sa, a.year, int(today[:2])); json.dump(S, open(sj, "w", encoding="utf-8"), ensure_ascii=False)
            say(f"매입매출전표 {len(S)}줄 읽음")
            sa = W.open_slip(c)   # 일반전표로 돌아옴 — 쓰기는 이 그리드에서
        G = W.show_period(sa, "0101", today)
        if not G or str(G[0].get("da_date", ""))[:4] != str(a.year):
            raise W.Stop("일반전표 조회 결과가 그 해가 아님 / 0줄")
        say(f"일반전표 {len(G)}줄")
        if a.apply or a.back:
            D = [r for r in G if str(r.get("cd_acctit", ""))[:3] in ("294", "263", "120")]
            if a.back:
                want = set(a.back.split(","))
                todo = [(r, "cd_acctit", "29400", "120", lambda g: g.get("cd_acctit") == "12000") for r in D
                        if r["cd_acctit"] == "29400" and f"{r['da_date']}:{r['no_acct']}" in want]
                if len(todo) != len(want):
                    raise W.Stop(f"되돌릴 줄 {len(want)}개 중 임대보증금 줄로 찾은 것 {len(todo)}개 — 멈춤")
            else:
                todo = (F.plan_acct if a.apply == "acct" else F.plan_code)(D, S)
            todo = todo[:a.max]
            say(f"{a.back and '되돌림' or a.apply}: {len(todo)}줄")
            if todo:
                G = F.apply_on(sa, G, todo)
        try:
            res, *_ = sheets(G, S, out)
        except PermissionError:   # 엑셀로 열려 있음
            out = out.replace(".xlsx", f"_{datetime.datetime.now():%H%M}.xlsx"); res, *_ = sheets(G, S, out)
    say(f"재검사 통과 — 마지막 청구 {res['last']}월, 상태 {res['상태']}")
    say(f"확인할 점 {res['확인']}")
    say(f"보증금후보 {res['보증금후보']} · 코드다름 {res['코드다름']} · 거래처빈줄 {res['거래처빈줄']}")
    # 개선점 찾기 — 다음에 고칠 거리(사람에게 보고)
    tips = []
    if res["보증금후보"]: tips.append(f"보증금후보 {res['보증금후보']}줄 — 보고 승인하면 --apply acct (아니면 뺄 규칙 추가)")
    if res["코드다름"]: tips.append(f"코드다름 {res['코드다름']}줄 — 승인하면 --apply code")
    if res["거래처빈줄"]: tips.append(f"거래처빈줄 {res['거래처빈줄']}줄 — 새 임차인 거래처 등록 뒤 '채권채무코드'에 임대보증금 넣기 검토")
    if res["last"] < int(today[:2]) - 1: tips.append(f"매출 임대료가 {res['last']}월까지만 — 그 뒤 달 전표 입력 뒤 다시 돌리면 입주·퇴거가 정확해짐")
    for t in tips: say("개선점: " + t)
    say(f"{out}  ({(datetime.datetime.now() - t0).seconds}초)")


if __name__ == "__main__":
    try:
        main()
    except W.Stop as e:
        say(f"멈춤 — {e}"); sys.exit(1)
