# -*- coding: utf-8 -*-
"""읽기만: 한미에프앤에프 급여자료입력(SWSA0101) 지급일 PAYDAY 줄 '엑셀 내려받기' → 사람별 차인지급액 ↔ 일반전표 급여 송금(보통예금 대변/미지급비용 차변, 적요=이름).
위하고에 쓰는 동작 없음(Esc 안 씀). 결과 pay_<지급일>.json·바탕화면 한미에프앤에프_급여지급대조_<지급일>.xlsx. 2026-12-18
사용: python -I pay_check.py [20261207] [--reuse]"""
import sys, os, json, re, tempfile, datetime as dt
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, ROOT); sys.path.insert(0, HERE); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
args = [a for a in sys.argv[1:] if not a.startswith("--")]
PAYDAY = args[0] if args else "20261207"          # 통장 송금일(전표)
WDAY = args[1] if len(args) > 1 else PAYDAY         # 위하고 급여자료 지급일(한미는 11월 귀속 = 20261210, 송금은 12/7)
J = os.path.join(HERE, f"pay_{PAYDAY}.json")

if "--reuse" not in sys.argv:
    from playwright.sync_api import sync_playwright
    import dohwa_payroll_check_axtax as dp
    from wehago_paystmt_sheet_axtax import open_screen, paydays
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
        main = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
        assert len(main) == 1, f"위하고 메인 탭 {len(main)}개"
        sa, why = open_screen(c, main[0], "3018613891", "한미에프앤에프")
        if not sa: raise SystemExit(why)
        y = int(PAYDAY[:4]); found = None
        for rm in (int(WDAY[4:6]) - 1 or 12,):     # 귀속 전월만 (다른 달로 옮기면 창 닫기가 필요 — 닫기 버튼 이름 없음, Esc 금지)
            d, days = paydays(sa, y if rm <= int(WDAY[4:6]) else y - 1, rm)
            if d is None: raise SystemExit(days)
            print(f"귀속 {rm}월 지급일 목록:", [(re.sub(r'\D', '', str(x.get('dt_pay')))[:8], x.get('fg_pay')) for x in days])
            hit = [x for x in days if re.sub(r"\D", "", str(x.get("dt_pay")))[:8] == WDAY]
            if len(hit) > 1: raise SystemExit(f"귀속 {rm}월에 지급일 {PAYDAY} 줄 {len(hit)}개 — 사람이 정해야 함")
            if hit:
                found = (rm, str(hit[0].get("fg_pay")), d, days); break
        if not found: raise SystemExit(f"위하고 지급일 {WDAY} 줄 없음")
        rm, fg, d, days = found
        dp.paydays = lambda *_: (d, days)          # 이미 연 지급일 창을 그대로 씀
        path, j = dp.download_run(sa, y, rm, WDAY, fg, tempfile.mkdtemp())
        people = dp.read_down(path)
        json.dump({"귀속": rm, "구분": fg, "people": people}, open(J, "w", encoding="utf-8"), ensure_ascii=False)
        print(f"귀속 {rm}월 구분 {fg} 위하고 지급일 {WDAY} → {len(people)}명")
        sa.close()

W = json.load(open(J, encoding="utf-8"))
people = W["people"]
key = next(k for k in next(iter(people.values())) if "차인" in k)
slips = [r for r in json.load(open(os.path.join(HERE, "slip_2026.json"), encoding="utf-8")) if r.get("month")]
pd_ = dt.date(int(PAYDAY[:4]), int(PAYDAY[4:6]), int(PAYDAY[6:]))
near = lambda r: 0 <= (dt.date(r["year"], r["month"], r["day"]) - pd_).days <= 3
paid = {}
for r in slips:
    if near(r) and str(r["cd_acctit"]).startswith("262") and (r.get("nm_trade") or "").strip() == "급여" and r.get("mn_bungae1"):
        paid.setdefault(re.sub(r"\s", "", r.get("nm_remark") or ""), []).append((f'{r["month"]}/{r["day"]}', r["no_acct"], int(r["mn_bungae1"])))
nk = lambda s: re.sub(r"\s|\(.*?\)|º", "", str(s)).upper()   # 대장 이름 끝 º 표시 뗌
rows = []
for name in sorted(set(map(nk, people)) | set(map(nk, paid))):
    w = next((v[key] for k, v in people.items() if nk(k) == name), None)
    s = paid.get(name) or next((v for k, v in paid.items() if nk(k) == name), None)
    st = sum(x[2] for x in s) if s else None
    rows.append([name, w, st, ", ".join(f"{a} 전표{b}" for a, b, _ in s) if s else "", (st or 0) - (w or 0),
                 "같음" if w == st else "급여대장 없음" if w is None else "송금 없음" if st is None else "금액 다름"])
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "사람별"
ws.append([f"한미에프앤에프 지급일 {PAYDAY} — 위하고 급여대장(귀속 {W['귀속']}월 구분 {W['구분']}) {key} ↔ 일반전표 급여 송금(지급일~3일)"])
ws.append(["이름", f"급여대장 {key}", "송금(미지급비용 차변)", "전표", "차이(송금−대장)", "판정"])
for r in rows: ws.append(r)
ws.append(["합계", sum(r[1] or 0 for r in rows), sum(r[2] or 0 for r in rows), "", sum(r[4] for r in rows), ""])
for r in ws.iter_rows(min_row=3):
    for k in (1, 2, 4): r[k].number_format = "#,##0"
for k, w in zip("ABCDEF", (22, 18, 18, 22, 16, 12)): ws.column_dimensions[k].width = w
out = os.path.join(os.path.expanduser("~"), "Desktop", f"한미에프앤에프_급여지급대조_{PAYDAY}.xlsx")
wb.save(out)
w2 = openpyxl.load_workbook(out).active
assert w2.max_row - 3 == len(rows), "저장본 줄 수 다름"
from collections import Counter
print("사람", len(rows), "판정", dict(Counter(r[5] for r in rows)))
for r in rows:
    if r[5] != "같음": print(" ", r[0], r[5], r[3], "차이 자리", len(str(abs(r[4]))))
print("저장(재검사 같음)", out)
