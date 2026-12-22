# 아이러브안과 2026 세금과공과(81700) 안분 고치기 — 안분 미리보기 xlsx 의 '인출금으로'·'나눔' 줄대로 (2026-12-20, 사용자 '실제 수정')
# python -I fix.py [--only 20260731:28] [--apply]   (--apply 없으면 할 일만 보임)
# 인출금으로: 그 전표 차변 81700 줄 계정 → 33800.
# 나눔: 차변 81700 줄 자리에 Insert → 33800 줄(나머지 금액, 적요 '신사동 609-4 (비율)') 넣고, 81700 금액을 안과 몫으로 줄임.
# 다시 돌리면 이미 된 전표는 건너뜀. 칸 쓰기는 W.edit(편집칸 값이 지금 값과 같을 때만, Esc 안 씀). 전표마다 재조회 대조.
import sys, os, re, argparse
sys.path.insert(0, r"C:\hometax-axtax")
import openpyxl
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "아이러브안과의원"
XLSX = os.path.join(os.path.expanduser("~"), "Desktop", "아이러브 안과 추가자료", "아이러브안과_세금과공과_안분_미리보기_20261220_5.xlsx")
RATIO = {"20260731": "546.61/714.65", "20260929": "546.61/887.69"}   # 나눔 적요(2025 과 같은 모양)
ap = argparse.ArgumentParser(); ap.add_argument("--only"); ap.add_argument("--apply", action="store_true"); a = ap.parse_args()

jobs = []
for r in openpyxl.load_workbook(XLSX, data_only=True).active.iter_rows(min_row=3, values_only=True):
    if r[5] in ("인출금으로", "나눔"):
        jobs.append(dict(kind=r[5], date=str(r[0]), no=int(r[1]), tot=int(r[4]), keep=int(r[6]), out=int(r[7])))
if a.only:
    jobs = [j for j in jobs if f"{j['date']}:{j['no']}" == a.only]
assert all(j["keep"] + j["out"] == j["tot"] for j in jobs)
print("할 전표", len(jobs), {k: sum(j["kind"] == k for j in jobs) for k in ("인출금으로", "나눔")}, flush=True)

amt = lambda r: int(str(r.get("mn_bungae1") or r.get("mn_bungae2") or 0).replace(",", "") or 0)
grid = lambda sa: sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
def slip(g, j):
    return [i for i, r in enumerate(g) if str(r.get("da_date")) == j["date"] and int(r.get("no_acct") or 0) == j["no"]]

def want_of(j):
    return sorted([("81700", j["keep"]), ("33800", j["out"])] if j["kind"] == "나눔" else [("33800", j["tot"])])

def debits(g, idx):
    return sorted((g[i]["cd_acctit"], amt(g[i])) for i in idx if str(g[i]["ty_gubn"]) == "3")

def check(sa, j):
    sa.wait_for_timeout(1500)
    g = W.show_period(sa, j["date"][4:], j["date"][4:]); idx = slip(g, j)
    cr = sum(amt(g[i]) for i in idx if str(g[i]["ty_gubn"]) == "4")
    ok = debits(g, idx) == want_of(j) and cr == j["tot"]
    print("  재조회", "같음" if ok else f"다름 — 차변 {[(c, len(str(v))) for c, v in debits(g, idx)]} 대변합 {'같음' if cr == j['tot'] else '다름'}", flush=True)
    if not ok: raise W.Stop("재조회가 계획과 다름 — 멈춤")
    return g

with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    head = lambda x: x.evaluate("()=>document.body.innerText.slice(0,400)")
    if not [x for x in c.pages if "smarta.wehago.com/#/smarta/account" in x.url and W.FIRM in head(x) and "(급여)" not in head(x)]:
        # 같은 번호로 '(급여)' 회사도 있어 firm_tab 이 못 고름 → 상호+번호 줄로 SmartA 먼저 엶(4대보험예수금/gl_dump.py 방식)
        from axtax_common import wehago_main, is_login
        m = wehago_main(c)
        for x in m.locator("button.mainDialog2__close:visible").all(): x.click(); m.wait_for_timeout(800)
        box = m.get_by_placeholder(re.compile(r"^회사명, 사업자등록번호"))
        box.fill(""); m.wait_for_timeout(300); box.fill(W.FIRM); box.press("Enter"); m.wait_for_timeout(4000)
        b = m.locator("button.btn_quick:visible", has_text="회계")
        rowtxt = "e=>{let n=e;for(let k=0;k<8&&n;k++){n=n.parentElement;if(n&&n.innerText&&n.innerText.length>30)break}return n?n.innerText:''}"
        hit = [i for i in range(b.count()) if re.match(rf"\s*{W.FIRM}\s+139-99-61707", b.nth(i).evaluate(rowtxt))]
        if len(hit) != 1: raise W.Stop(f"검색 결과 '{W.FIRM}' 줄 {len(hit)}개")
        with c.expect_page(timeout=60000) as np: b.nth(hit[0]).click()
        s0 = np.value; s0.wait_for_load_state("domcontentloaded"); s0.wait_for_timeout(7000)
        if is_login(s0) or W.FIRM not in head(s0) or "(급여)" in head(s0): raise W.Stop("SmartA 로그인 화면이거나 다른 회사")
    sa = W.open_slip(c); sa.bring_to_front()
    if W.FIRM not in head(sa) or "(급여)" in head(sa): raise W.Stop("일반전표 탭이 다른 회사")
    cur = None; done = 0
    for j in jobs:
        if j["date"] != cur:
            g = W.show_period(sa, j["date"][4:], j["date"][4:]); cur = j["date"]
        else:
            g = grid(sa)
        idx = slip(g, j); have = debits(g, idx)
        cr = [i for i in idx if str(g[i]["ty_gubn"]) == "4"]
        crsum = sum(amt(g[i]) for i in cr)
        if have == want_of(j) and crsum == j["tot"]:
            print(f"{j['date']}-{j['no']} 이미 됨 — 건너뜀", flush=True); continue
        if have != [("81700", j["tot"])] or len(cr) != 1 or crsum != j["tot"]:
            raise W.Stop(f"{j['date']}-{j['no']} 전표 모양이 미리보기와 다름 (차변 {[(c_, len(str(v))) for c_, v in have]}, 대변 {len(cr)}줄)")
        d = [i for i in idx if str(g[i]["ty_gubn"]) == "3"][0]
        print(f"{j['date']}-{j['no']} {j['kind']}" + (f" (33800 줄 넣고 81700 줄임)" if j["kind"] == "나눔" else " (계정 81700→33800)"), flush=True)
        if not a.apply: continue
        if j["kind"] == "인출금으로":
            W.edit(sa, d, "cd_acctit", "81700", "33800")
        else:
            sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {d}, column: 'cd_acctit'}}); g.setFocus(); }}"); sa.wait_for_timeout(800)
            sa.keyboard.press("Insert"); sa.wait_for_timeout(1500)
            dl = [t.strip()[:60] for t in sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").all_inner_texts()]
            if dl: raise W.Stop(f"Insert 뒤 창 {dl}")
            g = grid(sa); new = [i for i, r in enumerate(g) if r.get("lineInsert") == "1"]
            if new != [d] or int(g[d].get("no_acct") or 0) != j["no"]: raise W.Stop(f"새 줄 위치 {new} — {d} 아님")
            for col, v in (("ty_gubn", "3"), ("cd_acctit", "33800"), ("mn_bungae1", j["out"]), ("nm_remark", f"신사동 609-4 ({RATIO[j['date']]})")):
                now = str(grid(sa)[d].get(col) or "").replace(",", "")
                if now != str(v): W.edit(sa, d, col, "" if now in ("0", "None") else now, v)
            g = grid(sa); k = [i for i in slip(g, j) if str(g[i]["ty_gubn"]) == "3" and g[i]["cd_acctit"] == "81700"]
            if len(k) != 1: raise W.Stop(f"81700 줄 {len(k)}개")
            W.edit(sa, k[0], "mn_bungae1", amt(g[k[0]]), j["keep"])
        check(sa, j); cur = j["date"]; done += 1
print("끝 — 고친 전표", done)
