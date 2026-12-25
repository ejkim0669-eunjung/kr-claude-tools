"""한길세무포털 신용카드 승인됐는데 입금 안 된 건 찾기 (읽기만).
세무포털 월별조회(카드 승인) + 정산내역조회(정산일) ↔ 위하고 본점 일반전표·통장 저장본 → 바탕화면 엑셀.
사용: python -I semuportal_card_deposit_axtax.py YYYY [YYYY …]  |  --selftest
로그인된 세무포털 탭(9333) 안에서 fetch 로 읽는다(새 탭은 응답이 멈춤, 2026-12-25).
장부 저장본은 wehago_yeoksam_ar_axtax.py 미리보기가 갱신한다."""
import sys, os, re, json, time, datetime, collections
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
sys.stdout.reconfigure(encoding="utf-8")
GL = os.path.join(HERE, "debug_explore", "세무포털", "일반전표_세무법인역삼_본점.json")
GL_OLD = os.path.join(HERE, "debug_explore", "세무포털", "일반전표_세무법인역삼_미수금정리용.json")   # 2024.07~2025.06, 통장 자료 대신 보통예금 차변
BANK_OLD = os.path.join(HERE, "debug_explore", "역삼매입통장", "bank_past.json")   # 2025.07~2026.06, bank_past.py 가 만듦
BANK = os.path.join(HERE, "debug_explore", "역삼매입통장", "bank.json")
SITE = os.path.join(HERE, "세무포털_미수금")
JS = """async([u,b])=>{const r=await fetch('/cms/payment/'+u,{method:'POST',body:new URLSearchParams(b),signal:AbortSignal.timeout(20000)});
const d=new DOMParser().parseFromString(await r.text(),'text/html');
return {ok:r.status==200&&!d.querySelector('input[type=password]'),rows:[...d.querySelectorAll('table tr')].map(t=>[...t.cells].map(c=>c.textContent.trim().replace(/\\s+/g,' ')))}}"""
num = lambda s: int(float(re.sub(r"[^\d.-]", "", str(s or "")) or 0))   # 지난 기수 통장은 "107459.0" 꼴
day = lambda s: re.sub(r"\D", "", str(s or ""))[:8]
norm = lambda s: re.sub(r"\(주\)|주식회사|\s", "", s or "")


def net(dep, amt):
    """통장에는 카드 수수료를 뗀 금액이 들어온다(2026년 2.31%). 5%까지 허용."""
    return amt * 0.95 <= dep <= amt


def judge(aps, settle, gl, bank, today, glr, bkr):
    """aps=[(승인일,회원명,금액)] → 판정 줄. 전표·통장 줄은 한 번씩만 쓴다. glr·bkr=(첫날,끝날) 자료 범위."""
    gl = [r for r in gl if str(r["cd_acctit"]) in ("10800", "11200") and num(r["mn_bungae2"]) > 0]
    tot, out = collections.Counter(), []
    for d, _, a in aps: tot[settle.get(d)] += a
    dep = collections.defaultdict(list)
    for r in bank:
        if num(r["deposit_amount"]) > 0 and "카드자동집금" in str(r["deal_abstract"]): dep[day(r["da_sbook"])].append(num(r["deposit_amount"]))
    inr = lambda s, rs: any(a <= s <= z for a, z in rs)
    for d, n, a in aps:
        s = settle.get(d); g = b = ""
        if s and s <= today:
            hit = next((r for r in gl if str(r["da_date"]) == s and norm(r["nm_trade"]) == norm(n) and num(r["mn_bungae2"]) == a), None)
            if hit: gl.remove(hit)
            g = "있음" if hit else "없음" if inr(s, glr) else "자료 없음"
            one = next((x for x in dep[s] if net(x, a)), None)
            b = "있음" if one or any(net(x, tot[s]) for x in dep[s]) else "없음" if inr(s, bkr) else "자료 없음"
            if one and not any(net(x, tot[s]) for x in dep[s]): dep[s].remove(one)   # 건별 입금은 한 번만
        v = ("확인필요(정산내역 없음)" if not s else "정산일 전" if s > today else "입금확인" if b == "있음"
             else "미입금" if b == "없음" and g != "있음" else "확인필요")
        out.append([d, n, a, s or "", g, b, v])
    return out


def failed(fail, aps, gl, bank):
    """승인 안 된 건을 회원별로. 첫 실패 뒤 카드 승인·장부 입금(카드자동집금 제외)·통장 입금(이름이 적요에 있는 것) 흔적을 붙인다."""
    by = collections.defaultdict(list)
    for r in fail: by[r[1]].append(r)
    out = []
    for n, v in by.items():
        k, a, z = norm(n), v[0][0], v[-1][0]
        ok = [d for d, m, _ in aps if norm(m) == k and d > z]
        g = sorted((str(r["da_date"]), num(r["mn_bungae2"])) for r in gl if str(r["cd_acctit"]) in ("10800", "11200", "12000") and num(r["mn_bungae2"]) > 0
                   and str(r["da_date"]) > a and "카드자동집금" not in str(r["nm_remark"]) and k in (norm(r["nm_trade"]), norm(r["nm_remark"])))
        b = sorted((day(r["da_sbook"]), num(r["deposit_amount"])) for r in bank if num(r["deposit_amount"]) > 0 and day(r["da_sbook"]) > a and k in norm(str(r["deal_abstract"])))
        why = collections.Counter(r[4] for r in v)
        out.append([n, len(v), a, z, sum(r[2] for r in v), ", ".join(f"{x} {c}" for x, c in why.most_common()),
                    f"있음 ({ok[0]}부터 {len(ok)}건)" if ok else "없음",
                    len(g), sum(x[1] for x in g), g[-1][0] if g else "", len(b), sum(x[1] for x in b), b[-1][0] if b else "",
                    "승인 뒤 취소한 건 — 실패 아님" if all(r[3] == "취소성공" for r in v) else "카드 승인 재개" if ok else "다른 방법 입금 흔적 — 실패분인지 확인" if g or b else "입금 흔적 없음 — 청구 확인"])
    return sorted(out, key=lambda r: r[3], reverse=True)


def selftest():
    q = failed([("20260130", "(주)가", 100, "승인실패", "거래정지카드"), ("20260228", "(주)가", 100, "승인실패", "거래정지카드"), ("20260130", "나", 50, "승인실패", "통신")],
               [("20260301", "나", 50)], [dict(cd_acctit="10800", mn_bungae2=100, da_date=20260305, nm_trade="가", nm_remark="가")], [])
    assert {r[0]: (r[1], r[4], r[7], r[-1][:2]) for r in q} == {"(주)가": (2, 200, 1, "다른"), "나": (1, 50, 0, "카드")}, q
    g = [dict(cd_acctit="10800", mn_bungae2=100, da_date=20260707, nm_trade="(주)가")]
    b = [dict(da_sbook="20260707", deposit_amount="98.0", deal_abstract="카드자동집금")]
    ap = [("20260630", "가", 100), ("20260730", "가", 100), ("20261220", "가", 100), ("20260130", "가", 100)]
    st = {"20260630": "20260707", "20260730": "20260806", "20261220": "20261228", "20260130": "20260206"}
    r = [x[-1] for x in judge(ap, st, g, b, "20261225", [("20260701", "20261223")], [("20260701", "20261223")])]
    assert r == ["입금확인", "미입금", "정산일 전", "확인필요"], r
    print("selftest 통과")


def site(year, today):
    """세무포털에서 그 해 정산내역·카드 승인 줄 → 저장본(지난해는 다시 안 받음)."""
    from playwright.sync_api import sync_playwright
    f = os.path.join(SITE, f"카드_{year}.json")
    if year < today[:4] and os.path.exists(f): return json.load(open(f, encoding="utf-8"))
    with sync_playwright() as p:
        b = p.chromium.connect_over_cdp("http://127.0.0.1:9333")
        pg = [x for c in b.contexts for x in c.pages if "semuportal.com/cms" in x.url and "popup" not in x.url]
        if not pg: raise SystemExit("세무포털 탭 없음 — 로그인은 사람")
        def get(u, body):
            r = pg[0].evaluate(JS, [u, body]); time.sleep(2)
            if not r["ok"]: raise SystemExit("세무포털 로그인 화면/오류 — 멈춤")
            q = [[c.strip() for c in x] for x in r["rows"]]
            return [x for x in q if len(x) == 10 and x[0].isdigit()]
        st = []
        for a, z in (("01/01", "03/31"), ("04/01", "06/30"), ("07/01", "09/30"), ("10/01", "12/31")):   # 한 번에 10줄만 나와 분기로 나눔
            q = get("charge/charge010.do", dict(t_flag="Y", act="", searchMethod1="padt", searchMethod2="05", searchDate1=f"{year}/{a}", searchDate2=f"{year}/{z}"))
            if q and int(q[0][0]) != len(q): raise SystemExit("정산내역이 10줄을 넘어 잘림 — 기간을 더 나눌 것")
            st += q
        card = [x for m in range(1, 13) if f"{year}{m:02d}" <= today[:6]
                for x in get("pay/paylist020.do?act=list", dict(t_flag="Y", searchYear=year, searchMonth=f"{m:02d}")) if "카드" in x[6]]
    if not card: raise SystemExit(f"{year} 카드 줄 0 — 조회 조건 확인")
    json.dump([st, card], open(f, "w", encoding="utf-8"), ensure_ascii=False)
    print(year, "정산", len(st), "카드", len(card), dict(collections.Counter(x[5] for x in card)), flush=True)
    return st, card


def books():
    """전표·통장 저장본을 한 줄로 → (전표, 통장, 전표 기간들, 통장 기간들)."""
    gl = [r for r in json.load(open(GL, encoding="utf-8")) if r.get("da_date")]
    old = [r for r in json.load(open(GL_OLD, encoding="utf-8")) if r.get("da_date")]
    rng = lambda v: (min(v), max(v))
    glr = [rng([str(r["da_date"]) for r in x]) for x in (old, gl)]
    bank, bkr = [], [glr[0]]
    for r in old:
        if str(r["cd_acctit"]) == "10300" and "카드자동집금" in str(r.get("nm_remark")) and num(r["mn_bungae1"]) > 0:
            bank.append(dict(da_sbook=str(r["da_date"]), deposit_amount=r["mn_bungae1"], withdraw_amount=0, deal_abstract="카드자동집금"))
    for x in (json.load(open(BANK_OLD, encoding="utf-8"))["20250701"], json.load(open(BANK, encoding="utf-8"))):
        x = [r for r in x if r.get("da_sbook") and (num(r["deposit_amount"]) or num(r["withdraw_amount"]))]
        bank += x; bkr.append(rng([day(r["da_sbook"]) for r in x]))
    return gl + old, bank, glr, bkr


def main(years):
    from openpyxl import Workbook, load_workbook
    t0 = time.time(); today = datetime.date.today().strftime("%Y%m%d")
    st, card = [], []
    for y in years:
        a, b = site(y, today); st += a; card += b
    settle = {day(x[2]): day(x[3]) for x in st}
    ap = sorted((day(x[3]), x[2], num(x[4])) for x in card if x[5] in ("승인성공", "매입성공"))
    fail = sorted((day(x[3]), x[2], num(x[4]), x[5], x[9] or x[5]) for x in card if x[5] not in ("승인성공", "매입성공"))
    gl, bank, glr, bkr = books()
    out = judge(ap, settle, gl, bank, today, glr, bkr)
    print("사이트 정산 입금건수 합", sum(num(x[6]) for x in st), "= 승인성공", len(ap), "| 금액 같음", sum(num(x[7]) for x in st) == sum(a[2] for a in ap))
    print("전표 자료", glr, "통장 자료", bkr)
    print("판정", dict(collections.Counter(r[-1] for r in out)), "/ 승인 안 됨", len(fail))
    print("해별", {y: dict(collections.Counter(r[-1] for r in out if r[0][:4] == y)) for y in years})
    for r in out:
        if r[-1] != "입금확인" and r[5] != "자료 없음": print("  ", r[0], r[1], "정산일", r[3], "전표", r[4], "통장", r[5], r[6])
    wb = Workbook(); ws = wb.active; ws.title = "승인-입금 대조"
    ws.append(["승인일", "회원명", "승인금액", "정산일", "위하고 전표", "통장 입금", "판정"])
    for r in out: ws.append(r)
    w2 = wb.create_sheet("승인 안 된 건 전체"); w2.append(["결제일", "회원명", "신청금액", "상태", "사유"])
    for r in fail: w2.append(r)
    w4 = wb.create_sheet("승인 안 된 건 회원별", 1)
    w4.append(["회원명", "실패 건수", "첫 실패일", "마지막 실패일", "실패 신청금액 합", "사유(건수)", "마지막 실패 뒤 카드 승인", "장부 입금 건수", "장부 입금액", "장부 마지막 입금일", "통장 입금 건수", "통장 입금액", "통장 마지막 입금일", "정리"])
    F = failed(fail, ap, gl, bank)
    for r in F: w4.append(r)
    assert sum(r[1] for r in F) == len(fail) and sum(r[4] for r in F) == sum(r[2] for r in fail), "회원별 합이 원자료와 다름"
    for r in F: print("  실패", r[0], r[1], "건", r[2], "~", r[3], r[5], "| 카드 재개", r[6], "| 장부", r[7], r[9], "| 통장", r[10], r[12], "|", r[-1])
    w3 = wb.create_sheet("기준")
    for r in (*(["전표 자료 기간", *r] for r in glr), *(["통장 자료 기간", *r] for r in bkr), ["입금확인", "정산일에 통장 카드자동집금(수수료 뗀 금액, 그날 합계 또는 건별)이 있음"], ["미입금", "정산일이 지났는데 통장에 없음"], ["회원별 장부·통장 입금", "첫 실패일 다음날부터의 흔적(카드자동집금 제외). 어느 달 수수료를 받은 것인지는 알 수 없음"], ["확인필요", "장부 자료 기간 밖이거나 한쪽만 있음"]): w3.append(r)
    for w in wb:
        for c, k in zip("ABCDEFGHIJKLMN", (24, 12, 13, 14, 16, 44, 30, 14, 14, 18, 14, 14, 18, 40) if w is w4 else (22, 26, 14, 14, 14, 14, 24)): w.column_dimensions[c].width = k
        w.freeze_panes = "A2"
    for r in w4.iter_rows(min_row=2):
        for k in (4, 8, 11): r[k].number_format = "#,##0"
    for w in (ws, w2):
        for r in w.iter_rows(min_row=2, min_col=3, max_col=3): r[0].number_format = "#,##0"
    f = os.path.join(os.path.expanduser("~"), "Desktop", f"세무포털 카드승인 미입금_{today}.xlsx"); wb.save(f)
    back = [list(r) for r in load_workbook(f).worksheets[0].iter_rows(min_row=2, values_only=True)]
    print("저장본 재검사", "맞음" if [[x or "" for x in r] for r in back] == out else "틀림", f, "[시간]", round(time.time() - t0), "초")


if __name__ == "__main__":
    selftest() if "--selftest" in sys.argv else main(sys.argv[1:])
