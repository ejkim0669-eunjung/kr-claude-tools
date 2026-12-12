# -*- coding: utf-8 -*-
r"""투자금 확인 (읽기만): 위하고 SmartA 일반전표에서 투자금·사채·자본 계정 줄, 이자 지급 줄, 투자자 거래처의 다른 줄을 연도별로 찾는다.
python -I wehago_invest_check_axtax.py [--firm 도화기술] [--years 2025,2026]
- 기수가 다르면 SmartA 회계 홈의 기수 버튼으로 바꿔 읽고, 끝나면 올해 기수로 돌려 둔다 (화면지도 섹션 40).
- 금액은 화면·채팅에 자릿수만. 전체 줄은 debug_explore\<회사>_투자금\일반전표_YYYY.json, 결과는 결과_MMDD_HHMM.txt.
세법 판단(전환사채면 주식등변동상황명세서 불필요 등)은 사람이 결과를 보고 — 메모리 project_invest_check_command.md
"""
import sys, os, re, json, time, argparse, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wehago_research_salary_axtax as w
from playwright.sync_api import sync_playwright

sys.stdout.reconfigure(encoding="utf-8")
INVEST = re.compile(r"투자금|사채|자본금|주식발행|출자|증자|감자")   # 계정 이름
SIDE = {"3": "차", "4": "대", "1": "출", "2": "입"}
TODAY = datetime.date.today()


def hdr(sa):
    return " ".join(sa.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/기$|~/.test(b.innerText.trim())).map(b=>b.innerText.trim())"))


def set_year(c, y):
    """SmartA 회계 홈 → 기수 버튼 → 그 해 기수. 일반전표 화면에선 버튼이 막혀 있다."""
    sa, _ = w.firm_tab(c, "account")
    if f"{y}.01.01" in hdr(sa):
        return
    sa.mouse.click(29, 97); sa.wait_for_timeout(4000)   # 왼쪽 위 'A' = SmartA 홈
    m = re.search(r"\b0?(\d+)기\b", hdr(sa)); m2 = re.search(r"(\d{4})\.01\.01", hdr(sa))
    if not (m and m2):
        raise w.Stop(f"기수 머리 못 읽음: {hdr(sa)}")
    want = int(m.group(1)) + (y - int(m2.group(1)))   # 1년 기수 가정 (12월 결산 법인)
    sa.locator("button:visible", has_text=re.compile(r"^\s*\d+기\s*$")).first.click(); sa.wait_for_timeout(1500)
    it = sa.get_by_text(f"{want:02d}기", exact=True).locator("visible=true")
    if it.count() != 1:
        raise w.Stop(f"{want:02d}기 항목 {it.count()}개")
    it.first.click(); sa.wait_for_timeout(5000)
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all():
        b.click()
    if f"{y}.01.01" not in hdr(sa):
        raise w.Stop(f"기수 바꾼 뒤 머리가 {hdr(sa)} — {y} 아님")


def amt(r):
    return int(r.get("mn_bungae1") or r.get("mn_bungae2") or 0)


def d(v):
    return f"{len(str(abs(v)))}자리" if v else "0"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--firm", default="도화기술")
    ap.add_argument("--years", default=f"{TODAY.year - 1},{TODAY.year}")
    a = ap.parse_args()
    w.FIRM = a.firm
    years = [int(x) for x in a.years.split(",")]
    out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", f"{a.firm}_투자금")
    os.makedirs(out, exist_ok=True)
    logf = open(os.path.join(out, f"결과_{TODAY:%m%d}_{datetime.datetime.now():%H%M}.txt"), "w", encoding="utf-8")
    log = lambda s, full="": (print(s, flush=True), logf.write(s + (" " + full if full else "") + "\n"))
    data = {}
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(w.CDP).contexts[0]
        try:
            for y in years:
                set_year(c, y)
                sa = w.open_slip(c)
                if f"{y}.01.01" not in hdr(sa):
                    raise w.Stop(f"일반전표 머리 {hdr(sa)} — {y} 아님")
                end = "1231" if y < TODAY.year else f"{TODAY:%m%d}"
                rows = w.show_period(sa, "0101", end)
                json.dump(rows, open(os.path.join(out, f"일반전표_{y}.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
                data[y] = rows
                time.sleep(2)
        finally:
            try:
                set_year(c, TODAY.year)   # 기수는 서버에 기억됨 — 올해로 돌려 둔다
            except w.Stop as e:
                log(f"★올해 기수로 못 돌림 — {e} (사람이 돌릴 것)")
    inv_acct = lambda r: bool(INVEST.search(str(r.get("nm_acctit") or "")))
    investors = {r.get("cd_trade") for rows in data.values() for r in rows if inv_acct(r) and r.get("cd_trade")}
    for y, rows in data.items():
        log(f"===== {y}  일반전표 {len(rows)}줄")
        hit = [r for r in rows if inv_acct(r)]
        log(f"[투자·사채·자본 계정] {len(hit)}줄")
        for r in hit:
            log(f"  {r.get('da_date')} {r.get('no_acct')} {SIDE.get(str(r.get('ty_gubn')), r.get('ty_gubn'))} {r.get('cd_acctit')} {r.get('nm_acctit')} "
                f"거래처{'O' if r.get('nm_trade') else 'X'} {d(amt(r))}", f"| {r.get('nm_trade')} {r.get('nm_remark')} {amt(r)}")
        acc = {}
        for r in hit:
            k = (r.get("cd_acctit"), r.get("nm_acctit")); acc[k] = acc.get(k, 0) + (amt(r) if str(r.get("ty_gubn")) in ("4", "2") else -amt(r))
        for (cd, nm), v in acc.items():
            log(f"  계정 합(대변−차변) {cd} {nm}: {d(v)}{' (음수)' if v < 0 else ''}", f"| {v}")
        pay = [r for r in rows if "이자비용" in str(r.get("nm_acctit")) or ("이자" in str(r.get("nm_remark")) and str(r.get("ty_gubn")) in ("3", "1")
               and "선납" not in str(r.get("nm_acctit")) and "예금" not in str(r.get("nm_acctit")))]
        log(f"[이자 지급으로 보이는 줄(이자비용 계정·이자 적요 차변)] {len(pay)}줄")
        for r in pay:
            log(f"  {r.get('da_date')} {r.get('no_acct')} {r.get('cd_acctit')} {r.get('nm_acctit')} 투자자{'O' if r.get('cd_trade') in investors else 'X'} {d(amt(r))}",
                f"| {r.get('nm_trade')} {r.get('nm_remark')} {amt(r)}")
        other = [r for r in rows if r.get("cd_trade") in investors and not inv_acct(r)]
        log(f"[투자자 거래처의 다른 계정 줄] {len(other)}줄")
        for r in other:
            log(f"  {r.get('da_date')} {r.get('no_acct')} {SIDE.get(str(r.get('ty_gubn')), r.get('ty_gubn'))} {r.get('cd_acctit')} {r.get('nm_acctit')} {d(amt(r))}",
                f"| {r.get('nm_trade')} {r.get('nm_remark')} {amt(r)}")
    log(f"투자자 거래처 {len(investors)}곳. 이름·금액은 결과 파일에만.")


if __name__ == "__main__":
    try:
        main()
    except w.Stop as e:
        print(f"멈춤 — {e}"); sys.exit(1)
