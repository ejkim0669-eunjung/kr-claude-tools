# 케이엔태경 2026-09-09 일반전표 1(남양주시 출금) 차변 미지급금 줄 → 세금과공과금(본세) + 잡손실(가산세) 두 줄 (★쓰기, --apply 때만) — 2026-12-16
# 본세 = 2026 과세증명 7·9·11·12번(완납 09.09): 등록면허세 공작물·지역자원시설세 지하수·재산세 건축물·재산세 지하수시설
# 가산세 = 출금액 − 본세 (★짐작: 납부 영수증 없음, 사용자가 ② 기존 전표 수정 고름)
import sys
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"
APPLY = "--apply" in sys.argv
OUT = 2317760
TAX = 9000 + 2720 + (1563940 + 453510 + 200500) + (18350 + 2350)
PEN = OUT - TAX
assert TAX + PEN == OUT and PEN > 0
R_TAX = "2026 재산세 건축물·지하수시설, 지역자원시설세, 공작물 등록면허세(남양주시)"
R_PEN = "지방세 납부지연가산세(남양주시)"


def slip1(rows):
    s = [(i, r) for i, r in enumerate(rows) if str(r.get("no_acct")) == "1"]
    ap = [i for i, r in s if str(r.get("cd_acctit")) == "25300" and str(r.get("ty_gubn")) == "3"]
    bk = [i for i, r in s if str(r.get("cd_acctit")) == "10300" and str(r.get("ty_gubn")) == "4"]
    if len(s) != 2 or len(ap) != 1 or len(bk) != 1:
        raise W.Stop(f"9/9 전표1 줄 {len(s)}개(미지급금 {len(ap)}·보통예금 {len(bk)}) — 예상과 다름, 멈춤")
    a, b = rows[ap[0]], rows[bk[0]]
    if int(float(a["mn_bungae1"])) != OUT or int(float(b["mn_bungae2"])) != OUT or "남양주" not in str(b.get("nm_remark")):
        raise W.Stop("9/9 전표1 금액·적요가 예상과 다름 — 멈춤")
    return ap[0], bk[0], a


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    rows = W.show_period(sa, "0909", "0909")
    i, ib, a = slip1(rows)
    print(f"지금: 전표1 차변 미지급금 {len(str(OUT))}자리 / 대변 보통예금 같은 금액, 적요 '{a.get('nm_remark')}'")
    print(f"바꿀 것: 차변 미지급금 → 세금과공과금 {len(str(TAX))}자리 '{R_TAX}'")
    print(f"         + 차변 잡손실 {len(str(PEN))}자리 '{R_PEN}' (새 줄)")
    print(f"         대변 보통예금 그대로 → 차대 {TAX + PEN == OUT}")
    if not APPLY:
        print("미리보기 — 쓰기 없음"); sys.exit(0)
    W.edit(sa, i, "cd_acctit", "25300", "817")
    r = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
    if str(r.get("cd_acctit")) != "81700":
        raise W.Stop(f"계정이 {r.get('cd_acctit')} — 멈춤")
    W.edit(sa, i, "mn_bungae1", str(OUT), str(TAX))
    W.edit(sa, i, "nm_remark", str(a.get("nm_remark") or ""), R_TAX)
    rows = W.show_period(sa, "0909", "0909")
    ib = [k for k, r in enumerate(rows) if str(r.get("no_acct")) == "1" and str(r.get("cd_acctit")) == "10300"]
    if len(ib) != 1:
        raise W.Stop("재조회 뒤 보통예금 줄을 못 찾음 — 멈춤, 사람 확인")
    W.insert_line(sa, rows, ib, "", PEN, acct_in="960", remark=R_PEN)
    rows = W.show_period(sa, "0909", "0909")
    s = [r for r in rows if str(r.get("no_acct")) == "1"]
    got = sorted((str(r["cd_acctit"]), str(r["ty_gubn"]), int(float(r.get("mn_bungae1") or 0)) or int(float(r.get("mn_bungae2") or 0))) for r in s)
    want = sorted([("81700", "3", TAX), ("96000", "3", PEN), ("10300", "4", OUT)])
    print("재조회", "같음" if got == want else f"★다름 {[(g[0], g[1], len(str(g[2]))) for g in got]}")
