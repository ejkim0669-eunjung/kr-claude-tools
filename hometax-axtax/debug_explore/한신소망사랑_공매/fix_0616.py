# 한신소망사랑 2026-06-16 전표1(취득세 등) 정리 — 묶인 토지 한 줄을 서류대로 나누고 남은 돈은 가지급금 (★쓰기, --apply 때만) — 2026-12-10
# 기본=미리보기(줄 확인만). 부품: research_salary 의 open_slip·show_period·edit
import sys, os
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "한신소망사랑"
APPLY = "--apply" in sys.argv
SLIP, BANK, TAX, LUMP = "1", 30400000, 26400000, 4000000
NEW = [  # (계정 앞자리, 계정코드, 금액, 적요) — 묶인 줄 앞에 차례로 넣음
    ("201", "20100", 72000, "말소 등록면허세·지방교육세"),
    ("201", "20100", 1855038, "국민주택채권 매도손실"),
    ("201", "20100", 76000, "등기신청수수료"),
    ("201", "20100", 171732, "법무비용"),
]
LUMP_NEW, LUMP_REMARK = 1825230, "지방교육세·농어촌특별세"
assert TAX + LUMP_NEW + sum(n[2] for n in NEW) == BANK   # 차대 맞음


def amt(r):
    return int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0)


def slip(rows):
    return [(i, r) for i, r in enumerate(rows) if str(r.get("no_acct")) == SLIP and r.get("cd_acctit")]


def check_before(rows):
    s = slip(rows)
    got = sorted((str(r["ty_gubn"]), str(r["cd_acctit"]), amt(r)) for _, r in s)
    want = sorted([("4", "10300", BANK), ("3", "20100", TAX), ("3", "20100", LUMP)])
    if got != want:
        raise W.Stop(f"6/16 전표{SLIP} 줄이 예상과 다름 {got}")
    lump = [i for i, r in s if amt(r) == LUMP and str(r["cd_acctit"]) == "20100"]
    if len(lump) != 1:
        raise W.Stop("묶인 줄이 하나가 아님")
    return lump[0]


def put(sa, at, col, val):
    cur = str(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({at})").get(col) or "").replace(",", "")
    if cur == str(val):
        return
    W.edit(sa, at, col, "" if cur in ("None",) else cur, val)


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    rows = W.show_period(sa, "0616", "0616")
    at = check_before(rows)
    print("미리보기 통과: 전표", SLIP, "3줄 예상과 같음, 묶인 줄", at)
    if not APPLY:
        sys.exit(0)
    for a3, code, money, rem in NEW:
        sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setCurrent({{dataRow: {at}, column: 'cd_acctit'}}); g.setFocus(); }}"); sa.wait_for_timeout(800)
        sa.keyboard.press("Insert"); sa.wait_for_timeout(1500)
        g = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
        new = [i for i, r in enumerate(g) if r.get("lineInsert") == "1"]
        if new != [at]:
            raise W.Stop(f"새 줄 위치 {new} — {at} 아님")
        put(sa, at, "ty_gubn", "3")
        put(sa, at, "cd_acctit", a3)
        r = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({at})")
        if str(r.get("cd_acctit")) != code:
            raise W.Stop(f"계정이 {r.get('cd_acctit')} {r.get('nm_acctit')} — {code} 아님")
        put(sa, at, "mn_bungae1", money)
        put(sa, at, "nm_remark", rem)
        at += 1   # 묶인 줄은 한 칸 아래로
        print("넣음", code, len(str(money)), "자리")
    put(sa, at, "mn_bungae1", LUMP_NEW)
    put(sa, at, "nm_remark", LUMP_REMARK)
    # 재조회 대조
    rows = W.show_period(sa, "0616", "0616")
    got = sorted((str(r["ty_gubn"]), str(r["cd_acctit"]), amt(r), r.get("nm_remark") or "") for _, r in slip(rows))
    want = sorted([("4", "10300", BANK, "취득세"), ("3", "20100", TAX, "취득세"), ("3", "20100", LUMP_NEW, LUMP_REMARK)] + [("3", c, m, t) for _, c, m, t in NEW])
    bad = [x for x in want if x not in got] + [x for x in got if x not in want]
    print("재조회", "같음" if not bad else f"다름 {bad}")
