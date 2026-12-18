# 케이엔태경 남양주시 출금 전표 2건 차변 미지급금 → 세금 계정 (★쓰기, --apply 때만) — 2026-12-16 (fix_0227 방식)
# 10/23 전표1: 2026 증명서 16번 지하수시설 취득세·농특세 185,360 정시 완납 → 건물(20200, 3/9 한국지하수 '지하수 이용개발'이 건물로 잡힘), 가산세 없음
# 11/30 전표2: 2026 증명서 14번 주민세 사업소분 55,000 → 세금과공과금 + 가산세 1,650(=55,000×3%, 정확히 맞음) 잡손실 새 줄
import sys
sys.path.insert(0, r"C:\hometax-axtax")
from playwright.sync_api import sync_playwright
import wehago_research_salary_axtax as W
sys.stdout.reconfigure(encoding="utf-8")
W.FIRM = "케이엔태경이엔씨"
APPLY = "--apply" in sys.argv
JOBS = [  # 날짜, 전표, 출금, 본세, 계정(입력·확인), 적요
    ("1023", "1", 185360, 185360, ("202", "20200"), "지하수시설 취득세·농특세(남양주시)"),
    ("1130", "2", 56650, 55000, ("817", "81700"), "2026 주민세 사업소분(남양주시)"),
]
R_PEN = "지방세 납부지연가산세(남양주시)"
num = lambda r: int(float(r.get("mn_bungae1") or 0)) or int(float(r.get("mn_bungae2") or 0))


def pick(rows, no, out):
    s = [(i, r) for i, r in enumerate(rows) if str(r.get("no_acct")) == no]
    ap = [i for i, r in s if str(r.get("cd_acctit")) == "25300" and str(r.get("ty_gubn")) == "3"]
    bk = [i for i, r in s if str(r.get("cd_acctit")) == "10300" and str(r.get("ty_gubn")) == "4"]
    if len(s) != 2 or len(ap) != 1 or len(bk) != 1:
        raise W.Stop(f"전표{no} 줄 {len(s)}개 — 예상과 다름, 멈춤")
    if num(rows[ap[0]]) != out or num(rows[bk[0]]) != out or "남양주" not in str(rows[bk[0]].get("nm_remark")):
        raise W.Stop(f"전표{no} 금액·적요가 예상과 다름 — 멈춤")
    return ap[0], bk[0]


with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = W.open_slip(c); sa.bring_to_front()
    for day, no, out, tax, (key, code), rem in JOBS:
        pen = out - tax
        rows = W.show_period(sa, day, day)
        i, ib = pick(rows, no, out)
        old_rem = str(rows[i].get("nm_remark") or "")
        print(f"== {day} 전표{no}: 차변 미지급금 → {code} {len(str(tax))}자리 '{rem}'" + (f" + 잡손실 {len(str(pen))}자리 새 줄" if pen else " (가산세 없음)"))
        if not APPLY:
            continue
        W.edit(sa, i, "cd_acctit", "25300", key)
        if str(sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})").get("cd_acctit")) != code:
            raise W.Stop("계정이 안 바뀜 — 멈춤")
        if pen:
            W.edit(sa, i, "mn_bungae1", str(out), str(tax))
        W.edit(sa, i, "nm_remark", old_rem, rem)
        if pen:
            rows = W.show_period(sa, day, day)
            ib2 = [k for k, r in enumerate(rows) if str(r.get("no_acct")) == no and str(r.get("cd_acctit")) == "10300"]
            if len(ib2) != 1:
                raise W.Stop("재조회 뒤 보통예금 줄 못 찾음 — 멈춤")
            W.insert_line(sa, rows, ib2, "", pen, acct_in="960", remark=R_PEN)
        rows = W.show_period(sa, day, day)
        got = sorted((str(r["cd_acctit"]), str(r["ty_gubn"]), num(r)) for r in rows if str(r.get("no_acct")) == no)
        want = sorted([(code, "3", tax), ("10300", "4", out)] + ([("96000", "3", pen)] if pen else []))
        print("   재조회", "같음" if got == want else f"★다름 {[(g[0], g[1], len(str(g[2]))) for g in got]}")
    if not APPLY:
        print("미리보기 — 쓰기 없음")
