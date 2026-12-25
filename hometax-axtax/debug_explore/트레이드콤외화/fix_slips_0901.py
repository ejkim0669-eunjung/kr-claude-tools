r"""트레이드콤 9/1 엔화 환율(859.42→859.49) 뒤 일반전표 6건 12줄 금액 맞추기 (★쓰기, 일회용, 2026-12-25 사용자 '수정해줘').
python -I fix_slips_0901.py           미리보기(읽기만) → 전후 엑셀
python -I fix_slips_0901.py --apply   고치기 → 9~10월 전체 재조회, 대상 줄만 바뀌었는지·양식과 같은지 대조
새 금액 = 양식(고친 뒤) 원화. 줄은 sq_acttax2 로 찾고 옛 금액이 다르면 멈춤."""
import sys, os, re, json, time
sys.path.insert(0, r"C:\hometax-axtax"); sys.dont_write_bytecode = True
import openpyxl
import wehago_research_salary_axtax as W
from tradecom_fx_jpy_axtax import FORM, to_xlsx, num
from axtax_common import DESKTOP
from playwright.sync_api import sync_playwright
W.FIRM = "트레이드콤코리아"
HERE = os.path.dirname(os.path.abspath(__file__))
D, C, R = "mn_bungae1", "mn_bungae2", "nm_remark"
# (양식 행, 차변 줄, 대변 줄, 옛 차변, 옛 대변, 받은 원화 줄에서 뺄 금액) — 9/3 은 한 전표에 받은 원화 차변이 따로 있음
JOB = [(27, 14887, 14886, 24923180, 24923180, 0, 0), (28, 14892, 13182, 377184, 16591594, 16214410, 0),
       (29, 14893, 13196, 574280, 39295880, 38721600, 0), (33, 17555, 17556, 134161, 134161, 10259760, 10259760),
       (34, 17557, 17558, 445741, 445741, 19475940, 19475940), (35, 17559, 17560, 1378068, 1378068, 48088333, 48088333)]


def targets():
    ws = openpyxl.load_workbook(to_xlsx(FORM), data_only=True)["JPY"]
    assert abs(ws.cell(27, 5).value - 8.5949) < 1e-9, "양식 환율이 아직 8.5949 아님"
    out = {}   # sq → [(칸, 옛값, 새값)]
    for r, dr, cr, od, oc, sd, sc in JOB:
        won = round(num(ws.cell(r, 11 if r == 27 else 12).value))
        out[dr] = [(D, od, won - sd)]; out[cr] = [(C, oc, won - sc)]
        if r == 27:
            for s in (dr, cr):
                out[s].append((R, "JPY 2,900,000@859.42", "JPY 2,900,000@859.49"))
    assert all(0 < v[0][2] - v[0][1] <= 2030 for v in out.values()), "차이가 예상 범위 밖"
    return out


val = lambda r, col: int(num(r.get(col))) if col in (D, C) else str(r.get(col) or "").strip()
KEEP = ("sq_acttax2", "da_date", "no_acct", "ty_gubn", "cd_acctit", "cd_trade", D, C, R)
snap = lambda rows: {r["sq_acttax2"]: {k: val(r, k) for k in KEEP} for r in rows if r.get("da_date")}


def main():
    t0, apply = time.time(), "--apply" in sys.argv
    T = targets()
    with sync_playwright() as p:
        sa = W.open_slip(p.chromium.connect_over_cdp(W.CDP).contexts[0]); sa.bring_to_front()
        before = snap(W.show_period(sa, "0901", "1031"))
        for sq, eds in T.items():
            for col, old, new in eds:
                if sq not in before or before[sq][col] not in (old, new):   # new = 앞 실행에서 이미 고친 줄
                    raise W.Stop(f"{sq} {col} 지금 값이 예상과 다름 — 안 고침")
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = "수정 전후"
        ws.append(["일자", "전표번호", "차/대", "계정", "거래처코드", "수정 전", "수정 후", "차이", "적요(수정 후)"])
        for sq, eds in sorted(T.items(), key=lambda x: (before[x[0]]["da_date"], before[x[0]]["no_acct"], before[x[0]]["ty_gubn"])):
            b = before[sq]; _, o, n = eds[0]
            ws.append([str(b["da_date"]), b["no_acct"], {"3": "차변", "4": "대변"}[str(b["ty_gubn"])], b["cd_acctit"], b["cd_trade"], o, n, n - o, eds[1][2] if len(eds) > 1 else b[R]])
        for c, w in zip("ABCDEFGHI", (11, 9, 7, 9, 13, 14, 14, 9, 42)): ws.column_dimensions[c].width = w
        for row in ws.iter_rows(min_row=2, min_col=6, max_col=8):
            for c in row: c.number_format = "#,##0"
        xl = os.path.join(DESKTOP, "트레이드콤 엔화환율 전표수정_전후_20261225.xlsx"); wb.save(xl)
        for r in ws.iter_rows(min_row=2, values_only=True): print("  ", r[0], r[1], r[2], r[3], "차이", r[7])
        print("[전후표]", xl, "| 9~10월", len(before), "줄", flush=True)
        if not apply:
            return print(f"미리보기만. [시간] {round(time.time() - t0)}초")
        bk = os.path.join(HERE, "수정전_0901_1031.json")
        if not os.path.exists(bk):   # 이어서 돌릴 때 첫 수정 전 자료를 덮지 않음
            json.dump(before, open(bk, "w", encoding="utf-8"), ensure_ascii=False)
        for day in sorted({before[s]["da_date"] for s in T}):
            md = str(day)[4:]
            rows = W.show_period(sa, md, md)
            ix = {r.get("sq_acttax2"): i for i, r in enumerate(rows)}
            todo = [(sq, *e) for sq in T if before[sq]["da_date"] == day for e in T[sq]]
            for sq, col, old, new in sorted(todo, key=lambda x: x[1] == R):   # 금액 먼저(차대부터 맞춤), 적요 나중
                now = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({ix[sq]})")
                if now.get("sq_acttax2") == sq and val(now, col) == new:
                    print("이미 고침", md, sq, col, flush=True); continue
                if now.get("sq_acttax2") != sq or val(now, col) != old:
                    raise W.Stop(f"{md} {sq} {col} 줄이 달라짐 — 멈춤")
                W.edit(sa, ix[sq], col, str(old).replace(",", ""), new)   # edit 은 편집칸 값에서 쉼표를 떼고 비교
                print("고침", md, sq, col, flush=True)
        after = snap(W.show_period(sa, "0901", "1031"))
    want = {s: dict(b) for s, b in before.items()}
    for sq, eds in T.items():
        for col, _, new in eds: want[sq][col] = new
    bad = [s for s in set(want) | set(after) if want.get(s) != after.get(s)]
    bal = {}
    for r in after.values():
        k = (r["da_date"], r["no_acct"]); bal[k] = bal.get(k, 0) + (r[D] - r[C] if str(r["ty_gubn"]) in "34" else 0)
    off = [k for k in {(before[s]["da_date"], before[s]["no_acct"]) for s in T} if bal[k]]
    print(f"[재조회] {len(after)}줄, 대상 12줄 새 값·나머지 그대로: {'같음' if not bad else '★다름 ' + str(bad)} | 대상 전표 차대 {'같음' if not off else '★' + str(off)}")
    print(f"[시간] {round(time.time() - t0)}초")
    if bad or off: sys.exit(1)


if __name__ == "__main__":
    try: main()
    except W.Stop as e: sys.exit(f"멈춤: {e}")
