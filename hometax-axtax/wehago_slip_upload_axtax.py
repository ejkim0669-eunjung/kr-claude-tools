# -*- coding: utf-8 -*-
r""""일반전표 업로드" — 입력표 엑셀 → 위하고 일반전표 '엑셀올리기'(Ctrl+U) → 보내 준 파일과 대조 (2026-12-11 에이블투앤티포 경조사비 20건으로 만듦, 화면지도 섹션 45).
python -I wehago_slip_upload_axtax.py 입력표.xlsx --firm 상호 [--apply] [--selftest]
- 입력표: 시트 '입력표'(없으면 첫 시트) 1행 머리글로 칸을 찾음 — 전표·일자(YYYY-MM-DD)·구분(차변/대변)·계정코드(5자리)·계정과목·금액·적요 필수,
  거래처코드·거래처 는 있으면 씀. 전표마다 차변합=대변합, 올해 날짜만. '보류' 전표 건너뜀.
- 기본(미리보기, 쓰기 없음): ①입력표 검사 → ②업로드 .xls(바탕화면 <입력표이름>_업로드.xls) 만들고 되읽어 재검사
  → ③같은 날 같은 적요 전표가 장부에 이미 있는지(두 번 넣기 방지) → ④업로드 창에 파일만 넣어 미리보기 표를 읽고 입력표와 줄마다 대조. 창은 열어 둠.
- --apply(★쓰기, 사람이 '실제' 라고 한 뒤): ①~④ 가 모두 같을 때만 창 '확인(enter)' → '엑셀 불러오기가 완료되었습니다' 확인
  → 기간 재조회로 새로 생긴 줄 = 입력표(날짜·구분·계정·적요·거래처·금액) 대조, 전표 수 = 입력표 전표 수, 전표마다 차대 같음.
- 끝에 [시간] 단계별 초, [개선점] 줄 — 사람에게 보고하고 고칠 만하면 고쳐서 코드지도·화면지도·기억 갱신.
"""
import sys, os, re, time, argparse, datetime, collections
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wehago_research_salary_axtax as W
from dohwa_payroll_upload_axtax import excel_convert
from playwright.sync_api import sync_playwright

sys.stdout.reconfigure(encoding="utf-8")
Stop = W.Stop
GUBN = {"차변": 3, "대변": 4}
NEED = ["전표", "일자", "구분", "계정코드", "계정과목", "금액", "적요"]
T0 = time.time(); LAPS = []; TIPS = []
lap = lambda name: LAPS.append((name, round(time.time() - T0 - sum(s for _, s in LAPS), 1)))
nz = lambda v: str(v or "").strip().lstrip("0")   # 위하고 거래처코드는 0 채운 10자리


def load(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["입력표"] if "입력표" in wb.sheetnames else wb.worksheets[0]
    head = [str(c.value or "").strip() for c in ws[1]]
    miss = [h for h in NEED if h not in head]
    if miss:
        raise Stop(f"입력표 머리글에 {miss} 없음 (있는 칸 {head})")
    col = {h: head.index(h) for h in NEED + ["거래처코드", "거래처"] if h in head}
    lines, year = [], datetime.date.today().year
    for n, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        if not r or not r[col["전표"]] or r[col["전표"]] == "보류":
            continue
        g = lambda h: r[col[h]] if h in col else None
        d = re.match(r"(\d{4})-(\d{2})-(\d{2})$", str(g("일자")).strip()[:10])
        amt = g("금액")
        if not d or int(d.group(1)) != year:
            raise Stop(f"{n}행 일자 '{g('일자')}' — YYYY-MM-DD, 올해만")
        if g("구분") not in GUBN or not re.fullmatch(r"\d{5}", str(g("계정코드")).strip()) or not isinstance(amt, (int, float)) or amt <= 0 or amt != int(amt):
            raise Stop(f"{n}행 값 이상: 구분 '{g('구분')}' 계정 '{g('계정코드')}' 금액 '{amt}'")
        lines.append({"slip": str(g("전표")), "y": d.group(1), "m": int(d.group(2)), "d": int(d.group(3)), "gubn": GUBN[g("구분")],
                      "acct": str(g("계정코드")).strip(), "name": str(g("계정과목") or "").strip(), "amt": int(amt),
                      "remark": str(g("적요") or "").strip(), "tcode": str(g("거래처코드") or "").strip(), "tname": str(g("거래처") or "").strip()})
    if not lines:
        raise Stop("입력표에 줄 없음")
    by = collections.defaultdict(list)
    for x in lines:
        by[x["slip"]].append(x)
    for k, ls in by.items():
        if len({(x["m"], x["d"]) for x in ls}) != 1:
            raise Stop(f"전표 {k} 안에 날짜가 둘 이상")
        if sum(x["amt"] for x in ls if x["gubn"] == 3) != sum(x["amt"] for x in ls if x["gubn"] == 4):
            raise Stop(f"전표 {k} 차대 다름")
    return lines, len(by)


def key(x):   # 입력표 줄 ↔ 위하고 줄 대조 열쇠 (거래처는 코드 있으면 코드, 없으면 이름)
    return (x["m"], x["d"], x["gubn"], x["acct"], x["remark"], x["tcode"].lstrip("0") or x["tname"], x["amt"])


def gkey(g, m=None, d=None):
    m = m if m is not None else int(str(g["da_date"])[4:6]); d = d if d is not None else int(str(g["da_date"])[6:8])
    amt = int(g.get("mn_bungae1") or 0) + int(g.get("mn_bungae2") or 0)
    return (m, d, int(g["ty_gubn"]), str(g["cd_acctit"]), str(g.get("nm_remark") or "").strip(), nz(g.get("cd_trade")) or str(g.get("nm_trade") or "").strip(), amt)


def make_xls(lines, src):
    out = os.path.join(os.path.expanduser("~"), "Desktop", os.path.splitext(os.path.basename(src))[0] + "_업로드.xls")
    tmp = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "_slip_upload_tmp.xlsx")
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Sheet1"
    ws.append(["월", "일", "구분", "계정코드", "계정과목", "거래처코드", "거래처", "적요", "차변", "대변"])   # 업로드 창 미리보기 머리글 순서
    for x in lines:
        ws.append([x["m"], x["d"], x["gubn"], x["acct"], x["name"], x["tcode"] or None, x["tname"] or None, x["remark"],
                   x["amt"] if x["gubn"] == 3 else 0, x["amt"] if x["gubn"] == 4 else 0])
    wb.save(tmp)
    if os.path.exists(out):
        os.remove(out)
    excel_convert(tmp, out, 56)
    excel_convert(out, tmp, 51)   # 되읽기 재검사
    got = list(openpyxl.load_workbook(tmp).active.iter_rows(min_row=2, values_only=True)); os.remove(tmp)
    back = [(int(g[0]), int(g[1]), int(g[2]), str(g[3]), str(g[7] or "").strip(), str(g[5] or "").strip().lstrip("0") or str(g[6] or "").strip(), int(g[8] or 0) + int(g[9] or 0)) for g in got]
    if back != [key(x) for x in lines]:
        raise Stop("업로드 파일 되읽기 결과가 입력표와 다름")
    return out


def close_upload(sa):   # 미리보기 때 열어 둔 업로드 창이 기간 칸을 가림 → 머리글 옆 X(창 안 버튼 하나뿐일 때만) 눌러 닫기, 2026-12-11
    n = sa.evaluate("""() => { const h=[...document.querySelectorAll('*')].find(e=>e.childElementCount==0 && e.textContent.trim()=='일반전표 엑셀 업로드' && e.offsetParent);
        let d=h; for(let i=0;i<6 && d;i++){ d=d.parentElement; const b=d.querySelectorAll('button'); if(b.length){ if(b.length==1 && !b[0].innerText.trim()){ b[0].click(); return 1; } return -b.length; } } return 0; }""")
    if n < 0:
        raise Stop(f"업로드 창 닫기 버튼을 하나로 못 찾음({-n}개)")
    if n:
        sa.wait_for_timeout(1500)
        if sa.locator("text=일반전표 엑셀 업로드").filter(visible=True).count():
            raise Stop("업로드 창이 안 닫힘")


def dup_check(sa, lines):
    close_upload(sa)
    ms = sorted({x["m"] for x in lines}); last = datetime.date(int(lines[0]["y"]), ms[-1] % 12 + 1, 1) - datetime.timedelta(days=1) if ms[-1] < 12 else datetime.date(int(lines[0]["y"]), 12, 31)
    rows = W.show_period(sa, f"{ms[0]:02d}01", last.strftime("%m%d"))
    have = {(int(str(g["da_date"])[4:6]), int(str(g["da_date"])[6:8]), str(g.get("nm_remark") or "").strip()) for g in rows if g.get("da_date")}
    dup = sorted({(x["m"], x["d"], x["remark"]) for x in lines if (x["m"], x["d"], x["remark"]) in have})
    return rows, dup, (f"{ms[0]:02d}01", last.strftime("%m%d"))


def open_upload(sa, path):
    if not sa.locator("text=일반전표 엑셀 업로드").filter(visible=True).count():
        sa.locator("button#collect").filter(visible=True).first.click(); sa.wait_for_timeout(1200)
        sa.locator("a", has_text="엑셀올리기").filter(visible=True).first.click(); sa.wait_for_timeout(2500)
    inp = sa.locator("input[type=file]")
    if inp.count() != 1:
        raise Stop(f"업로드 창 파일 칸 {inp.count()}개")
    inp.first.set_input_files(path); sa.wait_for_timeout(4000)
    rows = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    if not rows or "da_month" not in rows[0]:   # 아직 본 화면 그리드 — 미리보기 표 칸 하나 클릭(값 안 바꿈)
        box = sa.locator("text=일반전표 엑셀 업로드").first.bounding_box()
        sa.mouse.click(box["x"] + 600, box["y"] + 330); sa.wait_for_timeout(800)
        rows = sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")
    return rows


def selftest():
    x = {"m": 1, "d": 29, "gubn": 4, "acct": "25300", "remark": "a", "tcode": "00387", "tname": "이태희", "amt": 200000}
    g = {"da_date": 20260129, "ty_gubn": "4", "cd_acctit": "25300", "nm_remark": "a", "cd_trade": "0000000387", "nm_trade": "이태희", "mn_bungae1": None, "mn_bungae2": 200000}
    assert key(x) == gkey(g)
    x2 = dict(x, tcode=""); g2 = dict(g, cd_trade=None)
    assert key(x2) == gkey(g2) and key(x2) != gkey(g)
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx", nargs="?"); ap.add_argument("--firm"); ap.add_argument("--apply", action="store_true"); ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if not (a.xlsx and a.firm):
        raise Stop("입력표.xlsx 와 --firm 필요")
    W.FIRM = a.firm
    lines, n_slip = load(a.xlsx)
    print(f"① 입력표: 전표 {n_slip} · 줄 {len(lines)} · 차변합 {len(str(sum(x['amt'] for x in lines if x['gubn'] == 3)))}자리, 차대 같음"); lap("입력표 검사")
    up = make_xls(lines, a.xlsx)
    print(f"② 업로드 파일: {up} (되읽기 재검사 같음)"); lap("업로드 파일")
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
        sa = W.open_slip(c); sa.bring_to_front()
        before, dup, per = dup_check(sa, lines)
        print(f"③ 장부 {per[0]}~{per[1]} {len(before)}줄 중 같은 날·같은 적요: {len(dup)}건" + (f" ★{dup[:5]}" if dup else "")); lap("중복 검사")
        pv = open_upload(sa, up)
        got = [gkey(g, int(g["da_month"]), int(g["da_day"])) for g in pv]
        diff = [(i + 2, k, w) for i, (k, w) in enumerate(zip(got, [key(x) for x in lines])) if k != w]
        print(f"④ 업로드 미리보기 {len(pv)}줄 ↔ 입력표 {len(lines)}줄: 다름 {len(diff) + abs(len(pv) - len(lines))}" + "".join(f"\n   {r}행 미리보기 {k} / 입력표 {w}" for r, k, w in diff[:10])); lap("업로드 미리보기")
        ok = not dup and not diff and len(pv) == len(lines)
        if not a.apply:
            print("끝 (미리보기 — 저장 안 함, 업로드 창은 열어 둠)" + ("" if ok else " ★위 다른 점 먼저 정리"))
        else:
            if not ok:
                raise Stop("미리보기·중복 검사가 같지 않아 저장 안 함")
            puts = []
            sa.on("request", lambda r: puts.append(r.url) if r.method == "POST" and "excel/sabk0102/process" in r.url else None)
            b = [x for x in sa.locator("button", has_text="확인(enter)").filter(visible=True).all()]
            if len(b) != 1:
                raise Stop(f"업로드 창 확인 버튼 {len(b)}개")
            b[0].evaluate("e => e.click()"); sa.wait_for_timeout(5000)   # 창 아래 버튼이 화면 밖 — DOM click
            msg = " ".join(t for t in sa.locator("text=엑셀 불러오기가 완료").filter(visible=True).all_inner_texts())
            print(f"⑤ 저장 요청 {len(puts)}건 | {msg or '★완료 문구 못 봄'}")
            for x in sa.locator("button").filter(visible=True).all():
                if x.inner_text().strip() == "확인":
                    x.evaluate("e => e.click()"); sa.wait_for_timeout(1500); break
            lap("저장")
            after = W.show_period(sa, *per)
            old = {(g["da_date"], g["no_acct"], g.get("sq_acttax2")) for g in before if g.get("da_date")}
            new = [g for g in after if g.get("da_date") and (g["da_date"], g["no_acct"], g.get("sq_acttax2")) not in old]
            same = sorted(gkey(g) for g in new) == sorted(key(x) for x in lines)
            slips = collections.defaultdict(lambda: [0, 0])
            for g in new:
                s = slips[(g["da_date"], g["no_acct"])]; s[0] += int(g.get("mn_bungae1") or 0); s[1] += int(g.get("mn_bungae2") or 0)
            unbal = [k for k, (ch, da) in slips.items() if ch != da]
            print(f"⑥ 재조회: 새 줄 {len(new)}·새 전표 {len(slips)}(입력표 {n_slip}) · 입력표와 {'같음' if same else '★다름'} · 차대 다른 전표 {len(unbal)}")
            if len(slips) != n_slip:
                TIPS.append(f"전표가 {len(slips)}개로 묶임(입력표 {n_slip}) — 같은 날 전표가 합쳐지거나 나뉨, 묶는 규칙 확인")
            lap("재조회 대조")
            if not same or unbal:
                raise Stop("재조회가 입력표와 다름 — 사람 확인")
    print("[시간] " + " · ".join(f"{n} {s}초" for n, s in LAPS) + f" · 전체 {round(time.time() - T0, 1)}초")
    print("[개선점] " + (" / ".join(TIPS) if TIPS else "이번 실행에서 새로 본 것 없음"))


if __name__ == "__main__":
    try:
        main()
    except Stop as e:
        print(f"멈춤 — {e}")
        print("[시간] " + " · ".join(f"{n} {s}초" for n, s in LAPS)); print("[개선점] " + " / ".join(TIPS))
        sys.exit(1)
