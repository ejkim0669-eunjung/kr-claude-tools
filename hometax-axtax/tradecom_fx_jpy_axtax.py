# -*- coding: utf-8 -*-
r"""트레이드콤코리아 외화(엔화) 통장 — 은행 외화거래내역 → 강차장 양식(★외화계좌 이동평균법 기장.xls, JPY 시트) 이어 쓰기 → 일반전표 입력표 (화면지도 섹션 65).
명령: "트레이드콤 외화통장" (사용자 2026-12-22: 양식에 외국환중개 환율 적용해 이어서 작업, 일반전표 업로드)

python -I tradecom_fx_jpy_axtax.py "엔화 거래내역.xlsx"            미리보기: 양식에 넣을 줄·전표 계획(파일 안 바꿈), 위하고 일반전표는 읽기만
python -I tradecom_fx_jpy_axtax.py "엔화 거래내역.xlsx" --write    양식(.xls, 백업 뒤)에 줄 쓰기 + 바탕화면 입력표 → 이어서 wehago_slip_upload_axtax.py 로 업로드
python -I tradecom_fx_jpy_axtax.py --selftest
규칙(9월 전표로 확인, 2026-12-22):
- 환율 = 서울외국환중개 매매기준율(JPY 100엔, 거래일) / 100. smbs.biz StdExRate_xml.jsp (9/28 857.90 = 양식 8.579 일치).
- 입금(맡기신 금액): 차변 10300 보통예금 거래처 98003 우리은행(JPY) = round(엔×환율) / 대변 거래처 계정(GK=10800 외상매출금 240, TRADECOM PACIFIC=13100 선급금 165, PAYEES)
  적요 'JPY n@xxx.xx 메모'. 모르는 입금자면 멈춤.
- 출금(찾으신 금액 = 원화 통장으로 옮김): 원화 쪽 전표(차 10300 98000 / 대 10300 98003, 받은 원화)가 이미 있다 → 이동평균 장부가(엔×양식 G)와 차액만
  새 전표: 장부가>받은 원화 = 차변 93200 외환차손 / 대변 10300 98003, 반대 = 차변 10300 98003 / 대변 90700 외환차익 (거래처 98003, 9월 9/3 꼴).
  그날 98003 대변 원화 전표가 정확히 하나가 아니면 멈춤.
- 양식 첫 빈 줄 = 이미 들어간 마지막 거래일 다음. 양식 엔 잔액 ≠ 거래내역 시작 잔액이면 멈춤. 같은 거래일시가 양식에 있으면 그 줄은 건너뜀.
"""
import os, sys, re, glob, shutil, argparse, datetime, subprocess, tempfile, urllib.request, json, time
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding="utf-8")
from axtax_common import DESKTOP, WORK, excel_batch

FORM = os.path.join(DESKTOP, r"2. 거래처 인수인계\강차장 자료\트레이드콤코리아\2026\법인\통장\외화계좌\★외화계좌 이동평균법 기장.xls")
SHEET = "JPY"
BANK = ("0000098003", "우리은행(JPY)-038509")
# 입금자 → (계정, 계정명, 거래처코드, 거래처명) — 업로드 창은 거래처코드가 있으면 거래처명도 있어야 함(2026-12-22 엑셀변환오류)
PAYEES = {"GK DVIJENIE": ("10800", "외상매출금", "0000000240", "Gruppa Companiy Dvijenie LLC"),
          "TRADECOM PACIFIC": ("13100", "선급금", "0000000165", "(아라에프앤TRADECOM PACIFIC LLC(RU)")}
LOSS, GAIN = ("93200", "외환차손"), ("90700", "외환차익")


class Stop(Exception):
    pass


def num(v):
    return float(str(v).replace(",", "")) if v not in (None, "") else 0.0


def read_stmt(path):
    """우리은행 외화거래내역 엑셀 → 오래된 순 [{dt, name, out, inn, memo, bal}] (머리 줄 'No.' 아래)."""
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    rows, head = [], None
    for r in ws.iter_rows(values_only=True):
        if r and r[0] == "No.":
            head = [str(x or "").strip() for x in r]; continue
        if head and r and isinstance(r[0], (int, float)):
            g = lambda h: r[head.index(h)]
            rows.append({"dt": str(g("거래일")).strip(), "name": str(g("기재내용") or "").strip(), "out": num(g("찾으신 금액")),
                         "inn": num(g("맡기신 금액")), "memo": str(r[head.index("memo")] or "").strip(), "bal": num(g("잔액"))})
    if not rows or head is None:
        raise Stop("거래내역에서 'No.' 머리 줄·거래를 못 찾음")
    if "JPY" not in "".join(str(c.value or "") for row in ws.iter_rows(max_row=5) for c in row):
        raise Stop("거래내역 통화가 JPY 가 아님")
    return sorted(rows, key=lambda x: x["dt"])


def rates(days):
    """{YYYYMMDD: 100엔 매매기준율} — 서울외국환중개. 거래일 환율이 없으면(휴일) 멈춤."""
    a, b = min(days), max(days)
    u = f"http://www.smbs.biz/ExRate/StdExRate_xml.jsp?arr_value=JPY_{a[:4]}-{a[4:6]}-{a[6:]}_{b[:4]}-{b[4:6]}-{b[6:]}"
    t = urllib.request.urlopen(urllib.request.Request(u, headers={"User-Agent": "Mozilla/5.0"}), timeout=30).read().decode("euc-kr", "replace")
    got = {"20" + d.replace(".", ""): float(v) for d, v in re.findall(r"label='(\d\d\.\d\d\.\d\d)' value='([\d.]+)'", t)}
    miss = [d for d in days if d not in got]
    if miss:
        raise Stop(f"서울외국환중개 환율 없는 날 {miss}")
    return got


def form_state(xlsx):
    """양식 JPY 시트 → (첫 빈 줄 번호, 마지막 엔 잔액 H, 이미 있는 거래일시 set). 계산값은 엑셀이 저장해 둔 값."""
    ws = openpyxl.load_workbook(xlsx, data_only=True)[SHEET]
    last, seen = None, set()
    for r in range(4, ws.max_row + 1):
        a = str(ws.cell(r, 1).value or "")
        if re.match(r"20\d\d\.\d\d\.\d\d", a) and ws.cell(r, 2).value:  # 맨 끝 65536행에 날짜만 있는 찌꺼기 칸이 있음
            last = r; seen.add(a.strip())
    if last is None:
        raise Stop("양식에 거래 줄이 없음")
    return last + 1, num(ws.cell(last, 8).value), seen, ws


def row_of(ws, dt):
    hit = [r for r in range(4, 2000) if str(ws.cell(r, 1).value or "").strip() == dt]
    if len(hit) != 1:
        raise Stop(f"양식에서 {dt} 줄 {len(hit)}개")
    return hit[0]


def payee(name):
    k = [v for key, v in PAYEES.items() if key in re.sub(r"[^A-Z ]", "", name.upper())]
    if len(k) != 1:
        raise Stop(f"입금자 '{name}' 의 거래처 계정을 모름 — PAYEES 에 넣을 것(사람 확인)")
    return k[0]


def plan(stmt, rate, start_bal, start_avg, krw_out):
    """→ (양식 줄 [(dt, 이름, 메모, 입금엔, 환율, 출금엔)], 전표 줄 [dict], 끝 잔액·평균). krw_out = {YYYYMMDD: [받은 원화…]} (위하고 98003 대변)."""
    bal, avg, won = start_bal, start_avg, start_bal * start_avg
    lines, slips = [], []
    for n, s in enumerate(stmt, 1):
        day = re.sub(r"\D", "", s["dt"])[:8]
        rt = rate[day] / 100
        if s["inn"]:
            amt = round(s["inn"] * rt)
            acct, an, code, cname = payee(s["name"])
            rem = f"JPY {int(s['inn']):,}@{rate[day]:.2f}" + (f" {s['memo']}" if s["memo"] else "")
            slips += [dict(slip=f"입{n}", day=day, gubn="차변", acct="10300", an="보통예금", code=BANK[0], cn=BANK[1], amt=amt, rem=rem),
                      dict(slip=f"입{n}", day=day, gubn="대변", acct=acct, an=an, code=code, cn=cname, amt=amt, rem=rem)]
            won += s["inn"] * rt; bal += s["inn"]
        if s["out"]:
            got = krw_out.get(day, [])
            if len(got) != 1:
                raise Stop(f"{day} 엔화 계좌 대변 원화 전표 {len(got)}개 — 하나여야 함(사람 확인)")
            book = s["out"] * avg
            diff = round(book) - got[0]
            rem = f"JPY {int(s['out']):,} 이동평균 {avg * 100:.2f} 환산차"
            if diff > 0:
                slips += [dict(slip=f"출{n}", day=day, gubn="차변", acct=LOSS[0], an=LOSS[1], code=BANK[0], cn=BANK[1], amt=diff, rem=rem),
                          dict(slip=f"출{n}", day=day, gubn="대변", acct="10300", an="보통예금", code=BANK[0], cn=BANK[1], amt=diff, rem=rem)]
            elif diff < 0:
                slips += [dict(slip=f"출{n}", day=day, gubn="차변", acct="10300", an="보통예금", code=BANK[0], cn=BANK[1], amt=-diff, rem=rem),
                          dict(slip=f"출{n}", day=day, gubn="대변", acct=GAIN[0], an=GAIN[1], code=BANK[0], cn=BANK[1], amt=-diff, rem=rem)]
            won -= book; bal -= s["out"]
        avg = won / bal if bal else avg
        if abs(bal - s["bal"]) > 0.5:
            raise Stop(f"{s['dt']} 계산 엔 잔액 ≠ 거래내역 잔액 — 멈춤")
        lines.append((s["dt"], s["name"], s["memo"], s["inn"] or None, rt, s["out"] or None))
    return lines, slips, (bal, avg, won)


def krw_from_wehago(month_first, month_last):
    """위하고 일반전표(읽기만) 그 기간 → {YYYYMMDD: [98003 대변 원화]}."""
    import wehago_research_salary_axtax as W
    from playwright.sync_api import sync_playwright
    W.FIRM = "트레이드콤코리아"
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
        sa = W.open_slip(c)
        rows = W.show_period(sa, month_first, month_last)
    out = {}
    for r in rows:
        if r.get("cd_trade") == BANK[0] and str(r.get("ty_gubn")) == "4" and str(r.get("cd_acctit")) == "10300":
            out.setdefault(str(r["da_date"]), []).append(int(r.get("mn_bungae2") or 0))
    return out, rows


def write_form(lines, first_row):
    """엑셀 COM 으로 양식 .xls 에 값만 넣고 저장(서식·수식 그대로). G~M 수식은 미리 깔려 있는 줄만 씀(없으면 멈춤)."""
    q = lambda v: "'" + str(v).replace("'", "''") + "'"
    ps = ["$ErrorActionPreference='Stop'", "$x=New-Object -ComObject Excel.Application", "$x.DisplayAlerts=$false", "try{",
          f"$w=$x.Workbooks.Open({q(FORM)})", f"$s=$w.Worksheets.Item({q(SHEET)})"]
    for k, (dt, name, memo, inn, rt, out) in enumerate(lines):
        r = first_row + k
        ps.append(f"if(-not $s.Cells.Item({r},8).HasFormula){{throw 'row {r} 수식 없음'}}")
        ps.append(f"if($s.Cells.Item({r},1).Text -ne ''){{throw 'row {r} 빈 줄 아님'}}")
        ps.append(f"$s.Cells.Item({r},1).NumberFormat='@'; $s.Cells.Item({r},1).Value2={q(dt)}")
        ps.append(f"$s.Cells.Item({r},2).Value2={q(name)}")
        if memo:
            ps.append(f"$s.Cells.Item({r},3).Value2={q(memo)}")
        ps.append(f"$s.Cells.Item({r},4).Value2={inn or 0}; $s.Cells.Item({r},5).Value2={rt}; $s.Cells.Item({r},6).Value2={out or 0}")
    ps += ["$w.Save()", "$w.Close($true)", "}finally{$x.Quit()}"]
    fd, p1 = tempfile.mkstemp(suffix=".ps1"); os.close(fd)
    try:
        open(p1, "w", encoding="utf-8-sig").write("\n".join(ps))
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", p1], capture_output=True, text=True, encoding="cp949", errors="replace", timeout=120)
    finally:
        os.remove(p1)
    if r.returncode:
        raise Stop(f"양식 쓰기 실패: {r.stderr.strip()[:300]}")


def to_xlsx(src):
    dst = os.path.join(tempfile.gettempdir(), f"fxform_{os.getpid()}.xlsx")
    if os.path.exists(dst):
        os.remove(dst)
    excel_batch([(src, dst, 51)])
    return dst


def save_sheet(slips, tag):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "입력표"
    ws.append(["전표", "일자", "구분", "계정코드", "계정과목", "거래처코드", "거래처", "금액", "적요"])
    for s in slips:
        d = s["day"]
        ws.append([s["slip"], f"{d[:4]}-{d[4:6]}-{d[6:]}", s["gubn"], s["acct"], s["an"], s["code"], s["cn"], s["amt"], s["rem"]])
    dst = os.path.join(DESKTOP, f"트레이드콤_엔화통장_{tag}_입력표.xlsx")
    wb.save(dst)
    back = list(openpyxl.load_workbook(dst).active.iter_rows(min_row=2, values_only=True))
    assert len(back) == len(slips) and all(b[7] == s["amt"] for b, s in zip(back, slips)), "입력표 되읽기 다름"
    return dst


def selftest():
    st = [{"dt": "2026.10.02 14:14:42", "name": "유한회사 트레이드콤", "out": 1000, "inn": 0, "memo": "", "bal": 1000},
          {"dt": "2026.10.12 16:59:43", "name": "GK Dvijenie, INN 253", "out": 0, "inn": 3000, "memo": "M33", "bal": 4000}]
    lines, slips, (bal, avg, won) = plan(st, {"20261002": 900.0, "20261012": 800.0}, 2000, 8.5, {"20261002": [8000]})
    assert bal == 4000 and abs(won - (17000 - 8500 + 24000)) < 1e-6
    assert [(s["acct"], s["gubn"], s["amt"]) for s in slips if s["slip"] == "출1"] == [("93200", "차변", 500), ("10300", "대변", 500)]
    assert [(s["acct"], s["amt"]) for s in slips if s["slip"] == "입2"] == [("10300", 24000), ("10800", 24000)]
    try:
        plan(st, {"20261002": 900.0, "20261012": 800.0}, 2000, 8.5, {})
        raise AssertionError
    except Stop:
        pass
    print("selftest 통과")


def main():
    t0 = time.time()
    ap = argparse.ArgumentParser()
    ap.add_argument("stmt", nargs="?")
    ap.add_argument("--write", action="store_true")
    ap.add_argument("--redo", action="store_true", help="이미 양식에 쓴 달의 입력표만 다시(양식은 안 바꿈)")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    stmt = read_stmt(a.stmt)
    first, bal0, seen, ws = form_state(to_xlsx(FORM))
    if a.redo:
        if a.write or not all(s["dt"] in seen for s in stmt):
            raise Stop("--redo 는 양식에 이미 다 들어간 거래내역만, --write 없이")
        first = row_of(ws, stmt[0]["dt"]); bal0 = num(ws.cell(first - 1, 8).value)
    else:
        stmt = [s for s in stmt if s["dt"] not in seen]
        if not stmt:
            raise SystemExit("거래내역 줄이 모두 양식에 이미 있음 (입력표만 다시: --redo)")
    open_bal = stmt[0]["bal"] + stmt[0]["out"] - stmt[0]["inn"]
    if abs(open_bal - bal0) > 0.5:
        raise Stop("양식 마지막 엔 잔액 ≠ 거래내역 시작 잔액 — 빠진 달이 있는지 확인")
    avg0, won0 = num(ws.cell(first - 1, 9).value), num(ws.cell(first - 1, 10).value)
    days = sorted({re.sub(r"\D", "", s["dt"])[:8] for s in stmt})
    rt = rates(days)
    krw, _ = krw_from_wehago(days[0][4:], days[-1][4:])
    lines, slips, (bal, avg, won) = plan(stmt, rt, bal0, avg0, krw)
    tag = days[0][:6]
    print(f"거래 {len(stmt)}줄(입금 {sum(1 for s in stmt if s['inn'])}·출금 {sum(1 for s in stmt if s['out'])}), 양식 {first}행부터, 전표 {len({s['slip'] for s in slips})}개 {len(slips)}줄")
    print("환율(100엔):", {d[4:]: rt[d] for d in days})
    for s in slips:
        print(f"  {s['slip']:4} {s['day'][4:]} {s['gubn']} {s['acct']} {s['an']:6} 금액 {len(str(s['amt']))}자리  {s['rem'][:40]}")
    dst = save_sheet(slips, tag)
    print(f"[입력표] {dst}")
    if a.write:
        bk = os.path.join(WORK, "백업", f"외화계좌양식_{time.strftime('%Y%m%d_%H%M')}.xls")
        os.makedirs(os.path.dirname(bk), exist_ok=True); shutil.copy2(FORM, bk)
        write_form(lines, first)
        ws2 = openpyxl.load_workbook(to_xlsx(FORM), data_only=True)[SHEET]
        last = first + len(lines) - 1
        ok = abs(num(ws2.cell(last, 8).value) - bal) < 0.5 and abs(num(ws2.cell(last, 10).value) - won) < 1
        print(f"[양식] {len(lines)}줄 씀 (백업 {bk}) — 재검사: 끝 엔 잔액·원화 잔액 {'같음' if ok else '★다름'}")
        if not ok:
            raise Stop("양식 계산값이 스크립트 계산과 다름 — 백업으로 되돌려 확인")
    print(f"[시간] {int(time.time() - t0)}초")


if __name__ == "__main__":
    try:
        main()
    except Stop as e:
        raise SystemExit(f"멈춤: {e}")
