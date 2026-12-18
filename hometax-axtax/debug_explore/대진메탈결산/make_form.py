# -*- coding: utf-8 -*-
"""대진메탈 9월까지 손익 결산자료입력 폼 (엑셀만, 위하고에 쓰지 않음).
본보기 = 2025 가결산 '대진메탈 결산자료입력_20251126 (2).xlsx'(settlement_check_axtax.build 로 줄 옮김).
재고 = 위하고 저장본 그대로(기말 = 기초 = 2025년 말 재고). 감가상각 = 고정자산관리대장 회사계상상각비(2026 연) 를 9월까지 월수로 안분 → 결산분개(B) 칸.
"""
import sys, os, json, datetime, collections
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, ROOT); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from openpyxl.styles import Font, PatternFill
import settlement_check_axtax as s
N, Y = (int(sys.argv[1]) if len(sys.argv) > 1 else 9), 2026   # 끝 달
GRID = sys.argv[2] if len(sys.argv) > 2 else "grid_확인_new.json"   # read_grid.py 저장본
IJ = int(sys.argv[3]) if len(sys.argv) > 3 else 0   # 가지급금 인정이자(사용자가 준 금액) → 이자수익 결산분개(2025: 미수수익/이자수익 일시 대여금이자)
TPL = r"C:\Users\admin\Desktop\1. 김은정 거래처\1.법인\2025년귀속 법인결산\2025년 귀속 법인 확인\2025년 귀속 가결산\전송\대진메탈 결산자료입력_20251126 (2).xlsx"
OUT = os.path.join(s.DESKTOP, f"대진메탈 {N}월 귀속 결산자료입력_{datetime.date.today():%Y%m%d}.xlsx")
YEL = PatternFill("solid", fgColor="FFFF00")
# 올해 매각 자산: 이름 앞부분 → 매각 전표 적요. 사용자가 매출전표(04-30)에 감가상각비·처분이익을 직접 넣음(2026-12-17)
# → 결산 상각에서 빼고, 처분이익·상각은 위하고 그리드(장부) 값 그대로 씀
SOLD = {"파비스 89저 5950": "89저5950 매각"}


def share(r):
    """9월까지 상각액: 올해 취득분은 취득월~9월, 매각분은 1월~매각월, 나머지는 9개월. 회사계상상각비는 '월수' 만큼의 연 금액."""
    amt, mon, acq = int(float(r["mn_codepre"] or 0)), int(r["cnt_conts"]), str(r["da_acquire"])
    m9 = N - int(acq[4:6]) + 1 if acq[:4] == str(Y) else N
    if any(str(r["nm_fixast"]).startswith(k) for k in SOLD): m9 = 0   # 매각 전표에서 상각함
    if acq[:4] == str(Y): assert mon == 12 - int(acq[4:6]) + 1, f"{r['nm_fixast']} 월수 {mon} ≠ 취득월로 계산"
    else: assert mon == 12, f"{r['nm_fixast']} 월수 {mon}"
    return amt, mon, max(m9, 0), round(amt * max(m9, 0) / mon)


def main():
    grid = json.load(open(os.path.join(HERE, GRID), encoding="utf-8"))   # 매각 전표 고친 뒤 다시 읽음
    fa = json.load(open(os.path.join(HERE, "fa_2026.json"), encoding="utf-8"))["rows"]
    assets = [r for r in fa if r.get("cd_acctit")]
    subs = [r for r in fa if not r.get("cd_acctit")]
    assert not any(r.get("da_trananddisuse") for r in assets), "양도·폐기 자산 있음 — 사람 확인"
    by = collections.OrderedDict()
    for r in assets: by.setdefault(r["nm_acctit"], []).append(r)
    for (k, rs), sub in zip(by.items(), subs):   # 관리대장 소계와 자산 합 대조
        assert sum(int(float(x["mn_codepre"] or 0)) for x in rs) == int(float(sub["mn_codepre"] or 0)), f"{k} 소계 다름"
    dep = {k: sum(share(x)[3] for x in rs) for k, rs in by.items()}
    # 2025 실제 상각(일반전표 12/31 당기말 감가상각비계상, 누계액 계정 코드 → 자산) — 크기 비교용
    s25 = json.load(open(os.path.join(HERE, "slip_2025.json"), encoding="utf-8"))
    ACC = {"20700": "기계장치", "20900": "차량운반구", "21300": "비품", "22000": "시설장치"}
    d25 = collections.Counter()
    for r in s25:
        if str(r.get("cd_acctit")) in ACC and "감가상각비계상" in str(r.get("nm_remark")):
            d25[ACC[str(r["cd_acctit"])]] += int(r.get("mn_bungae2") or 0)
    # 매각 전표(04-30 50001)의 감가상각비(818)·처분이익(914) — 원장 값, 그리드와 맞는지 확인용
    def led(c):
        d = json.load(open(os.path.join(HERE, f"ledger_{c}.json"), encoding="utf-8"))
        return [r for r in (d if isinstance(d, list) else next(v for v in d.values() if isinstance(v, list))) if r.get("da_date")]
    sold_dep = sum(int(float(r["mn_bungae_cha"] or 0)) for r in led("818") if r["no_acct"] == "50001" and any(w in str(r["nm_remark"]) for w in SOLD.values()))
    gain = sum(int(float(r["mn_bungae_dae"] or 0)) for r in led("914") if r["no_acct"] == "50001" and any(w in str(r["nm_remark"]) for w in SOLD.values()))
    gi = [g for g in grid if g["nm_item"].strip() == "유형자산처분이익"]
    assert len(gi) == 1 and (gi[0]["p1"] or 0) == gain, "그리드 처분이익 ≠ 원장 914"
    dh = [g for g in grid if g["nm_item"].strip() == "4). 감가상각비"][0]
    assert (dh["p0"] or 0) == sold_dep, "그리드 감가상각비 결산분개 칸 ≠ 매각 전표 감가상각비"
    rep, rowmap = s.build(TPL, grid, 10, N, OUT)
    wb = openpyxl.load_workbook(OUT); ws = wb.active
    row = {}
    for i, g in enumerate(grid): row.setdefault(g["nm_item"].strip(), []).append(3 + i)
    R = lambda name, k=0: row[name][k]
    ws["A1"] = f"대진메탈 {Y}.{N:02d}.{__import__("calendar").monthrange(Y, N)[1]} (위하고 {datetime.date.today():%Y.%m.%d} 조회)"
    ws["F2"] = f"기말재고=2025년 말 재고(기초와 같음), 감가상각비=고정자산 {N}월까지 안분(노란 칸, 매각 89저5950은 매각 전표 상각·처분이익 그대로) / " + (f"가지급금인정이자 {IJ:,} → 이자수익 결산분개(노란 칸, 미수수익/이자수익)" if IJ else "가지급금인정이자 반영안됨")
    hd = R("4). 감가상각비")
    for k, v in dep.items():
        r = next(x for x in range(hd + 1, hd + 6) if ws.cell(x, 1).value.strip() == k)
        ws.cell(r, 2).value = v; ws.cell(r, 2).fill = YEL; ws.cell(r, 4).value = f"=B{r}"
    last = hd + 4
    ws.cell(hd, 4).value = f"=B{hd}+SUM(D{hd+1}:D{last})"   # B{hd} = 위하고 결산분개(매각 전표 상각)
    ws.cell(hd, 5).value = "B칸 = 89저5950 매각 전표(04-30)의 감가상각비(장부)"
    sg = R("4. 판매비와 일반관리비")
    ws.cell(sg, 4).value = f"=C{R('1). 직원급여 외')}+B{R('2). 퇴직급여(전입액)')}+B{R('3). 퇴직보험충당금전입액')}+D{hd}+D{R('5). 대손상각')}"
    ws.cell(R("5. 영업이익"), 4).value = f"=D{R('3. 매출총이익')}-D{sg}"
    ws.cell(R("유형자산처분이익"), 5).value = "89저5950 매각(04-30) — 사용자가 매출전표에 직접 넣은 값(장부)"
    if IJ:   # 인정이자 → 이자수익 B, 영업외수익 합계를 수식으로
        ri, h1, h0 = R("이자수익"), R("1). 이자수익외"), R("6. 영업외 수익")
        kids = range(h1 + 1, R("3). 준비금 환입액"))
        assert ws.cell(h1, 4).value == sum(ws.cell(r, 3).value or 0 for r in kids), "이자수익외 합계 ≠ 아래 줄 합"
        assert ws.cell(h0, 4).value == ws.cell(h1, 4).value + (ws.cell(h1 + len(kids) + 1, 4).value or 0), "영업외수익 ≠ 이자수익외+준비금"
        ws.cell(ri, 2).value = IJ; ws.cell(ri, 2).fill = YEL; ws.cell(ri, 2).number_format = "#,##0"
        ws.cell(ri, 5).value = "가지급금 인정이자(11월 말 기준, 사용자 제공) — 미수수익/이자수익"
        ws.cell(h1, 4).value = f"=SUM(C{h1+1}:C{kids[-1]})+B{ri}"
        ws.cell(h0, 4).value = f"=D{h1}+D{h1+len(kids)+1}"
        for r in (h1, h0): ws.cell(r, 4).fill = YEL
    # 앞해 이익율: 본보기의 '2024년 이익율' → 2025 (read_pl_2025.py 저장본, 손익계산서 전기 칸 세전이익÷매출액)
    pl = json.load(open(os.path.join(HERE, "pl_2025.json"), encoding="utf-8"))[0]["body"]
    pg = lambda n: [x for x in pl if x["nm_acctit"].strip() == n]
    ps, pe = pg("Ⅰ. 매출액"), pg("Ⅷ. 법인세차감전이익"); assert len(ps) == len(pe) == 1
    rate = round(float(pe[0]["mn_btotal2"]) / float(ps[0]["mn_btotal2"]), 4)
    assert abs(rate * 100 - float(pe[0]["percent2"])) < 0.01, "2025 이익율 ≠ 위하고 비율 칸"
    lab = [cc for rr in ws.iter_rows() for cc in rr if cc.value == "2024년 이익율"]; assert len(lab) == 1, "2024년 이익율 칸"
    lab[0].value = "2025년 이익율"; ws.cell(lab[0].row, 7).value = rate; ws.cell(lab[0].row, 7).number_format = "0.00%"
    ws.cell(R("8. 법인세차감전이익"), 4).value = f"=D{R('5. 영업이익')}+D{R('6. 영업외 수익')}-D{R('7. 영업외 비용')}"
    for name in ("4. 판매비와 일반관리비", "5. 영업이익", "8. 법인세차감전이익"):
        ws.cell(R(name), 4).fill = YEL
    # 안분 근거 시트
    a = wb.create_sheet("감가상각 안분")
    a.append([f"고정자산관리대장 {Y} 회사계상상각비(연) → 1~{N}월 안분 (올해 취득분 = 취득월~{N}월)"]); a["A1"].font = Font(bold=True)
    a.append(["계정", "자산명", "취득일", "상각월수(연)", "회사계상상각비(연)", f"{N}월까지 월수", f"{N}월까지 상각비"])
    for k, rs in by.items():
        for x in rs:
            amt, mon, m9, v = share(x)
            a.append([k, x["nm_fixast"], f"{x['da_acquire'][:4]}-{x['da_acquire'][4:6]}-{x['da_acquire'][6:]}", mon, amt, m9, v])
        a.append([k + " 소계", "", "", "", sum(share(x)[0] for x in rs), "", dep[k]])
        a.cell(a.max_row, 1).font = Font(bold=True)
    a.append([]); a.append(["매각", "89저5950 (위 표에서 0)", "2026-04-30", "매각 전표 감가상각비", sold_dep, "매각 전표 처분이익", gain])
    a.append([]); a.append(["참고: 2025년 실제 상각(일반전표 12/31)", "", "", "", f"{N}/12 환산", "", ""])
    for k in by:
        a.append([k, "", "", "", round(d25[k] * N / 12), "", dep[k]])
    for c in "ABCDEFG": a.column_dimensions[c].width = 16 if c != "B" else 34
    for r in a.iter_rows(min_row=3):
        for c in r[4:7]:
            if isinstance(c.value, int): c.number_format = "#,##0"
    tmp = OUT + ".tmp.xlsx"; wb.save(tmp); os.replace(tmp, OUT)
    # 재검사
    b = openpyxl.load_workbook(OUT).active
    bad = []
    for i, g in enumerate(grid):
        if b.cell(3 + i, 1).value != g["nm_item"]: bad.append(f"{3+i}행 과목")
        if b.cell(3 + i, 3).value != (g.get("p1") or 0): bad.append(f"C{3+i} 위하고와 다름")
    for k, v in dep.items():
        r = next(x for x in range(hd + 1, hd + 6) if b.cell(x, 1).value.strip() == k)
        if b.cell(r, 2).value != v: bad.append(f"{k} 상각비 칸")
    if b.cell(R("유형자산처분이익"), 3).value != gain: bad.append("처분이익 칸")
    if b.cell(hd, 2).value != sold_dep: bad.append("감가상각비 결산분개 칸")
    if IJ and b.cell(R("이자수익"), 2).value != IJ: bad.append("인정이자 칸")
    if not any(cc.value == "2025년 이익율" for rr in b.iter_rows() for cc in rr): bad.append("2025년 이익율 칸")
    if grid[R("(10).기말 상품 재고액") - 3]["p1"] != grid[R("(1). 기초 상품 재고액") - 3]["p1"]: bad.append("기말재고≠기초재고")
    errs = s.excel_errors(OUT)
    tot = sum(dep.values())
    print("\n".join(rep))
    print(f"감가상각 {N}월까지:", {k: s.dig(v) for k, v in dep.items()}, "합", s.dig(tot))
    print(f"2025 실제×{N}/12:", {k: s.dig(round(d25[k] * N / 12)) for k in by})
    print("매각 전표 처분이익:", s.dig(gain), "| 매각 전표 감가상각비:", s.dig(sold_dep), "| 89저5950 결산 상각:", [share(x)[3] for x in assets if any(str(x["nm_fixast"]).startswith(k) for k in SOLD)])
    print("[재검사]", bad or "통과", "[엑셀 오류]", errs or "없음")
    print("저장:", OUT)


if __name__ == "__main__":
    main()
