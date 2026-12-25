# -*- coding: utf-8 -*-
"""조사용(2026-12-23): 위하고 12/25 급여(읽기만) ↔ 대장 엑셀 '급여작업' 시트 ↔ 11월. 인자 = 대장.xlsx [--reuse]"""
import sys, os, re, tempfile, shutil, openpyxl
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
OUT = os.path.dirname(os.path.abspath(__file__)); DEC = os.path.join(OUT, "대진메탈_급여자료_2026-12_현재.xlsx")
if "--reuse" not in sys.argv:
    from playwright.sync_api import sync_playwright
    from wehago_paystmt_sheet_axtax import open_screen
    from wehago_payroll_check_axtax import CDP
    from dohwa_payroll_check_axtax import download_run
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(CDP).contexts[0]
        main = [g for g in c.pages if "wehago.com/#/main" in g.url][0]
        sa, why = open_screen(c, main, "7278103528", "대진메탈")
        if not sa: sys.exit(why)
        try: shutil.copyfile(download_run(sa, 2026, 12, "20261225", "2", tempfile.mkdtemp())[0], DEC)
        finally: sa.close()
MAP = {"Q": "기본급", "R": "연장근로수당", "S": "휴일근로수당", "T": "식대", "U": "차량유지비", "W": "미사용연차수당", "X": "상여", "Z": "추가휴일수당",
       "AA": "무급휴가", "AB": "전월소급", "AF": "국민연금", "AG": "건강보험", "AH": "장기요양보험료", "AI": "고용보험", "AJ": "소득세", "AK": "지방소득세",
       "AC": "지급액계", "AU": "공제액계", "AV": "차인지급액"}
def wh(path):
    ws = openpyxl.load_workbook(path).active
    h = {}
    for k in range(1, ws.max_column + 1):
        t = ws.cell(2, k).value or ws.cell(1, k).value
        if t: h.setdefault(str(t).strip(), k)
    num = lambda v: round(float(str(v).replace(",", ""))) if re.fullmatch(r"-?[\d,.]+", str(v or "")) else 0
    return h, {re.sub(r"\s", "", str(ws.cell(r, 2).value)): {k: num(ws.cell(r, c).value) for k, c in h.items() if k not in ("사원코드", "사원명")} | {"code": ws.cell(r, 1).value}
               for r in range(3, ws.max_row + 1) if ws.cell(r, 2).value}
h, dec = wh(DEC); _, nov = wh(os.path.join(OUT, "대진메탈_급여자료_2026-11_내려받기.xlsx"))
print("항목:", list(h)); print("이름:", list(dec))
ws = openpyxl.load_workbook(sys.argv[1], data_only=True)["급여작업"]
for r in range(8, 22):
    nm = re.sub(r"\s", "", ws[f"C{r}"].value); f = {k: round(ws[f"{c}{r}"].value or 0) for c, k in MAP.items()}; f["국민연금 두루누리"] = ws[f"AL{r}"].value or 0
    d, o = dec.get(nm), nov.get(nm)
    if not d: print(nm, "위하고 12월에 없음"); continue
    ks = [k for k in {**f, **d} if k != "code"]
    print(nm, d["code"], "| 대장≠위하고12:", {k: (f.get(k), d.get(k)) for k in ks if (f.get(k) or 0) != (d.get(k) or 0)},
          "| 12≠11(위하고):", {k: (d.get(k), (o or {}).get(k)) for k in ks if o and (d.get(k) or 0) != (o.get(k) or 0)})
