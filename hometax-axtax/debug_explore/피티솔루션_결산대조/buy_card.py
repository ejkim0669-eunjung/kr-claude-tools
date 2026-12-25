# -*- coding: utf-8 -*-
"""조회만: 피티솔루션 통합조회(1기·2기 × 예정·확정) 매입항목 사업용신용카드·현금영수증(공제대상) ↔ 위하고 57·61. → 매입카드_날짜.json"""
import sys, os, json, subprocess, time, pdfplumber
sys.path.insert(0, r"C:\hometax-axtax")
import hometax_axtax as ha, wehago_card_cash_match_axtax as wc, wehago_research_salary_axtax as W
HERE = os.path.dirname(os.path.abspath(__file__)); W.FIRM = "피티솔루션"; biz = W.biz_no(); DAY = "20261224"
root = rf"C:\Users\admin\Desktop\홈택스_조회결과_결산확인\{DAY}"
rows = json.load(open(os.path.join(HERE, f"위하고_{DAY}.json"), encoding="utf-8"))["lines"]
res = {}
def read_pdf(p, y0, y1):   # 통합조회_인쇄.pdf 매입항목 [공급가액, 세액] — 과세기간 칸이 조건과 같을 때만
    with pdfplumber.open(p) as d: T = [[str(c or "").replace("\n", "").replace(" ", "") for c in r] for t in d.pages[0].extract_tables() for r in t]
    if not any(c == f"2026{y0:02d}01-2026{y1:02d}{ {3:31,6:30,9:30,12:31}[y1] }" for r in T for c in r) or not any("피티솔루션" in c for r in T for c in r): sys.exit("PDF 과세기간·상호가 조건과 다름")
    o = {}
    for key, lab in (("card", "사업용신용카드"), ("cash", "현금영수증"), ("inv", "전자세금계산서")):
        h = [r for r in T if len(r) == 10 and r[6] == lab]
        if len(h) != 1: sys.exit(f"PDF 매입 {lab} 줄 {len(h)}개")
        o[key] = [int(h[0][8].replace(",", "")), int(h[0][9].replace(",", ""))]
    return o
for ki in ("1기", "2기"):
    for rtn in ("예정", "확정"):
        out = os.path.join(root, f"통합_{ki}{rtn}"); f = os.path.join(out, "피티솔루션")
        if not os.path.exists(os.path.join(f, "통합조회_인쇄.pdf")):
            ha.navigate_to_screen(ha.TonghapScreen(), time.time() + 120, notify_every=60)
            r = subprocess.run([sys.executable, "-I", r"C:\hometax-axtax\hometax_axtax.py", "tonghap", "--biz-no", biz, "--name", "피티솔루션", "--year", "2026",
                                "--ki", ki, "--rtn", rtn, "--out", out], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=200)
            print(ki, rtn, r.stdout.strip().splitlines()[-2:], r.stderr[-300:], os.listdir(f) if os.path.isdir(f) else "폴더 없음", flush=True); time.sleep(3)
        y0 = {"1기": 1, "2기": 7}[ki] + (3 if rtn == "확정" else 0); y1 = y0 + 2
        th = read_pdf(os.path.join(f, "통합조회_인쇄.pdf"), y0, y1); wp = wc.sum_wehago_purchase(rows, [f"2026-{m:02d}" for m in range(y0, y1 + 1)])
        res[f"{y0}~{y1}월"] = {"ht": th, "wh": wp}
        print(f"{y0}~{y1}월", {k: ["같음" if a == b else f"차이 {len(str(abs(a-b)))}자리 {'홈>위' if a>b else '위>홈'} (홈 {'0' if not a else str(len(str(a)))+'자리'})" for a, b in zip(th[k], wp[k])] for k in ("card", "cash")}, flush=True)
json.dump(res, open(os.path.join(HERE, f"매입카드_{DAY}.json"), "w", encoding="utf-8"), ensure_ascii=False)
