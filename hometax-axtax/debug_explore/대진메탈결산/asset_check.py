# -*- coding: utf-8 -*-
"""대진메탈 매입 검토 파일 자산 줄 ↔ 계정별원장(206·208·207·209) ↔ 고정자산관리대장 대조 → 바탕화면 엑셀 (읽은 json 만 씀)"""
import sys, os, json, datetime, openpyxl
from openpyxl.styles import Font, PatternFill
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
SRC = r"C:\Users\admin\Desktop\대진메탈_전자세금계산서(매입)_20261217_검토.xlsx"
OUT = rf"C:\Users\admin\Desktop\대진메탈_자산반영_점검_{datetime.date.today():%Y%m%d}.xlsx"
n = lambda v: int(float(v or 0))
def led(c):
    d = json.load(open(os.path.join(HERE, f"ledger_{c}.json"), encoding="utf-8"))
    return [r for r in (d if isinstance(d, list) else next(v for v in d.values() if isinstance(v, list))) if r.get("da_date")]
L = {c: led(c) for c in ("206", "208", "207", "209")}
fa = json.load(open(os.path.join(HERE, "fa_2026.json"), encoding="utf-8"))["rows"]
f = lambda k: next(r for r in fa if str(r.get("nm_fixast", "")).startswith(k))
lc = lambda c, k: sum(n(r["mn_bungae_cha"]) for r in L[c] if k in str(r["nm_remark"]))
src = openpyxl.load_workbook(SRC).worksheets[0]
sup = lambda i: n(src.cell(i, 6).value)
ok = lambda b: "같음" if b else "다름"
rows = [
 ["01-20", "고소작업리프트_Mantall XE100W", 146, src.cell(146, 9).value, "기계장치", f("고소작업")["nm_acctit"], sup(146), lc("206", "고소작업"), n(f("고소작업")["mn_new"]),
  ok(sup(146) == lc("206", "고소작업") == n(f("고소작업")["mn_new"])), "반영됨. 검토 파일(옛 내려받기)엔 '상품'·검토표시 없음 → 지금 장부는 기계장치로 고쳐져 있음"],
 ["04-28", "함코파비스 1.9톤 히아브 크레인집게차", 2, src.cell(2, 9).value, "차량운반구", f("함코파비스 1.9톤 히아브")["nm_acctit"], sup(2), lc("208", "히아브 크레인집게차"), n(f("함코파비스 1.9톤 히아브")["mn_new"]),
  "대장 = 본체 + 04-15 의무보험", "반영됨(차량운반구). ★대장 금액에 의무보험(04-15 원장 208)이 들어감 → 보험료(비용) 대상인지 확인"],
 ["05-04", "함코파비스 취득세·채권·인지·번호판·등록대행", "", "", "차량운반구", f("함코파비스 1.9톤 크레인집게차 취득세")["nm_acctit"], "", sum(n(r["mn_bungae_cha"]) for r in L["208"] if r["da_date"] == "05-04"), n(f("함코파비스 1.9톤 크레인집게차 취득세")["mn_new"]),
  ok(sum(n(r["mn_bungae_cha"]) for r in L["208"] if r["da_date"] == "05-04") == n(f("함코파비스 1.9톤 크레인집게차 취득세")["mn_new"])), "반영됨(부대비용 6줄 합 = 대장 '취득세' 1건)"],
 ["05-05", "HIAB 12500XG", 3, src.cell(3, 9).value, "기계장치", f("HIAB")["nm_acctit"], sup(3), lc("206", "HIAB"), n(f("HIAB")["mn_new"]),
  ok(sup(3) == lc("206", "HIAB") == n(f("HIAB")["mn_new"])), "반영됨. 트럭에 붙은 크레인이면 차량운반구 검토(검토 파일 메모)"],
]
s = f("파비스 89저 5950"); sale = next(n(r["mn_bungae_dae"]) for r in L["208"] if "매각" in str(r["nm_remark"]))
rows.append(["04-30", "89저5950 5.5t 크레인집게차 매각(대양모터스)", "", "", "차량운반구(대변)", s["nm_acctit"], "", sale, n(s["mn_base"]),
  "★다름", f"★매각 전표가 차량운반구 대변으로만 잡힘 — 대장은 기계장치·양도 처리 없음, 누계액(207·209) 2026 줄 {len(L['207']) + len(L['209'])}개, 처분손익 없음. "
           "→ 기계장치 취득가 대변·누계액 차변·처분이익, 대장 양도 처리 필요. 결산폼 감가상각도 이 자산 9개월치가 들어가 있음"])
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "자산반영 점검"
ws.append([f"대진메탈 2026 자산 반영 점검 ({datetime.date.today():%Y.%m.%d}, 위하고 계정별원장·고정자산관리대장 조회) — 수선비 줄은 사용자 결정대로 제외"])
ws["A1"].font = Font(bold=True)
ws.append(["일자", "자산", "검토파일 행", "검토파일 차변계정", "지금 장부 계정(원장)", "고정자산대장 계정", "매입 공급가액", "원장 금액", "대장 금액(신규/취득가)", "금액", "판정·할 일"])
red = PatternFill("solid", fgColor="FFC7CE")
for r in rows:
    ws.append(r)
    if "★" in r[-1]:
        for c in ws[ws.max_row]: c.fill = red
for r in ws.iter_rows(min_row=3):
    for c in r[6:9]:
        if isinstance(c.value, int): c.number_format = "#,##0"
for c, w in zip("ABCDEFGHIJK", (7, 36, 8, 14, 16, 14, 14, 14, 16, 18, 90)): ws.column_dimensions[c].width = w
wb.save(OUT)
b = openpyxl.load_workbook(OUT).active
assert [b.cell(3 + i, 11).value for i in range(len(rows))] == [r[-1] for r in rows]
print("저장:", OUT); [print(r[0], r[1], "|", r[9], "|", r[10]) for r in rows]
