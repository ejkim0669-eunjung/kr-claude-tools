# -*- coding: utf-8 -*-
"""매입_자산의심 엑셀 '확인 결과' 칸에 실제 분개 확인 결과 적기 (2026-12-24). 인자: 한미|트레이드콤|허장원. 빈 칸만 채우고 다른 칸이 그대로인지 재검사."""
import os, sys, shutil, openpyxl
sys.stdout.reconfigure(encoding="utf-8")
F = r"C:\Users\admin\Desktop\매입_자산의심_회사별_20261224.xlsx"
A = "이미 자산 — "; Z = " (2026-12-24 위하고 분개 확인)"
R = {("2026-01-19", 50001): A + "선급금을 2/9 전표 50001에서 시설장치로 대체" + Z,
     ("2026-01-26", 50001): A + "선급금을 2/11 전표 50001에서 기계장치로 대체" + Z,
     ("2026-02-09", 50001): A + "시설장치 (1/19 계약금 포함)" + Z,
     ("2026-02-11", 50001): A + "기계장치 (1/26 계약금 포함)" + Z,
     ("2026-03-20", 50005): A + "이 전표는 부가세만. 탱크 대금은 3/23 일반전표 13번에서 기계장치 (12/23 읽은 원장으로 확인)",
     ("2026-06-30", 50024): A + "기계장치 (계약금·중도금은 건설중인자산에서 대체)" + Z}
T = {("2026-03-16", 50001): "차 값은 분개에 없음(부가세대급금/미지급금만). 같은 날 현대캐피탈 선수금은 차량운반구, 월 리스료는 차량유지비 — 리스로 보임(짐작). "
     "계약서로 금융/운용리스 확인 필요: 금융리스면 차량운반구·리스부채, 운용리스면 차는 자산 아님·선수금 계정 검토. 부가세 미지급금 지급 전표도 확인" + Z}
H = {("2026-08-20", 50002): "실제 분개도 차량유지비/미지급금 — 전액 비용으로 들어가 있음. 같은 금액의 기타보증금이 시산표에 남아 있어 리스보증금과 상계하고 차를 인수한 것으로 보임(짐작). "
     "리스 종료·인수 서류와 자동차등록증(명의·취득일) 확인 뒤 맞으면 차량운반구/기타보증금으로 수정 검토, 업무용승용차 한도(소득세법 33조의2)도 확인 (2026-12-25 위하고 분개 확인)"}
SH, R = {"허장원": ("25.허장원 마주", H), "한미": ("70.한미에프앤에프", R), "트레이드콤": ("71.트레이드콤코리아", T)}[sys.argv[1]]
if os.path.exists(os.path.join(os.path.dirname(F), "~$" + os.path.basename(F))):
    raise SystemExit("엑셀이 열려 있음 — 닫고 다시")
dump = lambda wb: {(w.title, c.coordinate): c.value for w in wb for row in w.iter_rows() for c in row if c.value is not None}
wb = openpyxl.load_workbook(F); before = dump(wb); ws = wb[SH]
hr = next(r for r in range(1, 10) if ws.cell(r, 1).value == "의심정도")
col = {c.value: c.column for c in ws[hr]}
want = {}
for k, txt in R.items():
    hit = [r for r in range(hr + 1, ws.max_row + 1) if (str(ws.cell(r, col["일자"]).value)[:10], ws.cell(r, col["전표번호"]).value) == k]
    if len(hit) != 1: raise SystemExit(f"{k} 줄 {len(hit)}개 — 멈춤")
    c = ws.cell(hit[0], col["확인 결과"])
    if c.value not in (None, txt): raise SystemExit(f"{k} 이미 적힌 값 있음 — 멈춤")
    c.value = txt; c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="center"); want[(SH, c.coordinate)] = txt
bak = r"C:\hometax-axtax\백업\매입자산의심_확인결과전_20261224_" + sys.argv[1] + ".xlsx"
if not os.path.exists(bak): shutil.copy2(F, bak)
ws.column_dimensions[openpyxl.utils.get_column_letter(col["확인 결과"])].width = 50
wb.save(F)
after = dump(openpyxl.load_workbook(F))
assert after == {**before, **want}, "재검사 다름"
print("적은 칸", sorted(k[1] for k in want), "· 나머지 칸 그대로 · 확인 결과 열 너비", ws.column_dimensions[openpyxl.utils.get_column_letter(col["확인 결과"])].width)
