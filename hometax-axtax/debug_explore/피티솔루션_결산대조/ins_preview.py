# -*- coding: utf-8 -*-
"""엑셀만: 전_피티솔루션.json(read_ins.py) → 삼성화재 보험료 2건 57.카과 → 58.카면 고치기 전·후 미리보기. 장부 안 바꿈."""
import json, os, openpyxl
from openpyxl.styles import Font, PatternFill
P = json.load(open("전_피티솔루션.json", encoding="utf-8")); n = lambda v: int(float(v or 0))
wb = openpyxl.Workbook(); w = wb.active; w.title = "전표 미리보기"; Y = PatternFill("solid", fgColor="FFF2CC")
w.append(["피티솔루션 11월 17일 삼성화재 보험료 2건 — 57.카과(공제) → 58.카면(부가세 없음). 미리보기, 장부는 아직 안 바꿈"]); w["A1"].font = Font(bold=True)
w.append(["전표", "상태", "유형", "구분", "계정코드", "계정", "거래처", "차변", "대변"]); [setattr(c, "font", Font(bold=True)) for c in w[2]]
vat = 0
for k, v in P.items():
    L = v["lines"]; s = n(v["row"]["mn_sum"]); vv = sum(n(l["mn_bungae1"]) for l in L if l["cd_acctit"] == "13500"); vat += vv
    rec = lambda l, d: ["2026-" + k[:2] + "-" + k[2:4] + " " + k[5:], None, None, "차변" if str(l["ty_gubn"]) == "3" else "대변", l["cd_acctit"], l["nm_acctit"], l["nm_trade"], d or None, n(l["mn_bungae2"]) or None]
    for l in L: r = rec(l, n(l["mn_bungae1"])); r[1:3] = ["지금", "57.카과"]; w.append(r)
    after = [rec(l, s if l["cd_acctit"] == "82100" else 0) for l in L if l["cd_acctit"] != "13500"]
    assert sum(r[7] or 0 for r in after) == sum(r[8] or 0 for r in after) == s
    for r in after:
        r[1:3] = ["고친 뒤", "58.카면"]; w.append(r)
        for c in w[w.max_row]: c.fill = Y
e = wb.create_sheet("영향")
for r in (["항목", "바뀌는 금액", "설명"], ["매입세액 공제(부가세대급금)", -vat, "2기 확정 부가세에서 공제가 줄어듦(낼 세금이 그만큼 늘어남)"], ["보험료(판관비)", vat, "부가세로 떼었던 금액이 보험료로 돌아옴"], ["영업이익·세전이익", -vat, "이익율은 거의 그대로"], ["미지급비용(국민카드)", 0, "카드 결제액은 그대로"]): e.append(r)
for s_, ws in ((w, (18, 9, 10, 7, 10, 16, 28, 14, 14)), (e, (30, 16, 60))):
    for i, x in enumerate(ws): s_.column_dimensions["ABCDEFGHI"[i]].width = x
    for row in s_.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, int): c.number_format = "#,##0"
out = os.path.join(os.path.expanduser("~"), "Desktop", "피티솔루션_보험료2건_고치기_미리보기_20261224.xlsx"); assert not os.path.exists(out); wb.save(out)
x = openpyxl.load_workbook(out); v = x["영향"]["B3"].value; assert v == vat == 516346 + 94753; print("저장", out, "줄", x.worksheets[0].max_row - 2)
