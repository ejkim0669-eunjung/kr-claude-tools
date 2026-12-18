# -*- coding: utf-8 -*-
"""89저5950 매각 정리 분개 미리보기(엑셀만, 위하고에 안 씀) → 바탕화면. 입력표 시트는 wehago_slip_upload_axtax.py 형식.
분개(2026-04-30, 일반전표 1건): 차) 감가상각비 4월까지분 / 대) 누계액 같은 금액 · 차) 차량운반구(잘못 잡힌 대변 취소) · 감가상각누계액(전기말+4월까지)
                                대) 기계장치 취득가 · 유형자산처분이익
"""
import sys, os, json, datetime, openpyxl
from openpyxl.styles import Font, PatternFill
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
OUT = rf"C:\Users\admin\Desktop\대진메탈_매각전표정리_미리보기_{datetime.date.today():%Y%m%d}.xlsx"
n = lambda v: int(float(v or 0))
fa = json.load(open(os.path.join(HERE, "fa_2026.json"), encoding="utf-8"))["rows"]
a = [r for r in fa if str(r.get("nm_fixast", "")).startswith("파비스 89저 5950")]
assert len(a) == 1 and a[0]["nm_acctit"] == "기계장치" and not a[0].get("da_trananddisuse"), "대장 89저5950 상태가 조사 때와 다름"
a = a[0]
d = json.load(open(os.path.join(HERE, "ledger_208.json"), encoding="utf-8"))
led = [r for r in (d if isinstance(d, list) else next(v for v in d.values() if isinstance(v, list))) if r.get("da_date")]
hit = [r for r in led if "89저5950 매각" in str(r.get("nm_remark"))]
assert len(hit) == 1 and hit[0]["da_date"] == "04-30" and n(hit[0]["mn_bungae_cha"]) == 0
sale = n(hit[0]["mn_bungae_dae"]); trade = (str(hit[0].get("cd_trade") or ""), str(hit[0].get("nm_trade") or ""))
base, acc, year_dep, mon = n(a["mn_base"]), n(a["mn_ftdepsum"]), n(a["mn_codepre"]), int(a["cnt_conts"])
assert mon == 12
dep4 = round(year_dep * 4 / 12)               # 결산폼(make_form.py)과 같은 식
gain = sale - (base - acc - dep4)
assert gain > 0, "처분손실 — 유형자산처분손실 계정으로 바꿔야 함"
R = "89저5950 매각 정리"
lines = [  # 전표, 일자, 구분, 계정코드, 계정과목, 금액, 적요, 거래처코드, 거래처
    (1, "2026-04-30", "차변", "81800", "감가상각비", dep4, f"{R} - 1~4월 감가상각", "", ""),
    (1, "2026-04-30", "대변", "20700", "감가상각누계액", dep4, f"{R} - 1~4월 감가상각", "", ""),
    (1, "2026-04-30", "차변", "20800", "차량운반구", sale, f"{R} - 차량운반구 대변 잘못 잡힌 것 취소", *trade),
    (1, "2026-04-30", "차변", "20700", "감가상각누계액", acc + dep4, f"{R} - 기계장치 누계액 정리(전기말+4월까지)", "", ""),
    (1, "2026-04-30", "대변", "20600", "기계장치", base, f"{R} - 기계장치 취득가 제거", "", ""),
    (1, "2026-04-30", "대변", "91400", "유형자산처분이익", gain, f"{R} - 처분이익", *trade),
]
dr = sum(x[5] for x in lines if x[2] == "차변"); cr = sum(x[5] for x in lines if x[2] == "대변")
assert dr == cr, "차대 다름"
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "입력표"
ws.append(["전표", "일자", "구분", "계정코드", "계정과목", "금액", "적요", "거래처코드", "거래처"])
for x in lines: ws.append(list(x))
ws.append(["", "", "", "", "차변합 = 대변합", dr, "", "", ""])
for r in ws.iter_rows(min_row=2):
    r[5].number_format = "#,##0"
for c, w in zip("ABCDEFGHI", (6, 12, 7, 9, 16, 15, 48, 11, 22)): ws.column_dimensions[c].width = w
g = wb.create_sheet("근거")
rows = [
    ["대진메탈 89저5950 크레인집게차 매각 정리 — 미리보기(위하고 반영 안 함)"],
    [],
    ["지금 장부", "04-30 매출전표(50001) 차량운반구 대변 = 매각대금. 그런데 이 자산은 대장·장부 모두 기계장치, 누계액·처분손익 없음"],
    ["고칠 방법", "매출전표(부가세 신고분)는 그대로 두고, 04-30 일반전표 1건으로 정리"],
    [],
    ["항목", "금액", "어디서"],
    ["매각대금(차량운반구 대변)", sale, "계정별원장 208, 04-30 50001"],
    ["취득가(기초가액)", base, "고정자산관리대장"],
    ["전기말 상각누계액", acc, "고정자산관리대장"],
    ["2026 연 상각비 × 4/12", dep4, "대장 회사계상상각비(연) × 4/12 — 결산폼과 같음"],
    ["처분 때 장부가", base - acc - dep4, "취득가 − 전기말누계 − 4월까지 상각"],
    ["유형자산처분이익", gain, "매각대금 − 장부가 — 결산폼 처분이익과 같아야 함"],
    [],
    ["★확인할 것", "① 91400 유형자산처분이익 코드가 이 회사 계정에 있는지(더존 기본 코드로 짐작, 확인 안 함)"],
    ["", "② 이 전표를 넣으면 4월까지 상각이 장부에 들어가므로, 결산 때 89저5950 상각은 넣지 않음(결산폼은 지금 4개월치를 결산분개로 넣어 둠 → 전표 넣은 뒤엔 빼야 이중 아님)"],
    ["", "③ 넣은 뒤 고정자산등록에서 89저5950 양도 처리(양도일 2026-04-30) — 사람"],
    ["", "④ 매각대금이 세금계산서 공급가액과 같은지(매출전표 원본은 안 봄)"],
]
for r in rows: g.append(r)
g["A1"].font = Font(bold=True)
for r in g.iter_rows(min_row=7, max_row=12):
    r[1].number_format = "#,##0"
g.column_dimensions["A"].width = 26; g.column_dimensions["B"].width = 18; g.column_dimensions["C"].width = 90
wb.save(OUT)
# 재검사: 저장본 다시 열어 차대·결산폼 처분이익과 대조
b = openpyxl.load_workbook(OUT)["입력표"]
L = [[c.value for c in r] for r in b.iter_rows(min_row=2, max_row=1 + len(lines))]
assert sum(x[5] for x in L if x[2] == "차변") == sum(x[5] for x in L if x[2] == "대변") == dr
form = openpyxl.load_workbook(rf"C:\Users\admin\Desktop\대진메탈 9월 귀속 결산자료입력_{datetime.date.today():%Y%m%d}.xlsx").active
fg = [form.cell(r, 2).value for r in range(3, form.max_row + 1) if str(form.cell(r, 1).value or "").strip() == "유형자산처분이익"]
print("결산폼 처분이익과 같음:", fg == [gain])
print("저장:", OUT)
for x in lines: print(x[2], x[3], x[4], f"{len(str(x[5]))}자리", "|", x[6], "|", "거래처있음" if x[7] else "")
print("차대 합", f"{len(str(dr))}자리", "같음")
