# -*- coding: utf-8 -*-
"""엑셀만: 지방세 과세증명(강남구) ↔ 장부 → 국세 대조 엑셀에 '지방세 대조' 시트 추가 + 결산확인 '세금 납부' 줄. 시트가 이미 있으면 멈춤"""
from local import *
import openpyxl, shutil, tempfile
from copy import copy
sys.path.insert(0, r"C:\hometax-axtax"); from axtax_common import excel_batch
DT = "C:/Users/admin/Desktop/"; D1 = DT + "도화기술_피티솔루션 결산자료_20261224/"; OUT = D1 + "도화기술_피티솔루션_국세납부_장부대조_20261224.xlsx"
CK = {f: [d + f"{f}_결산확인_20261224.xlsx" for d in (D1, DT + "2026년 귀속 결산/피티,도화구조,도화기술/")] for f in GL}
for p in [OUT] + sum(CK.values(), []): assert not os.path.exists(os.path.join(os.path.dirname(p), "~$" + os.path.basename(p))), "열려 있음 " + p
wb = openpyxl.load_workbook(OUT); assert "지방세 대조" not in wb.sheetnames, "이미 있음"
shutil.copyfile(OUT, os.path.join(tempfile.mkdtemp(), "before.xlsx"))
gram = lambda t: {t[i:i+2] for i in range(len(t) - 1)}
R, cnt = [], collections.Counter()
for f in GL:
    gl = read(f)[1]; used = set()
    ref = [g for g in gl if s(g["cd_acctit"]) == "10300" and side(g) == "차" and s(g["da_date"]) == "20260402" and "강남구지방소득" in s(g["nm_remark"])]; assert len(ref) == 1
    for c in sorted(cert(f), key=lambda c: c["납부일"] or "99999999"):
        d = c["납부일"]; ref_amt = 0; note = ""
        txt = lambda g: re.sub(r"\s", "", "".join(s(x["nm_trade"]) + s(x["nm_remark"]) for x in slip(gl, g)))
        bank = [g for g in gl if s(g["da_date"]) == d and s(g["cd_acctit"]) == "10300" and side(g) == "대" and (g["da_date"], g["no_acct"]) not in used]
        if "2025년 12월" in c["대상"]:
            h = [g for g in bank if amt(g) == c["금액"] + amt(ref[0])]; ref_amt = amt(ref[0]); note = "낸 금액 − 4월 2일 강남구 환급(연말정산분) = 증명서 금액"
        else: h = [g for g in bank if amt(g) == c["금액"]]
        if "취득세" in c["세목"]: h = [g for g in gl if s(g["nm_acctit"]) == "차량운반구" and amt(g) == c["금액"]]; note = "4월 9일 기아에 차값과 함께 보냄, 구청 납부일은 4월 14일. 차량운반구에 들어 있음"
        if len(h) > 1:
            k = gram(re.sub(r"\s", "", c["대상"])); h.sort(key=lambda g: -len(k & gram(txt(g)))); assert len(k & gram(txt(h[0]))) > len(k & gram(txt(h[1]))), c
        r = len(R) + 3; day = f"{d[:4]}-{d[4:6]}-{d[6:]}" if d else "납기 전"
        if h:
            g = h[0]; used.add((g["da_date"], g["no_acct"])); cnt[f, "같음"] += 1; gd = s(g["da_date"])
            R.append([f, day, c["세목"], c["대상"], c["금액"], f"{gd[:4]}-{gd[4:6]}-{gd[6:]}", amt(g), -ref_amt or None, f"=G{r}+N(H{r})-E{r}", int(g["no_acct"]), "같음", (note + " / " if note else "") + " / ".join(f"{side(x)} {s(x['nm_acctit'])} {amt(x):,}" for x in slip(gl, g) if x is not g)])
        else:
            cnt[f, "없음"] += 1
            R.append([f, day, c["세목"], c["대상"], c["금액"], None, None, None, None, None, "장부에 없음", "법무사가 대신 낸 것으로 보임(짐작). 12월 8일 법무사에 보낸 돈 중 세금계산서에 없는 부분이 미지급금 차변으로만 있음" if d else "12월 정기분 자동차세, 증명서에 '납기미도래'. 낸 기록 없음"])
print(dict(cnt)); assert cnt == {("도화기술", "같음"): 8, ("도화기술", "없음"): 2, ("피티솔루션", "같음"): 17}
src = wb["국세 납부 대조"]; w = wb.create_sheet("지방세 대조", 2)
w["A1"] = "지방세 세목별 과세증명서(강남구, 2026-12-24 발급) ↔ 장부 (차이 = 장부 + 환급 − 증명서)"; w["A1"].font = copy(src["A1"].font)
w.append(["회사", "납부일", "세목", "대상", "증명서 금액", "장부 날짜", "장부 금액", "나중에 받은 환급", "차이", "전표번호", "결과", "같은 전표의 다른 줄·메모"]); [w.append(x) for x in R]
for i, x in enumerate([12, 12, 26, 34, 14, 12, 14, 14, 9, 9, 12, 70]): w.column_dimensions[chr(65 + i)].width = x
Y = openpyxl.styles.PatternFill("solid", fgColor="FFF2CC")
for r in w.iter_rows(min_row=2, max_col=12):
    for c in r:
        b = src["A2" if c.row == 2 else "A3"]; c.font, c.border, c.alignment, c.fill = copy(b.font), copy(b.border), copy(b.alignment), copy(b.fill)
        if c.row > 2 and c.column in (5, 7, 8, 9): c.number_format = "#,##0"
        if c.row > 2 and r[10].value != "같음": c.fill = Y
w.freeze_panes = "A3"; w.page_setup.orientation = "landscape"; w.page_setup.paperSize = 9; w.page_setup.fitToHeight = 0; w.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
z = wb["요약·확인할 것"]; assert z["B11"].value == "지방세" and "종합부동산세" in z["B6"].value
z["C11"], z["D11"] = "강남구 과세증명서 27건 중 25건이 장부와 같음(1월 지방소득세 2건은 4월 환급을 빼면 같음). 나머지 2건은 도화기술 — 아래 두 줄. 이천시·성남시·제주 지방세는 강남구 증명서에 안 나와 장부 줄만 '지방세·환급' 시트에 있음", "이천시·성남시·제주까지 보려면 그 지역 증명서가 더 필요"
z["C6"] = z["C6"].value + ". 재산세 적요는 제주 대포동 풍림빌리지 — 종부세 금액으로 거꾸로 계산한 공시가격이 이 집 재산세와 비슷함(짐작)"
for x in (["도화기술", "12월 2일 등록면허세(등록)", "장부에 없음. 12월 8일 법무사(전환사채 등기)에 보낸 돈 중 세금계산서에 없는 6자리가 미지급금 차변으로만 있어, 등록면허세 등 대납 비용이 빠진 것으로 보임(짐작)", "법무사 영수증에서 대납 내역 확인 뒤 비용으로 고치기"],
          ["도화기술", "12월 정기분 자동차세", "증명서에 납기 전으로 있고 장부에 없음. 2026년 하반기분 세금", "12월 31일 세금과공과금 / 미지급금으로 넣을지 결정"]):
    z.append(x)
    for a, b in zip(z[z.max_row], z[11]): a.font, a.border, a.alignment = copy(b.font), copy(b.border), copy(b.alignment)
wb.save(OUT)
t = os.path.join(tempfile.mkdtemp(), "x.xlsx"); excel_batch([(OUT, t, 51)]); v = openpyxl.load_workbook(t, data_only=True); shutil.copyfile(t, OUT)
q = list(v["지방세 대조"].iter_rows(min_row=3, values_only=True)); assert len(q) == 27 and all(r[8] == 0 for r in q if r[10] == "같음")
for f in GL: assert sum(r[4] for r in q if r[0] == f) == sum(c["금액"] for c in cert(f))
print("오류", [c.coordinate for w in v for r in w.iter_rows() for c in r if isinstance(c.value, str) and c.value.startswith("#")], v.sheetnames)
for r in q: print(r[0], r[1], r[2][:12], r[3][:26], "|", r[9], r[10], r[11][:60])
NEW = {"도화기술": ("국세 13건은 장부와 모두 같음. 지방세(강남구)는 10건 중 8건 같음, 2건은 장부에 없음 ('국세납부_장부대조' 엑셀)", "12월 2일 등록면허세(법무사 대납)와 12월 자동차세를 장부에 넣을지 결정"),
       "피티솔루션": ("국세 13건, 지방세(강남구) 17건이 장부와 모두 같음 ('국세납부_장부대조' 엑셀)", "종합부동산세가 어느 부동산분인지(제주 집으로 짐작), 1월 원천세 잡이익 차이 확인. 이천시·성남시·제주 지방세는 증명서가 없어 대조 안 함")}
src = open("../결산확인/build.py", encoding="utf-8").read()
for f, ps in CK.items():
    for p in ps:
        b = openpyxl.load_workbook(p); w = b["확인할 것"]; before = {(x.title, c.coordinate): c.value for x in b for r in x.iter_rows() for c in r}
        r = [r for r in w.iter_rows() if r[0].value == "세금 납부"]; assert len(r) == 1; r = r[0]; old = (r[1].value, r[2].value); r[1].value, r[2].value = NEW[f]; b.save(p)
        t = os.path.join(tempfile.mkdtemp(), "x.xlsx"); excel_batch([(p, t, 51)]); shutil.copyfile(t, p); a = openpyxl.load_workbook(p)
        print(f, "바뀐 칸", [c.coordinate for x in a for rr in x.iter_rows() for c in rr if before.get((x.title, c.coordinate)) != c.value])
    k = f'("세금 납부", "{old[0]}", "{old[1]}")'; assert src.count(k) == 1; src = src.replace(k, f'("세금 납부", "{NEW[f][0]}", "{NEW[f][1]}")')
open("../결산확인/build.py", "w", encoding="utf-8", newline="").write(src)
