# 읽기만: ledger_pl_2026.json(계정별원장 손익 계정) → 계정 구분 점검 엑셀(바탕화면). 2026-12-17
# 판정은 '확인 필요' 후보일 뿐(짐작): ①같은 적요/거래처가 다른 계정에 소수로 ②낱말 규칙 ③반대 방향(비용 대변·수익 차변)
import sys, os, json, re, collections, datetime
HERE = os.path.dirname(os.path.abspath(__file__)); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from openpyxl.styles import Font, PatternFill
D = json.load(open(os.path.join(HERE, "ledger_pl_2026.json"), encoding="utf-8"))
OUT = os.path.join(os.path.expanduser("~"), "Desktop", f"한미에프앤에프_계정구분점검_{datetime.date.today():%Y%m%d}.xlsx")
# 낱말 → 어울리는 계정 이름들 (shortcut: 손으로 고른 규칙, 다른 회사에 쓰려면 낱말 보강)
RULES = [
    (r"주유|주유소|오일뱅크|하이패스|톨게이트|도로공사|세차|타이어|카센터|정비|자동차검사", {"차량유지비", "여비교통비"}),
    (r"주차", {"차량유지비", "여비교통비", "지급임차료"}),
    (r"한국전력|한전|전기요금", {"전력비", "수도광열비"}),
    (r"도시가스|가스|수도요금|상수도", {"가스수도료", "수도광열비"}),
    (r"국민연금|건강보험|고용보험|산재보험|장기요양", {"복리후생비", "보험료", "세금과공과금"}),
    (r"화재보험|자동차보험|손해보험|화재해상|삼성화재|현대해상|DB손해|KB손해|메리츠", {"보험료", "차량유지비"}),
    (r"택배|대한통운|로젠|한진|퀵|화물|운송|용달|물류", {"운반비", "포장비"}),
    (r"우체국|우편", {"통신비", "운반비"}),
    (r"KT|SKT|에스케이텔|LG유플|엘지유플|인터넷|통신|휴대폰|텔레콤", {"통신비"}),
    (r"화환|꽃|경조|축의|부의|조의|선물", {"접대비(기업업무추진비)", "복리후생비"}),
    (r"재산세|자동차세|면허|주민세|인지|증지|협회비|회비|과태료|벌금|등록세|취득세|환경개선", {"세금과공과금"}),
    (r"이자", {"이자수익", "이자비용"}),
    (r"월세|임차료|렌탈|렌트|리스료", {"지급임차료", "차량유지비", "임대료수입"}),
    (r"세무사|노무|법무|회계법인|기장료|컨설팅|수수료|감정", {"지급수수료"}),
    (r"교육|세미나|연수|강의", {"교육훈련비", "복리후생비"}),
    (r"도서|서점|신문|구독", {"도서인쇄비", "지급수수료"}),
    (r"항공|KTX|코레일|SRT|호텔|숙박|출장|택시|고속버스", {"여비교통비", "접대비(기업업무추진비)"}),
]
REV = {"제품매출", "임대료수입", "이자수익", "잡이익"}
def key(r):
    k = re.sub(r"[\d\s\-\.\(\)\[\]/,]+", "", (r.get("nm_remark") or "") or (r.get("nm_trade") or ""))
    return k[:20]
lines = []
for code, a in D.items():
    real = [r for r in a["rows"] if r.get("da_date_all") and (r.get("mn_bungae_cha") or r.get("mn_bungae_dae")) and (r.get("nm_remark") or "").strip() != "전기이월"]
    s = sum((r["mn_bungae_cha"] or 0) - (r["mn_bungae_dae"] or 0) for r in real)
    bal = [r for r in a["rows"] if r.get("mn_balance") is not None and r.get("da_date_all")]
    if bal: assert abs(s - (bal[-1]["mn_balance"] or 0)) < 1 or abs(-s - (bal[-1]["mn_balance"] or 0)) < 1, f"{code} 줄 합 ≠ 마지막 잔액"
    for r in real: lines.append(dict(code=code, nm=a["nm"], date=r["da_date_all"], rem=(r.get("nm_remark") or "").strip(),
                                     tr=(r.get("nm_trade") or "").strip(), cha=r["mn_bungae_cha"] or 0, dae=r["mn_bungae_dae"] or 0, no=r.get("no_acct"), k=key(r)))
# ① 같은 key 의 계정 분포
dist = collections.defaultdict(collections.Counter)
for L in lines:
    if len(L["k"]) >= 2: dist[L["k"]][L["code"]] += 1
for L in lines:
    why, sug = [], ""
    c = dist.get(L["k"])
    if c and len(c) > 1:
        top, n = c.most_common(1)[0]
        PAY = {"급여", "직원급여", "임원급여", "상여금", "임원상여금"}  # 급여 적요는 급여 계정끼리 나뉘는 게 정상
        if top != L["code"] and n >= 2 and c[L["code"]] < n and not (D[top]["nm"] in PAY and L["nm"] in PAY):
            tn = D[top]["nm"]
            kind = "제조↔판관" if tn == L["nm"] else "다른 계정"
            why.append(f"① 같은 적요가 주로 {top} {tn}({n}건), 여기는 {c[L['code']]}건 [{kind}]"); sug = f"{top} {tn}"
    txt = L["rem"] + " " + L["tr"]
    for pat, ok in RULES:
        if re.search(pat, txt) and L["nm"] not in ok:
            why.append(f"② '{re.search(pat, txt).group()}' → 보통 {'/'.join(sorted(ok))}"); break
    if (L["nm"] in REV and L["cha"]) or (L["nm"] not in REV and L["dae"]):
        why.append("③ 반대 방향(" + ("수익 차변" if L["nm"] in REV else "비용 대변") + ")")
    L["why"], L["sug"] = " / ".join(why), sug
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "요약"
ws.append(["한미에프앤에프 2026 계정별원장 손익 계정(매출~잡손실) 계정구분 점검 — 위하고 SABK0107, 읽기만. 판정은 확인 후보(짐작)"]); ws["A1"].font = Font(bold=True)
ws.append(["계정코드", "계정과목", "줄 수", "확인 후보", "①흩어짐", "②낱말", "③반대방향"])
for code, a in D.items():
    Ls = [L for L in lines if L["code"] == code]
    ws.append([code, a["nm"], len(Ls), sum(1 for L in Ls if L["why"])] + [sum(1 for L in Ls if t in L["why"]) for t in ("①", "②", "③")])
d = wb.create_sheet("확인후보"); e = wb.create_sheet("전체줄")
hd = ["일자", "번호", "계정코드", "계정과목", "적요", "거래처", "차변", "대변", "판정(짐작)", "많이 쓰인 계정"]
YEL = PatternFill("solid", fgColor="FFF2CC")
for sh, rows in ((d, [L for L in lines if L["why"]]), (e, lines)):
    sh.append(hd); [setattr(c, "font", Font(bold=True)) for c in sh[1]]
    for L in sorted(rows, key=lambda L: (L["why"][:1] if sh is d else "", L["code"], L["date"])):
        sh.append([f"{L['date'][:4]}-{L['date'][4:6]}-{L['date'][6:]}", L["no"], L["code"], L["nm"], L["rem"], L["tr"], L["cha"] or None, L["dae"] or None, L["why"], L["sug"]])
        if sh is e and L["why"]:
            for c in sh[sh.max_row]: c.fill = YEL
    for col, w in zip("ABCDEFGHIJ", (11, 7, 9, 18, 34, 26, 14, 14, 60, 20)): sh.column_dimensions[col].width = w
    for row in sh.iter_rows(min_row=2, min_col=7, max_col=8):
        for c in row: c.number_format = "#,##0"
    sh.auto_filter.ref = sh.dimensions; sh.freeze_panes = "A2"
ws.column_dimensions["B"].width = 22
wb.save(OUT)
b = openpyxl.load_workbook(OUT)  # 재검사
assert b["전체줄"].max_row - 1 == len(lines) and b["확인후보"].max_row - 1 == sum(1 for L in lines if L["why"])
cnt = collections.Counter(t for L in lines for t in ("①", "②", "③") if t in L["why"])
print("줄", len(lines), "확인 후보", sum(1 for L in lines if L["why"]), dict(cnt))
print("[재검사] 통과 / 저장:", OUT)
