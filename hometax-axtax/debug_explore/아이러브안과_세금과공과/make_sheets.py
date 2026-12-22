# 송도·아트센터 2026 재산세 세금과공과 입력표(일반전표 업로드용) — 2026-12-20. 2025 모양: 차 81700 / 대 33800 거래처 '안과'(코드 없음)
# 송도 = 연수구 과세증명(cert_songdo) 묶음 합 / 아트센터 = 안과 장부에서 33800 으로 보낸 신사동 609-4 건물·토지 나머지(원장_338.json 2026)
import sys, os, json, collections, openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cert_songdo import CERT_SONGDO
HERE = os.path.dirname(os.path.abspath(__file__))
v = lambda x: int(float(x.get("mn_bungae_cha") or 0)) - int(float(x.get("mn_bungae_dae") or 0))
ilv = json.load(open(os.path.join(HERE, "원장_338.json"), encoding="utf-8"))["2026"]
def rest(d, no):
    a = [v(x) for x in ilv if str(x.get("da_date_all"))[:8] == d and int(x["no_acct"]) == no]
    assert len(a) == 1, (d, no, a); return a[0]
g = collections.defaultdict(int)
for k, _, a, _ in CERT_SONGDO: g[k] += a
SHEETS = {
    "송도": [("2026-07-31", g["송도 C1818 건물"], "(송도동) C동 1818호 재산세(건축물)"),
             ("2026-09-29", g["송도 C1818 토지"], "(송도동) C동 1818호 재산세(토지)")],
    "아트센터": [("2026-07-31", rest("20260731", 30), "신사동609-4 재산세(건축물) (546.61/714.65)"),
                 ("2026-09-29", rest("20260929", 16), "신사동609-4 재산세(토지) (546.61/887.69)")],
}
# 송도분은 안과 장부 인출금 줄과도 같아야 함(7/31 #29, 9/29 #13)
assert [x[1] for x in SHEETS["송도"]] == [rest("20260731", 29), rest("20260929", 13)]
for name, rows in SHEETS.items():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "입력표"
    ws.append(["전표", "일자", "구분", "계정코드", "계정과목", "금액", "적요", "거래처"])
    for n, (d, amt, rm) in enumerate(rows, 1):
        ws.append([n, d, "차변", "81700", "세금과공과금", amt, rm, ""])
        ws.append([n, d, "대변", "33800", "인출금", amt, rm, "안과"])
    out = os.path.join(HERE, f"입력표_{name}_재산세_2026.xlsx"); wb.save(out)
    chk = list(openpyxl.load_workbook(out).active.iter_rows(min_row=2, values_only=True))
    assert len(chk) == 4 and all(chk[i][5] == chk[i + 1][5] for i in (0, 2))
    print(out, "줄", len(chk))
