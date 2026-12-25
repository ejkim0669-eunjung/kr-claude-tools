"""조사용(읽기만): gl_0601_1031.json 의 98003 줄 ↔ 양식 JPY 원화 — 날짜별 차이·누적. 먼저 gl_read.py 0601 1031."""
import sys, os, re, json, collections
sys.path.insert(0, r"C:\hometax-axtax"); sys.dont_write_bytecode = True; sys.stdout.reconfigure(encoding="utf-8")
import openpyxl, tradecom_fx_krw_axtax as k
n = k.num; d = collections.defaultdict(lambda: [0, 0])
ws = openpyxl.load_workbook(k.to_xlsx(k.FORM), data_only=True)["JPY"]
for x in k.read_form(ws, k.CUR["JPY"][1]):
    d[re.sub(r"\D", "", x["dt"])[:8]][0] += n(ws.cell(x["r"], 11).value) - n(ws.cell(x["r"], 12).value)
for r in json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "gl_0601_1031.json"), encoding="utf-8")):
    if str(r["cd_acctit"]) == "10300" and r.get("cd_trade") == "0000098003":
        d[str(r["da_date"])][1] += n(r["mn_bungae1"]) - n(r["mn_bungae2"])
cum = 0; big = []
for day in sorted(d):
    e = d[day][1] - d[day][0]; cum += e
    if abs(e) > 1.5: big.append((day, round(e)))
print(len(d), "일, 하루 2원 이상 차이:", big or "없음", "| 끝 누적 차이", round(cum), "원")
