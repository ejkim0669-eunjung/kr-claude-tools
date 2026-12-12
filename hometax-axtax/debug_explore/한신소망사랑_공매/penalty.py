# 한신소망사랑 2026년 1기 부가세 수정신고 가산세 계산(수임료 매입세액 불공제분) — 2026-12-10
import json, os, sys, datetime as D
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
row = [o["row"] for o in json.load(open(os.path.join(HERE, "통일_매입매출.json"), encoding="utf-8")) if o["row"].get("nm_good") == "수임료"]
assert len(row) == 1
TAX = int(float(row[0]["mn_vat"]))            # 과소신고납부세액 = 공제 취소할 매입세액
DUE = D.date(2026, 7, 27)                      # 7/25 토요일 → 다음 월요일(국세기본법 §5)
assert D.date(2026, 7, 25).weekday() == 5
def months_after(d, n):
    y, m = d.year + (d.month - 1 + n) // 12, (d.month - 1 + n) % 12 + 1
    return D.date(y, m, d.day)
def cut(day):                                   # 국세기본법 §48②1 감면율
    for n, r in ((1, .9), (3, .75), (6, .5), (12, .3), (18, .2), (24, .1)):
        if day <= months_after(DUE, n): return r
    return 0
out = [f"과소신고납부세액(공제 취소 매입세액): {TAX:,}원", f"법정신고·납부기한: {DUE} (7/25 토요일이라 7/27)",
       "과소신고가산세 = 세액 × 10% (§47의3①2, 부정행위 아님) × (1 − 감면율 §48②1)",
       "납부지연가산세 = 세액 × 일수 × 22/100,000 (§47의4①1, 시행령 §27의4①), 일수 = 7/28 ~ 납부일 전날(조문대로)", ""]
out.append("신고·납부일 | 감면율 | 과소신고가산세 | 일수 | 납부지연가산세 | 가산세 합 | 추가 납부 합계")
for day in (D.date(2026, 12, 10), D.date(2026, 12, 15), D.date(2026, 12, 31), D.date(2027, 1, 27), D.date(2027, 1, 28)):
    r = cut(day); kwa = int(TAX * 0.10 * (1 - r)); n = (day - DUE).days - 1; nap = int(TAX * n * 22 / 100000)
    out.append(f"{day} | {int(r*100)}% | {kwa:,} | {n} | {nap:,} | {kwa+nap:,} | {TAX+kwa+nap:,}")
    assert n >= 0
out.append(""); out.append("※ 원 단위 절사. 납부일을 일수에 넣는 방식이면 일수 +1(납부지연가산세가 하루치 더). 실제 금액은 홈택스 수정신고 화면 계산을 따름.")
p = os.path.join(os.path.expanduser("~"), "Desktop", "한신소망사랑_2026년1기_수정신고_가산세_20261210.txt")
open(p, "w", encoding="utf-8").write("\n".join(out)); print("\n".join(l for l in out if "|" not in l or l.startswith("신고")))
print("저장", p)
# 재검사: 다시 읽어 줄 수
assert open(p, encoding="utf-8").read().count("|") >= 30
