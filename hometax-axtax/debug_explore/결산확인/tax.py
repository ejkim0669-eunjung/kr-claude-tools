# -*- coding: utf-8 -*-
"""읽기만: 국세 납부내역증명 PDF ↔ 일반전표(gl_2026.json) 대조 → build.py '세금 납부 대조' 시트. 판정은 한미에프앤에프세금대조\\match.py 와 같음(같음/날짜다름 ±20일/묶음/없음)."""
import sys, os, re, glob, datetime as dt, collections
sys.path[:0] = [os.path.dirname(os.path.abspath(__file__)), r"C:\hometax-axtax"]
import core as C, pdfplumber
DESK = os.path.join(os.path.expanduser("~"), "Desktop")

def gukse(firm):
    """[(구분, 세목, 귀속, 납부일, 합계)] — 증명의 '귀속연월 세목 납부일 합계' 줄."""
    out = []
    with pdfplumber.open(glob.glob(os.path.join(DESK, f"{firm}_국세납부내역증명_2026*.pdf"))[0]) as d:
        for p in d.pages:
            t = p.extract_text() or ""
            g = re.findall(r"^(\d{4}-\d{2}) (\S+) (\d{4}-\d{2}-\d{2}) ([\d,]+)$", t, re.M)
            assert len(g) == len(re.findall(r"\d{4}-\d{2}-\d{2}", t.split("증명발급대상")[0])), f"{firm} 못 읽은 줄"
            out += [("국세", b, a, c, int(m.replace(",", ""))) for a, b, c, m in g]
    return sorted(out, key=lambda x: x[3])

def lines(firm):
    d8 = lambda v: dt.datetime.strptime(str(v), "%Y%m%d").date()
    return [dict(d=d8(r["da_date"]), no=C.s(r["no_acct"]), acct=f'{C.s(r["cd_acctit"])} {C.s(r["nm_acctit"])}', rem=C.s(r["nm_remark"]), tr=C.s(r["nm_trade"]),
                 dr=C.n(r["mn_bungae1"]), cr=C.n(r["mn_bungae2"])) for r in C.J(C.GL[firm]) if r.get("da_date")]

def match(pay, L):
    D = dt.date.fromisoformat
    def find(amt, day, win):
        for side in ("dr", "cr"):
            c = [l for l in L if l[side] == amt and abs((l["d"] - day).days) <= win]
            if c: return sorted(c, key=lambda l: abs((l["d"] - day).days))
        return []
    res = []
    for p in pay:
        c = find(p[4], D(p[3]), 0); st = "같음"
        if not c: c = find(p[4], D(p[3]), 20); st = "날짜다름" if c else "납기 전" if "납기미도래" in p[1] else "없음"
        key = set(re.findall(r"\d{4}", p[1].replace("2026", ""))) | {w for w in ("기술사", "전문공사", "엔지니어링") if w in p[1]}   # 같은 금액 여럿이면 차량번호·면허 이름으로
        res.append([p, st, sorted(c, key=lambda l: -sum(k in l["rem"].replace(" ", "") for k in key))])
    by = collections.defaultdict(list)
    for r in res:
        if r[1] == "없음": by[r[0][3]].append(r)
    for day, g in by.items():
        c = find(sum(r[0][4] for r in g), D(day), 20) if len(g) > 1 else []
        for r in g if c else []: r[1], r[2] = f"묶음({len(g)}건 합)", c
    return res

def jibang(firm):
    """지방세 세목별 과세증명(위택스 PDF)의 '소 계' 줄 = 고지 한 건(본세+교육세), 납부일 포함."""
    g = glob.glob(os.path.join(DESK, f"*{firm}_지방세과세증명_*_2026*.pdf"))
    if not g: return []
    out, first, ym = [], None, None
    with pdfplumber.open(g[0]) as d: t = "\n".join(p.extract_text() or "" for p in d.pages)
    L = t.split("\n")
    for k, x in enumerate(L):
        m = re.match(r"^(\S.*?) (\d{4}-\d{2}) (신고분|정기분|수시분|\S+분) \d+ ([\d,]+) 원", x)
        if m and first is None: first, ym = m.group(1), m.group(2)
        m = re.match(r"^소 계 (.*?) ?([\d,]+) 원 ?(.*)$", x)
        if m:
            what = m.group(1) or (L[k-1] + " " + L[k+1]); day = re.search(r"납부 : (\d{4})\.(\d{2})\.(\d{2})", x)
            out.append(("지방세", f"{first or ''} {what.replace('강남구 ', '', 1)}".strip() + (" [납기미도래]" if "납기미도래" in x else ""), ym, "-".join(day.groups()) if day else ym + "-28", int(m.group(2).replace(",", "")))); first = None
            assert "완납" in x or "납기미도래" in x, "완납 아닌 줄: " + x
    tot = int(re.search(r"^합계 ([\d,]+) 원", t, re.M).group(1).replace(",", ""))
    assert sum(x[4] for x in out) == tot, f"{firm} 지방세 합 {sum(x[4] for x in out)} ≠ 증명 {tot}"
    return sorted(out, key=lambda x: x[3])

NOTE = {("도화기술", "2026-01-12", 2918570): "장부는 같은 날 전표 4 '서울특지방소' 예수금 5,804,150 한 줄(그날 낸 원천세 합의 약 10%). 차액 2,885,580은 강남구 밖 지자체 납부분으로 보임(짐작) — 그 지자체 납부서·과세증명으로 확인",
        ("도화기술", "2026-12-02", 48240): "따로 적힌 줄 없음. 12월 8일 내일처럼법무사(전환사채 제2회 등기) 미지급금 105,240에 공과금으로 들어 있는 것으로 보임(짐작) — 법무사 영수증 내역 확인",
        ("도화기술", "2026-04-14", 2188650): "장부는 4월 9일(차량 취득일) 전표 2에 같은 금액 — 증명의 납부일은 4월 14일",
        ("피티솔루션", "2026-01-12", 11003210): "장부는 같은 날 전표 5 '서울특지방소' 예수금 15,269,950 한 줄(원천세의 10%와 맞음). 차액 4,266,740은 강남구 밖 지자체 납부분으로 보임(짐작) — 그 지자체 납부서·과세증명으로 확인"}

def book(firm):
    """결산확인 엑셀에 '세금 납부 대조' 시트 추가(새 파일 _세금반영), 정희폼 결산자료의 '확인할 것'에도 한 줄."""
    import form, openpyxl, build_table as T
    L = lines(firm); pay = gukse(firm) + jibang(firm); R = match(pay, L); cnt = collections.Counter(st.split("(")[0] for _, st, _ in R)
    k = collections.Counter(p[0] for p in pay); bad = [f"{p[3][5:]} {p[1][:28]}" for p, st, _ in R if st == "없음"]; late = [f"{p[3][5:]}→장부 {c[0]['d']:%m-%d} {p[1][:20]}" for p, st, c in R if st == "날짜다름"]
    seen = f"국세 납부내역증명 {k['국세']}건, 강남구 지방세 과세증명 {k['지방세']}건 ↔ 일반전표: " + ", ".join(f"{a} {n}건" for a, n in cnt.items())
    todo = "; ".join(filter(None, ["같은 금액이 장부에 없음 — " + ", ".join(bad) + " ('세금 납부 대조' 메모)" if bad else "", "날짜 확인 — " + ", ".join(late) if late else "", "12월 24일 발급분이라 그 뒤 납부는 없음. 강남구 밖 지방세(다른 시·군)는 이 증명에 없음"]))
    src = os.path.join(form.B, f"{firm}_결산확인_20261224.xlsx"); alt = src.replace(".xlsx", "_홈택스반영.xlsx"); src = alt if os.path.exists(alt) else src
    out = os.path.join(form.B, f"{firm}_결산확인_20261224_세금반영.xlsx"); wb = openpyxl.load_workbook(src)
    row = [r for r in wb["확인할 것"].iter_rows() if r[0].value == "세금 납부"]; assert len(row) == 1
    row[0][1].value, row[0][2].value = seen, todo
    T.table(wb, "세금 납부 대조", ["구분", "세목", "귀속/부과", "납부일(증명)", "금액(증명)", "판정", "전표일", "번호", "계정", "적요", "거래처", "메모"],
            [[*p, st, str(c[0]["d"]) if c else None, c[0]["no"] if c else None, c[0]["acct"] if c else None, c[0]["rem"] if c else None, c[0]["tr"] if c else None, NOTE.get((firm, p[3], p[4]))] for p, st, c in R],
            (8, 46, 10, 12, 15, 14, 12, 7, 20, 34, 18, 60), (5,))
    w = wb["세금 납부 대조"]
    for r in w.iter_rows(min_row=2):
        if r[5].value != "같음":
            for z in r: z.fill = T.YEL
    wb.save(out); T.recalc(out)
    v = openpyxl.load_workbook(out, data_only=True); w = v["세금 납부 대조"]
    assert w.max_row - 1 == len(pay) and sum(r[4].value for r in w.iter_rows(min_row=2)) == sum(p[4] for p in pay)
    assert not [1 for q in v for r in q.iter_rows() for z in r if isinstance(z.value, str) and z.value.startswith("#")]
    form.make(firm, ("세금 납부", seen + ". " + todo)); print(" ", os.path.basename(out), seen, "/", todo)

if __name__ == "__main__":      # 인자 없음 = 대조만 보기, 회사 이름 = 엑셀까지
    for f in sys.argv[1:]: book(f)
    for f in C.GL if len(sys.argv) < 2 else []:
        L = lines(f); pay = gukse(f) + jibang(f); print("==", f, len(pay), "건, 전표", len(L), "줄")
        for p, st, c in match(pay, L):
            if p[0] == "지방세" or st != "같음": print(p[:4], st, [(str(l["d"]), l["no"], l["acct"], l["rem"]) for l in c[:3]])
