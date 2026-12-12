# -*- coding: utf-8 -*-
"""한국대학봉사회 퇴거·입주 정리 (2026-12-08 사용자 요청, 읽기만 한 자료로 엑셀 작성)
자료: sabk0103_dump.py(매입매출전표 1~12월 목록) + gl_deposit_dump.py(일반전표 보증금 줄) 가 만든 json.
판단: 품명 'NNN호임대료' 매출이 청구된 달 → 처음 달 > 1 이면 입주, 끝 달 < 마지막 청구 달(LAST) 이면 퇴거.
      같은 거래처의 임대보증금(29400) 받음(대변)·반환(차변), 선수보증금(26300) 을 옆에 놓고 맞는지 본다.
저장: 바탕화면 한국대학봉사회_퇴거입주정리_2026.xlsx, 저장 뒤 다시 열어 원자료와 건수·합계 대조."""
import sys, os, re, json, collections, unicodedata
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
SLIPS = os.path.join(HERE, "sabk0103_목록_한국대학봉사회_2026.json")
GL = os.path.join(HERE, "일반전표_보증금_한국대학봉사회_2026.json")
OUT = os.path.join(os.path.expanduser("~"), "Desktop", "한국대학봉사회_퇴거입주정리_2026.xlsx")
YEL, RED, GRN = PatternFill("solid", fgColor="FFF2CC"), PatternFill("solid", fgColor="F8CBAD"), PatternFill("solid", fgColor="E2EFDA")


def c10(c):
    c = str(c or "").strip()
    return f"{int(c):010d}" if c.isdigit() else c


def room(s):
    m = re.search(r"(\d{3,4})\s*호", unicodedata.normalize("NFKC", str(s or "")))
    return m.group(1) if m else ""


def build(slips, gl):
    rent = [s for s in slips if str(s.get("ty_mth")) == "1" and room(s.get("nm_good")) and "임대료" in str(s.get("nm_good"))]
    per_m = collections.Counter(int(str(s["da_date"])[4:6]) for s in rent)
    full = max(per_m.values())
    last = max(m for m, n in per_m.items() if n >= full / 2)   # 청구가 다 들어온 마지막 달(11월은 2명뿐 → 10월)
    T = {}
    for s in rent:
        k = c10(s["cd_trade"])
        t = T.setdefault(k, {"code": k, "name": s.get("nm_trade"), "rooms": set(), "months": collections.Counter(), "rent": 0})
        t["rooms"].add(room(s["nm_good"])); t["months"][int(str(s["da_date"])[4:6])] += 1; t["rent"] += int(s.get("mn_sum") or 0)
    dep = collections.defaultdict(lambda: {"in": 0, "out": 0, "in_d": [], "out_d": [], "pre": 0, "name": ""})
    for r in gl:
        a = r.get("cd_acctit")
        d = dep[c10(r.get("cd_trade"))]; d["name"] = d["name"] or r.get("nm_trade")
        dr, cr = int(r.get("mn_bungae1") or 0), int(r.get("mn_bungae2") or 0)
        if a == "29400":
            if cr: d["in"] += cr; d["in_d"].append(str(r["da_date"]))
            if dr: d["out"] += dr; d["out_d"].append(str(r["da_date"]))
        elif a == "26300":
            d["pre"] += dr - cr
    rows = []
    for k in sorted(set(T) | {k for k in dep if k}, key=lambda k: (min(T[k]["rooms"]) if k in T else room(dep[k]["name"]) or "9999", k)):
        t, d = T.get(k), dep.get(k, {"in": 0, "out": 0, "in_d": [], "out_d": [], "pre": 0, "name": ""})
        ms = sorted(t["months"]) if t else []
        first, end = (ms[0], ms[-1]) if ms else (None, None)
        st = []
        if t and first > 1: st.append("입주")
        if t and end < last: st.append("퇴거")
        if not t: st.append("청구없음(보증금만)")
        if not st: st.append("계속")
        chk = []
        if "입주" in st and not d["in"]: chk.append("입주인데 올해 보증금 받음 없음")
        if "퇴거" in st and not d["out"]: chk.append("퇴거인데 보증금 반환 없음")
        if d["out"] and t and end >= last: chk.append("보증금 반환했는데 청구 계속")
        if d["in"] and t and first == 1 and min(d["in_d"])[4:6] > "02": chk.append("1월부터 청구인데 보증금을 늦게 받음(재계약·추가?)")
        rows.append({"호수": ", ".join(sorted(t["rooms"])) if t else room(d["name"]), "거래처코드": k, "거래처": (t or {}).get("name") or d["name"],
                     "상태": "·".join(st), "처음청구": first, "끝청구": end, "청구달수": len(ms), "months": set(ms), "임대료합": t["rent"] if t else 0,
                     "보증금받음": d["in"], "받은날": ", ".join(x[4:6] + "/" + x[6:] for x in d["in_d"]), "보증금반환": d["out"],
                     "반환날": ", ".join(x[4:6] + "/" + x[6:] for x in d["out_d"]), "선수보증금": d["pre"], "확인": "; ".join(chk)})
    # 보증금만 있는 줄: 같은 호수·같은 이름(호수·숫자 뺀 글자) 청구 줄이 딱 하나면 그 줄에 붙임 — 보증금을 다른 거래처 코드로 넣은 경우
    nm = lambda s: re.sub(r"[\d\s호()]", "", unicodedata.normalize("NFKC", str(s or "")))
    for r in [r for r in rows if r["상태"] == "청구없음(보증금만)"]:
        hit = [x for x in rows if x is not r and x["청구달수"] and r["호수"] in x["호수"].split(", ") and nm(x["거래처"]) == nm(r["거래처"])]
        if len(hit) != 1:
            continue
        h = hit[0]
        for f in ("보증금받음", "보증금반환", "선수보증금"):
            h[f] += r[f]
        for f in ("받은날", "반환날"):
            h[f] = ", ".join(x for x in (h[f], r[f]) if x)
        h["보증금코드"] = (h.get("보증금코드", "") + " " + r["거래처코드"]).strip()
        rows.remove(r)
    for h in rows:   # 붙인 뒤 판정 다시
        chk = [c for c in h["확인"].split("; ") if c and not c.startswith(("입주인데", "퇴거인데", "보증금 반환했는데"))]
        if "입주" in h["상태"] and not h["보증금받음"]: chk.append("입주인데 올해 보증금 받음 없음")
        if "퇴거" in h["상태"] and not h["보증금반환"]: chk.append("퇴거인데 보증금 반환 없음")
        if h["보증금반환"] and h["청구달수"] and h["끝청구"] >= last: chk.append("보증금 반환했는데 청구 계속")
        if h.get("보증금코드"): chk.append(f"보증금은 다른 거래처코드 {h['보증금코드']}")
        h["확인"] = "; ".join(chk)
    return rows, last, rent


def save(rows, last, path):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "퇴거입주"
    head = ["호수", "거래처코드", "거래처", "상태", "처음청구월", "끝청구월", "청구달수"] + [f"{m}월" for m in range(1, 13)] + \
           ["임대료합(청구)", "임대보증금 받음", "받은날", "임대보증금 반환", "반환날", "선수보증금(차-대)", "확인할 점"]
    ws.append(head)
    for r in rows:
        ws.append([r["호수"], r["거래처코드"], r["거래처"], r["상태"], r["처음청구"], r["끝청구"], r["청구달수"]] +
                  ["●" if m in r["months"] else "" for m in range(1, 13)] +
                  [r["임대료합"], r["보증금받음"], r["받은날"], r["보증금반환"], r["반환날"], r["선수보증금"], r["확인"]])
        i = ws.max_row
        if "퇴거" in r["상태"] or "입주" in r["상태"]:
            for col in (1, 2, 3, 4): ws.cell(i, col).fill = GRN if "입주" in r["상태"] and "퇴거" not in r["상태"] else YEL
        if r["확인"]:
            ws.cell(i, len(head)).fill = RED
    for c in ws[1]: c.font = Font(bold=True); c.alignment = Alignment(horizontal="center")
    for col in ("T", "U", "W", "Y"):
        for c in ws[col][1:]: c.number_format = "#,##0"
    ws.freeze_panes = "D2"
    for col, w in zip("ABCDEFG", (8, 12, 22, 14, 10, 10, 8)): ws.column_dimensions[col].width = w
    for col in "HIJKLMNOPQRS": ws.column_dimensions[col].width = 4.5
    for col, w in zip("TUVWXYZ", (14, 14, 18, 14, 18, 14, 40)): ws.column_dimensions[col].width = w
    n = wb.create_sheet("설명")
    for line in [f"자료: 위하고 매입매출전표입력(매출, 품명 'NNN호임대료') 1~12월, 일반전표 임대보증금(29400)·선수보증금(26300) 2026년 (2026-12-08 조회)",
                 f"청구가 다 들어온 마지막 달 = {last}월 (그 뒤 달은 아직 입력 전으로 봄)",
                 f"입주 = 처음 청구 달이 2월 이후 / 퇴거 = 끝 청구 달이 {last}월 전 / 계속 = 1~{last}월 청구",
                 "임대보증금 받음 = 대변(입금), 반환 = 차변(출금). 작년 이전에 받은 보증금(전기이월)은 일반전표에 없어 여기 안 나옴.",
                 "호수는 품명에서 읽음(보증금만 있는 줄은 거래처 이름에서). 한 거래처가 방을 옮기면 호수가 여럿.",
                 "초록 = 입주, 노랑 = 퇴거(입주·퇴거 둘 다 포함), 빨강 = 확인할 점 있음. 짐작으로 정한 판정이라 사람 확인 필요."]:
        n.append([line])
    n.column_dimensions["A"].width = 120
    wb.save(path)


if __name__ == "__main__":
    slips = json.load(open(SLIPS, encoding="utf-8"))
    gl = [r for r in json.load(open(GL, encoding="utf-8")) if r["cd_acctit"] in ("29400", "26300")]   # json 에 미수금 줄도 있음(보증금 정리용)
    rows, last, rent = build(slips, gl)
    try:
        save(rows, last, OUT)
    except PermissionError:   # 엑셀로 열려 있음 → 시각 붙여 따로
        import datetime
        OUT = OUT.replace(".xlsx", f"_{datetime.datetime.now():%H%M}.xlsx"); save(rows, last, OUT)
    # 저장 뒤 재검사: 다시 열어 원자료와 대조
    ws = openpyxl.load_workbook(OUT)["퇴거입주"]
    got = list(ws.iter_rows(min_row=2, values_only=True))
    assert len(got) == len(rows)
    assert sum(r[19] or 0 for r in got) == sum(int(s.get("mn_sum") or 0) for s in rent), "임대료 합 다름"
    gin = sum(int(r.get("mn_bungae2") or 0) for r in gl if r["cd_acctit"] == "29400" and (r.get("cd_trade") or "").strip())
    gout = sum(int(r.get("mn_bungae1") or 0) for r in gl if r["cd_acctit"] == "29400" and (r.get("cd_trade") or "").strip())
    assert sum(r[20] or 0 for r in got) == gin and sum(r[22] or 0 for r in got) == gout, "보증금 합 다름"
    assert sum(r[6] for r in got if r[6]) == len({(c10(s["cd_trade"]), str(s["da_date"])[4:6]) for s in rent}), "청구 달 수 다름"
    nocode = sum(1 for r in gl if r["cd_acctit"] == "29400" and not (r.get("cd_trade") or "").strip())
    st = collections.Counter(r["상태"] for r in rows)
    print("재검사 통과 — 줄", len(got), "마지막 청구 달", last, "상태", dict(st), "확인할 점", sum(bool(r["확인"]) for r in rows),
          "보증금 거래처 빈 줄(표에 없음)", nocode)
    print(OUT)
