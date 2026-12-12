# -*- coding: utf-8 -*-
r"""통장 확인표 ↔ 위하고 일반전표 대조 (읽기만, 2026-12-10 에이블투앤티포 첫 사용).
python -I wehago_bank_confirm_axtax.py 입금확인.xlsx 출금확인.xlsx [--firm 에이블투앤티포] [--fresh]
- 확인표 = 거래처가 통장 줄마다 무슨 돈인지 적어 준 엑셀(첫 시트, 날짜 MM-DD·적요·차변·대변·확인·메모).
  출금 파일은 C열(차변)=출금액, 입금 파일은 D열(대변)=입금액. 확인 칸은 출금 D열, 입금 E열.
- 위하고 일반전표 1월1일~오늘을 읽어(같은 날 json 있으면 재사용, --fresh=다시) 날짜·금액으로 그 줄의 전표를 찾고,
  예금 아닌 상대 계정이 PROPOSE(확인 → 계정) 와 같은지 본다. 결과는 바탕화면 <회사>_통장확인대조_YYYYMMDD.xlsx.
- 금액·이름은 엑셀에만, 화면엔 건수만.
"""
import sys, os, re, json, argparse, datetime, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from openpyxl.styles import PatternFill

sys.stdout.reconfigure(encoding="utf-8")
TODAY = datetime.date.today()
BANK = re.compile(r"예금|현금")   # 통장 쪽 계정
# 확인 글자 → (제안 계정 이름, 위하고 계정 이름 정규식). 사용자 승인 2026-12-10 ('이 안으로 대조')
PROPOSE_OUT = [
    (r"프리랜서", "미지급금", r"미지급금"),   # 지급일에 사업소득 계상(지급수수료 총액/예수금/미지급금 실지급) 전표가 이미 있음 — 2026-12-10 확인
    (r"추후\s*발행|일부\s*발행", "선급금", r"선급금"),
    (r"오입금\s*반환", "외상매출금", r"외상매출금"),   # 더 받은 매출 돌려줌 — 2026-12-10
    (r"전자세금계산서", "미지급금", r"미지급금"),   # 이 회사 매입 세금계산서 분개 대변=미지급금(거래처) — 2026-12-10 확인
    (r"경조사비", "복리후생비", r"복리후생비"),
    (r"보증금\s*반환|보증금반환", "외상매출금", r"외상매출금"),   # 받을 때 외상매출금(현금영수증)으로 잡아 같은 계정으로 되돌림 — 2026-12-10
    (r"보증금", "임차보증금", r"임차보증금"),
    (r"손해보험", "보험료", r"보험료"),
    (r"환불", "외상매출금", r"외상매출금"),   # 받을 때 외상매출금(현금영수증) — 2026-12-10
    (r"대출\s*보증료", "지급수수료", r"지급수수료"),   # 메모 칸에 적힘
]
PROPOSE_IN = [
    (r"카드매출", "외상매출금", r"외상매출금"),
    (r"대여", "단기차입금", r"차입금"),   # 김정빈(대성푸드)에게서 빌림 — 2026-12-10
    (r"보증금\s*반환", "미지급금", r"미지급금"),   # 수성 렌탈 지급(미지급금 차) 돌려받음 — 2026-12-10
]


def read_list(path, kind):
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    out = []
    for n, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not r[0]:
            continue
        m = re.match(r"^(\d{1,2})-(\d{1,2})$", str(r[0]).strip())
        if not m:
            raise SystemExit(f"{kind} {n}행 날짜 모양 '{r[0]}' — MM-DD 아님")
        amt = r[2] if kind == "출금" else r[3]
        conf, memo = (r[3], r[4]) if kind == "출금" else (r[4], r[5])
        out.append(dict(kind=kind, row=n, date=int(f"{TODAY.year}{int(m.group(1)):02d}{int(m.group(2)):02d}"),
                        remark=r[1], amt=int(amt or 0), conf=str(conf or "").strip(), memo=str(memo or "").strip()))
    return out


def propose(it):
    text = f"{it['conf']} {it['memo']}" if it["kind"] == "출금" else it["conf"]
    for pat, name, acct in (PROPOSE_OUT if it["kind"] == "출금" else PROPOSE_IN):
        if re.search(pat, text):
            return name, acct
    return None, None


def amt(r):
    return int(r.get("mn_bungae1") or 0) + int(r.get("mn_bungae2") or 0)


def debit(r):   # 1 출금(현금 대변 → 이 줄 차변) 3 차변
    return str(r.get("ty_gubn")) in ("1", "3")


def match(items, rows):
    """날짜 같은 전표 중 통장(예금) 줄 금액 = 확인표 금액(출금=예금 대변, 입금=예금 차변) 인 것. 같은 날·같은 금액 여럿이면 순서대로 나눠 줌."""
    slips = collections.defaultdict(list)
    for r in rows:
        if not r.get("da_date"):   # 빈 새 줄
            continue
        slips[(int(r["da_date"]), str(r["no_acct"]))].append(r)
    used = set()
    for it in items:
        want_debit = it["kind"] == "입금"
        cands = []
        for key, lines in slips.items():
            if key[0] != it["date"] or key in used:
                continue
            if any(BANK.search(str(l.get("nm_acctit"))) and debit(l) == want_debit and amt(l) == it["amt"] for l in lines):
                cands.append(key)
            elif all(not BANK.search(str(l.get("nm_acctit"))) for l in lines) and any(debit(l) != want_debit and amt(l) == it["amt"] for l in lines):
                cands.append(key)   # 출금/입금 구분 전표(현금 줄이 안 보임)
        it["cands"] = len(cands)
        if cands:   # 여럿이면 적요가 확인표 적요와 같은 전표 먼저 (2026-12-10 5/12 환불 세 줄에서 틀림)
            same = lambda k: any(str(l.get("nm_remark") or "").replace(" ", "") == str(it.get("remark") or "").replace(" ", "") for l in slips[k])
            cands.sort(key=lambda k: not same(k))
            used.add(cands[0])
            it["slip"] = cands[0]
            it["lines"] = [l for l in slips[cands[0]] if not BANK.search(str(l.get("nm_acctit")))]
    return items


def judge(it):
    name, acct = propose(it)
    it["want"] = name or ""
    if "slip" not in it:
        return "없음"
    now = {str(l.get("nm_acctit")) for l in it["lines"]}
    if len(now) > 1:
        now.discard("지급수수료")   # 이체수수료 줄은 따로 나눈 것
    it["now"] = ", ".join(sorted(now))
    if not name:
        return "확인필요"
    if all(re.search(acct, a) for a in now):
        return "같음"
    if any(re.search(acct, a) for a in now):
        return "확인필요"   # 여러 줄 중 일부만 (원천세 예수금 줄 등) — 사람 판단
    return "고침"


# 바로 고칠 확인 글자 → (새 계정 코드, 계정 칸에 치는 값). 나머지 '고침'은 보류(사람 판단) — 2026-12-10
FIX = [(r"추후\s*발행|일부\s*발행", "13100", "131"), (r"경조사비", "81100", "811"), (r"대출\s*보증료", "83100", "831")]


def plan_fix(items):
    """고침 줄 → (고칠 [(it, 줄, 코드, 칠 값)], 보류 [(it, 까닭)]). 상대 줄이 미지급금 하나·거래처 빈칸·후보 하나일 때만."""
    todo, hold = [], []
    for it in items:
        if it.get("st") != "고침":
            continue
        text = f"{it['conf']} {it['memo']}"
        fx = next(((code, typed) for pat, code, typed in FIX if re.search(pat, text)), None) if it["kind"] == "출금" else None
        ls = it.get("lines", [])
        why = ("계정 정할 것(보류 묶음)" if not fx else "상대 줄이 하나가 아님" if len(ls) != 1 else
               "지금 계정이 미지급금 아님" if ls[0].get("cd_acctit") != "25300" else
               "거래처가 이미 있음(메모 상호와 맞는지 사람 확인)" if str(ls[0].get("nm_trade") or "").strip() else
               "같은 날·금액 후보 여럿" if it["cands"] != 1 else None)
        if why:
            hold.append((it, why))
        else:
            todo.append((it, ls[0], *fx))
    return todo, hold


def selftest():
    rows = [dict(da_date=20261110, no_acct="1", ty_gubn="4", nm_acctit="보통예금", mn_bungae1=0, mn_bungae2=967),
            dict(da_date=20261110, no_acct="1", ty_gubn="3", nm_acctit="미지급금", mn_bungae1=967, mn_bungae2=0),
            dict(da_date=20261110, no_acct="2", ty_gubn="1", nm_acctit="외주용역비", mn_bungae1=967, mn_bungae2=0),
            dict(da_date=20261111, no_acct="1", ty_gubn="3", nm_acctit="보통예금", mn_bungae1=50, mn_bungae2=0),
            dict(da_date=20261111, no_acct="1", ty_gubn="4", nm_acctit="외상매출금", mn_bungae1=0, mn_bungae2=50)]
    its = [dict(kind="출금", date=20261110, amt=967, conf="프리랜서", memo=""),
           dict(kind="출금", date=20261110, amt=967, conf="프리랜서", memo=""),
           dict(kind="출금", date=20261110, amt=967, conf="프리랜서", memo=""),
           dict(kind="입금", date=20261111, amt=50, conf="카드매출", memo=""),
           dict(kind="출금", date=20261111, amt=50, conf="환불", memo="")]
    match(its, rows)
    got = [judge(i) for i in its]
    assert got == ["같음", "고침", "없음", "같음", "없음"], got   # 프리랜서=미지급금이 맞음, 외주용역비면 고침
    L = lambda trade="": [dict(cd_acctit="25300", nm_acctit="미지급금", nm_trade=trade)]
    its = [dict(kind="출금", st="고침", conf="추후 발행", memo="", cands=1, lines=L()),
           dict(kind="출금", st="고침", conf="추후 발행", memo="", cands=1, lines=L("다른상호")),
           dict(kind="출금", st="고침", conf="경조사비", memo="", cands=2, lines=L()),
           dict(kind="출금", st="고침", conf="전자세금계산서", memo="", cands=1, lines=L()),
           dict(kind="출금", st="고침", conf="", memo="대출 보증료로 추측", cands=1, lines=L())]
    todo, hold = plan_fix(its)
    assert [t[2] for t in todo] == ["13100", "83100"] and len(hold) == 3, (todo, hold)
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("files", nargs="*")
    ap.add_argument("--firm", default="에이블투앤티포")
    ap.add_argument("--fresh", action="store_true")
    ap.add_argument("--selftest", action="store_true")
    ap.add_argument("--apply", action="store_true", help="★쓰기: FIX 줄 계정 바꾸기 (사람이 '실제 수정' 한 뒤)")
    ap.add_argument("--max", type=int, help="--apply 때 처음 N줄만")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if a.apply:
        return apply(a)
    items = []
    for f in a.files:
        items += read_list(f, "입금" if "입금" in os.path.basename(f) else "출금")
    print(f"확인표 {len(items)}줄 (입금 {sum(i['kind']=='입금' for i in items)}, 출금 {sum(i['kind']=='출금' for i in items)})")
    out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", f"{a.firm}_통장확인")
    os.makedirs(out, exist_ok=True)
    js = os.path.join(out, f"일반전표_{TODAY:%Y%m%d}.json")
    if os.path.exists(js) and not a.fresh:
        rows = json.load(open(js, encoding="utf-8"))
    else:
        import wehago_research_salary_axtax as w
        from playwright.sync_api import sync_playwright
        w.FIRM = a.firm
        with sync_playwright() as p:
            c = p.chromium.connect_over_cdp(w.CDP).contexts[0]
            sa = w.open_slip(c)
            rows = w.show_period(sa, "0101", f"{TODAY:%m%d}")
        json.dump(rows, open(js, "w", encoding="utf-8"), ensure_ascii=False, default=str)
    print(f"위하고 일반전표 {len(rows)}줄")
    match(items, rows)
    for it in items:
        it["st"] = judge(it)
    cnt = collections.Counter(i["st"] for i in items)
    print("결과:", dict(cnt))
    for k in ("입금", "출금"):
        print(f"  {k}:", dict(collections.Counter(i["st"] for i in items if i["kind"] == k)))
    print("  고침 줄 지금 계정:", dict(collections.Counter(i.get("now") for i in items if i["st"] == "고침")))
    print("  같은 날·금액 후보 2개 이상:", sum(i["cands"] > 1 for i in items))
    todo, hold = plan_fix(items)
    print(f"고치기 미리보기: 바로 고칠 {len(todo)}줄 {dict(collections.Counter(t[2] for t in todo))}, 보류 {len(hold)}줄")
    for why, n in collections.Counter(w for _, w in hold).items():
        print(f"  보류 {n}줄 — {why}")
    for it, _ in hold:
        it["hold"] = _
    for it, _, code, _t in todo:
        it["fix"] = code

    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "대조"
    ws.append(["구분", "확인표 행", "날짜", "적요", "금액", "확인", "메모", "결과", "전표번호", "지금 계정", "제안 계정", "후보 수", "전표 줄(계정/거래처/적요/금액)", "고치기"])
    fill = {"고침": "FFF2CC", "확인필요": "FCE4D6", "없음": "D9D9D9"}
    for it in items:
        lines = " ; ".join(f"{l.get('nm_acctit')}/{l.get('nm_trade') or ''}/{l.get('nm_remark') or ''}/{amt(l)}" for l in it.get("lines", []))
        d = str(it["date"])
        ws.append([it["kind"], it["row"], f"{d[4:6]}-{d[6:]}", it["remark"], it["amt"], it["conf"], it["memo"], it["st"],
                   it.get("slip", ("", ""))[1], it.get("now", ""), it["want"], it["cands"], lines,
                   f"바꿈 → {it['fix']}" if it.get("fix") else f"보류: {it['hold']}" if it.get("hold") else ""])
        if it["st"] in fill:
            for cell in ws[ws.max_row]:
                cell.fill = PatternFill("solid", fgColor=fill[it["st"]])
        ws.cell(ws.max_row, 5).number_format = "#,##0"
    for col, wdt in zip("ABCDEFGHIJKLMN", (6, 8, 7, 28, 13, 14, 30, 9, 9, 18, 12, 7, 70, 36)):
        ws.column_dimensions[col].width = wdt
    ws.freeze_panes = "A2"
    path = os.path.join(os.path.expanduser("~"), "Desktop", f"{a.firm}_통장확인대조_{TODAY:%Y%m%d}.xlsx")
    wb.save(path)
    # 저장 뒤 재검사: 줄 수·금액 합·결과 수
    chk = list(openpyxl.load_workbook(path).active.iter_rows(min_row=2, values_only=True))
    assert len(chk) == len(items) and sum(r[4] for r in chk) == sum(i["amt"] for i in items), "저장본 줄 수·금액 합 다름"
    assert collections.Counter(r[7] for r in chk) == cnt, "저장본 결과 수 다름"
    print(f"저장·재검사 통과: {path}")


def apply(a):
    """★쓰기: 일반전표를 새로 띄우고 다시 맞춘 뒤 FIX 줄의 계정만 바꿈(deposit_fix.apply_on: 줄이 딱 하나일 때만, 재조회 대조)."""
    import wehago_research_salary_axtax as w
    from playwright.sync_api import sync_playwright
    sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "채권채무코드"))
    import deposit_fix as F
    w.FIRM = a.firm   # deposit_fix 가 import 때 다른 회사로 바꿔 둠 — 다시 넣음
    items = [it for f in a.files for it in read_list(f, "입금" if "입금" in os.path.basename(f) else "출금")]
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(w.CDP).contexts[0]
        sa = w.open_slip(c)
        G = w.show_period(sa, "0101", f"{TODAY:%m%d}")
        match(items, G)
        for it in items:
            it["st"] = judge(it)
        todo = plan_fix(items)[0][:a.max]
        print(f"고칠 {len(todo)}줄 (일반전표 {len(G)}줄 새로 읽음)")
        if todo:
            G = F.apply_on(sa, G, [(l, "cd_acctit", "25300", typed, lambda g, code=code: g.get("cd_acctit") == code)
                                   for _, l, code, typed in todo])
    print("끝 — 대조는 --fresh 로 다시 돌려 확인")


if __name__ == "__main__":
    main()
