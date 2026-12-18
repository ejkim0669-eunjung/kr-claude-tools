# -*- coding: utf-8 -*-
"""아이러브안과의원 자동전표처리 신용카드(엑셀 업로드) 매입 — 사용자 엑셀 '항목'·'비고'대로 차변계정·거래처 고치기 (2026-12-16, 일회용).
개인사용: 비고 원장님 → 계정 '원장님'+거래처 '원장님', 이사님 → '이사님'+'이사님'. 나머지 → 항목 계정(MAP).
줄 맞추기 = 일자+합계(같은 값 여러 줄이면 엑셀 목표가 모두 같을 때만). 안 보낸 줄(1·5)만. 품명은 이미 거래처명(손대지 않음).
python -I ilove_card_fix.py "엑셀" [--apply] [--max N]   (인자만 = 미리보기, 열린 SAAC0105 탭 사용, 전송 안 함)
"""
import argparse, collections, importlib.util, json, os, re, sys, time
import openpyxl
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
s = importlib.util.spec_from_file_location("au", r"C:\hometax-axtax\wehago_autoslip_send_axtax.py")
au = importlib.util.module_from_spec(s); s.loader.exec_module(au)

# 항목(공백 정리) → 계정 코드 또는 이름. 없는 항목 = 확인필요(손대지 않음)
MAP = {"소모품비": "83000", "소포품비": "83000", "복리후생비": "81100", "복리후생비(식대)": "81100",
       "교통비": "81200", "체력단련비": "81100",  # 체력단련비=복리후생비(사용자 2026-12-16)
 "지급수수료": "83100", "지급 수수료": "83100", "자급수수료": "83100", "잡비2": "84800", "": "83000",  # BC 잡비2=잡비, 항목 빈칸(9/17·9/22)=소모품비(사용자 2026-12-16)
       "통신비": "81400", "사무용품비": "82900",
       "사무용품 및 비품구매": "82900", "도서인쇄비": "82600", "차량유지비": "82200", "자동차유지비": "82200",
       "의료소모품비": "85200", "의료소모품": "85200", "수선비": "82000", "수리비": "82000", "접대비": "81300",
       "잡비": "84800", "기부금": "93300"}  # 잡비는 536·640·737·848 넷 → 판관비 848, 기부금 이름=93300 하나(2026-12-16 코드도움 확인)
WHO = ("원장님", "이사님")
GRID = "GRID_TOP"
ROWS = """()=>{const g=Grids.getActiveGrid(); const r=[]; for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);
  r.push({key:v.da_sbook+'-'+v.sq_sbook, da:String(v.da_sbook), st:String(v.ty_jungstat), tot:Number(v.mn_total)||0,
   cha:String(v.nm_acctit_cha||''), chacd:String(v.cd_acctit_cha||''), tr:String(v.cd_trade||''), nm:String(v.nm_trade||'').trim(),
   remark:String(v.nm_remark||'').trim()})} return r}"""


def want_of(item, note):
    it = re.sub(r"\s+", " ", str(item or "")).strip()
    nt = str(note or "").strip()
    if it.startswith("개인사용"):
        who = [w for w in WHO if nt.startswith(w)]
        return (who[0], who[0]) if len(who) == 1 else ("원장님", "원장님")  # 비고가 사람이 아닌 개인사용(4줄) = 원장님(사용자 2026-12-16)
    if it == "장비구입비" or re.search("렌즈|랜즈|호야", it):  # 장비구입비·렌즈 = 의료소모품비(사용자 2026-12-16)
        return ("85200", None)
    if it == "반품" or it.startswith("수리비"):  # 반품·수리비 = 소모품비(사용자 2026-12-16, 앞서 MAP 의 수리비=수선비보다 먼저)
        return ("83000", None)
    return (MAP[it], None) if it in MAP else (None, f"확인필요: 항목 '{it}'")


def plan(rows, xl):
    """→ [(엑셀행, 화면줄|None, 계정목표|None, 거래처목표|None, 메모)]"""
    gk = collections.defaultdict(list)
    for r in rows:
        gk[(r["da"], r["tot"])].append(r)
    xk = collections.defaultdict(list)
    for n, d, tot, item, note in xl:
        xk[(d, tot)].append((n, item, note))
    out = []
    for k, xs in xk.items():
        gs = sorted(gk.get(k, []), key=lambda r: r["key"])
        ws = [want_of(i, nt) for _, i, nt in xs]
        if not gs:
            out += [(n, None, None, None, "화면에 없음") for n, _, _ in xs]; continue
        if len(gs) != len(xs) or len(set(ws)) != 1:
            out += [(n, None, None, None, f"확인필요: 같은 일자·합계 화면 {len(gs)}줄/엑셀 {len(xs)}줄") for n, _, _ in xs]; continue
        for (n, _, _), r, (acc, x) in zip(xs, gs, ws):
            if acc is None:
                out.append((n, r, None, None, x)); continue
            if r["st"] not in ("1", "5"):
                out.append((n, r, None, None, "전송됨(안 고침)")); continue
            tr = x  # 개인사용이면 거래처 이름, 아니면 None
            out.append((n, r, acc, tr, ""))
    return out


EXTRA = {"20260706-4181": ("83100", "구글")}  # 같은 날·같은 금액 2줄 중 구글 = 지급수수료(사용자 2026-12-16 '넣어줘')


def make_todo(pl, rows):
    """→ [(key, col, 값, 엑셀행)] 아직 엑셀대로 아닌 칸."""
    todo = []
    for n, r, acc, tr, m in pl:
        if r is None or acc is None:
            continue
        if not same_acc(r, acc):
            todo.append((r["key"], "nm_acctit_cha", acc, n))
        if tr and r["nm"] != tr:
            todo.append((r["key"], "cd_trade", tr, n))
    for r in rows:
        if r["key"] in EXTRA and EXTRA[r["key"]][1] in r["nm"] and not same_acc(r, EXTRA[r["key"]][0]):
            todo.append((r["key"], "nm_acctit_cha", EXTRA[r["key"]][0], 0))
    return todo


def close_done(sc):
    """일괄변경 완료 안내 창('…건 데이터가 일괄변경 되었습니다')이 떠 있으면 '확인'."""
    for _ in range(10):
        d = sc.locator("div:visible", has_text="일괄변경 되었습니다").filter(
            has=sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$"))).last
        if d.count():
            d.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).last.click(); sc.wait_for_timeout(1500)
            return True
        if not sc.locator(".WSC_LUXFCircularProgress:visible").count():
            return False
        sc.wait_for_timeout(1000)
    return False


def bulk(sc, todo, rows):
    """같은 칸·같은 값 10줄 이상 = 화면 '일괄변경'(au.bulk_set). 값은 코드로(이름이면 화면에 쓰인 코드)."""
    acc = {}
    for r in rows:
        if r["chacd"] not in ("", "None"):
            acc.setdefault(re.sub(r"^\(.\)", "", r["cha"]), r["chacd"])
    trd = {r["nm"]: r["tr"] for r in rows if r["tr"] not in ("", "None")}
    groups = collections.defaultdict(list)
    tried = set()
    for k, col, val, n in todo:
        c = val if re.fullmatch(r"\d{5}", val) else (acc if col == "nm_acctit_cha" else trd).get(val)
        if c:
            groups[(col, c)].append(k)
    for (col, c), keys in sorted(groups.items(), key=lambda g: -len(g[1])):
        if len(keys) < 10:
            continue
        tried |= set(keys)
        close_done(sc)
        try:
            left = au.bulk_set(sc, col, c, keys)
            print(f"  [일괄] {col} {c}: {len(keys)}줄, 안 맞는 줄 {left}", flush=True)
        except Exception as ex:  # 완료 창이 늦게 떠 그리드 클릭이 막힘(2026-12-16) 등 — 창 닫고 다음 묶음, 끝에 다시 읽어 대조
            print(f"  [일괄 중 멈춤] {col} {c}: {len(keys)}줄 — {str(ex).splitlines()[0][:100]}", flush=True)
            close_done(sc)
            sc.evaluate("()=>{const g=Grids.getActiveGrid(); g&&g.checkAll(false)}")
    return tried


def same_acc(r, acc):
    return r["chacd"] == acc or re.sub(r"^\(.\)", "", r["cha"]) == acc


def selftest():
    rows = [dict(key="a", da="20260101", st="1", tot=10, cha="(판)소모품비", chacd="83000", tr="", nm="x", remark="x"),
            dict(key="b", da="20260102", st="5", tot=20, cha="미추천", chacd="", tr="", nm="y", remark="y"),
            dict(key="c", da="20260103", st="1", tot=30, cha="", chacd="", tr="", nm="z", remark="z"),
            dict(key="d", da="20260103", st="1", tot=30, cha="", chacd="", tr="", nm="z", remark="z")]
    xl = [(2, "20260101", 10, "소모품비 ", ""), (3, "20260102", 20, "개인사용", "원장님 (지리산)"),
          (4, "20260103", 30, "잡비", ""), (5, "20260103", 30, "교통비", ""), (6, "20260109", 1, "잡비", ""),
          ]
    got = {n: (acc, tr, m) for n, r, acc, tr, m in plan(rows, xl)}
    assert got[2] == ("83000", None, ""), got
    assert got[3] == ("원장님", "원장님", ""), got
    assert got[4][2].startswith("확인필요: 같은") and got[5][2].startswith("확인필요: 같은"), got
    assert got[6][2] == "화면에 없음", got
    assert want_of("개인사용", "박태기나무") == ("원장님", "원장님") and want_of("개인사용", "이사님")[0] == "이사님"
    assert want_of("그외렌즈", "")[0] == "85200" and want_of("반품", "")[0] == "83000" and want_of("수리비(장비,기구,AS비용)", "")[0] == "83000"
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx", nargs="?")
    ap.add_argument("--bc", action="store_true", help="BC(기업)카드 엑셀 칸: 승인일시 D·승인금액 H·항목 W·비고 X")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--max", type=int, default=0)
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    t0 = time.time()
    ws = openpyxl.load_workbook(a.xlsx, data_only=True).worksheets[0]
    c = (3, 7, 22, 23) if a.bc else (1, 6, 11, 12)  # (일시, 금액, 항목, 비고) 칸 번호 — 신한 / BC(2026-12-16)
    xl = [(n, re.sub(r"\D", "", str(r[c[0]]))[:8], int(r[c[1]] or 0), r[c[2]], r[c[3]])
          for n, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 2) if r[c[0]]]
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(au.CDP).contexts[0]
        sc = [x for x in ctx.pages if "SAAC0105" in x.url]
        if len(sc) != 1 or "아이러브안과의원" not in sc[0].evaluate("()=>document.body.innerText.slice(0,400)"):
            sys.exit("아이러브안과의원 신용카드(SAAC0105) 탭이 하나가 아님 — 멈춤")
        sc = sc[0]
        sc.locator(f"#{GRID}").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
        rows = sc.evaluate(ROWS)
        pl = plan(rows, xl)
        todo = make_todo(pl, rows)
        todo.sort(key=lambda t: t[2] not in WHO)  # 원장님·이사님 줄 먼저(--max 시험용), 같은 줄 계정·거래처는 붙어 있음
        if a.max:
            todo = todo[:a.max]
        tally = collections.Counter(m.split(":")[0] or "대상" for *_, m in pl)
        print(f"[화면] {len(rows)}줄 / [엑셀] {len(xl)}줄 → " + " / ".join(f"{k} {v}" for k, v in tally.most_common()))
        print("[확인필요 종류] " + str(collections.Counter(m for *_, m in pl if m.startswith("확인필요")).most_common()))
        print(f"[고칠 칸] 계정 {sum(c == 'nm_acctit_cha' for _, c, _, _ in todo)} / 거래처 {sum(c == 'cd_trade' for _, c, _, _ in todo)}")
        res = {}
        if a.apply:
            before = {r["key"]: r for r in rows}
            bulked = set()
            if not a.max:
                bulked = bulk(sc, todo, rows)
                sc.locator(f"#{GRID}").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
                todo = make_todo(plan(sc.evaluate(ROWS), xl), sc.evaluate(ROWS))
                print(f"[일괄 뒤 한 칸씩] {len(todo)}칸", flush=True)
            fails = 0
            for i, (k, col, val, n) in enumerate(todo, 1):
                for attempt in range(3):  # 거래처가 가끔(50칸에 3번) 안 들어감 → 같은 칸 다시(2026-12-16)
                    good, after = False, {'cha': '', 'nm': ''}
                    try:
                        if col == "cd_trade":  # bank_cell(Ctrl+A·Delete 먼저)로는 거래처가 안 들어감 — probe_trade 처럼 빈 칸에 바로 넣고 Enter(2026-12-16)
                            ok = au.click_cell(sc, k, col, GRID)
                            if ok:
                                sc.evaluate("()=>Grids.getActiveGrid().showEditor()"); sc.wait_for_timeout(500)
                                sc.keyboard.insert_text(val); sc.wait_for_timeout(500)
                                typed = sc.evaluate("()=>{const e=document.activeElement;return e&&e.tagName==='INPUT'?e.value:''}")
                                if typed != val:  # 입력칸이 아직 안 열렸으면 글자가 안 들어감 → Enter 하지 않음
                                    sc.evaluate("()=>{const g=Grids.getActiveGrid(); g.cancel&&g.cancel()}"); ok = False
                                else:
                                    sc.keyboard.press("Enter"); sc.wait_for_timeout(2000)
                                if sc.locator("button:visible", has_text=re.compile(r"^\s*취소\(esc\)\s*$")).count():
                                    au.click_dialog(sc, r"^\s*취소\(esc\)\s*$"); ok = False
                                    sc.locator(f"#{GRID}").click(position={"x": 400, "y": 60}); sc.wait_for_timeout(400)
                        else:
                            ok = au.bank_cell(sc, k, col, val, grid=GRID)
                        for _ in range(8):  # 거래처 코드는 Enter 뒤 늦게 채워짐(2026-12-16 첫 시험: 바로 읽어 '못 넣음', 뒤에 보니 들어가 있음)
                            after = dict(zip(("cha", "chacd", "nm", "tr"), sc.evaluate(
                                """k=>{const g=Grids.getActiveGrid();for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i);
                                  if(v.da_sbook+'-'+v.sq_sbook===k) return [String(v.nm_acctit_cha||''),String(v.cd_acctit_cha||''),String(v.nm_trade||'').trim(),String(v.cd_trade||'')]}return ['','','','']}""", k)))
                            good = (re.sub(r"^\(.\)", "", after["cha"]) == val or after["chacd"] == val) if col == "nm_acctit_cha" else after["nm"] == val
                            if good:
                                break
                            sc.wait_for_timeout(500)
                    except au.Fail as ex:  # 누른 칸이 대상 줄이 아님 등 — 쓰지 않고 다시(2026-12-16 250칸째)
                        ok = None
                        print(f'  (다시) {n}행 {ex}', flush=True); sc.wait_for_timeout(1500)
                        sc.locator(f'#{GRID}').click(position={'x': 300, 'y': 50}); sc.wait_for_timeout(400)
                    if good:
                        break
                res[(k, col)] = "완료" if good else f"못 고침(창{'O' if ok is False else 'X'})"
                if not good:
                    print(f"  ★ 엑셀 {n}행 {col} '{val}' 못 넣음 → 지금 {after['cha'] if col != 'cd_trade' else after['nm']}", flush=True)
                    fails += 1
                    if fails >= 3:
                        print("  연속 3칸 못 고침 — 멈춤", flush=True); break
                else:
                    fails = 0
                if i % 25 == 0:
                    print(f"    {i}/{len(todo)} ({time.time() - t0:.0f}초)", flush=True)
            sc.locator(f"#{GRID}").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
            now = {r["key"]: r for r in sc.evaluate(ROWS)}
            ks = {k for k, _ in res} | bulked
            moved = [k for k, r in before.items() if k not in ks and (now[k]["chacd"], now[k]["nm"]) != (r["chacd"], r["nm"])]
            rem = [k for k, r in before.items() if now[k]["remark"] != r["remark"]]
            print(f"[재확인] 고친 칸 {sum(v == '완료' for v in res.values())}/{len(res)}, 손 안 댄 줄 바뀜 {len(moved)}, 품명 바뀐 줄 {len(rem)}")
            rows = list(now.values())
            pl2 = plan(rows, xl)
            left = sum(1 for n, r, acc, tr, m in pl2 if r and acc and (not same_acc(r, acc) or (tr and r["nm"] != tr)))
            print(f"[재대조] 엑셀대로 아닌 대상 줄 {left}")
    wb = openpyxl.Workbook(); w = wb.active; w.title = "카드계정고치기"
    w.append(["엑셀 행", "일자", "거래처(화면)", "지금 계정", "바꿀 계정", "바꿀 거래처", "결과", "실행"])
    for n, r, acc, tr, m in pl:
        st = "; ".join(f"{c}:{v}" for (k, c), v in res.items() if r and k == r["key"])
        w.append([n, r["da"] if r else "", r["nm"] if r else "", r["cha"] if r else "", acc or "", tr or "",
                  m or ("같음" if r and same_acc(r, acc) and not (tr and r["nm"] != tr) else "고침"), st])
    dst = os.path.join(os.path.expanduser("~"), "Desktop", f"아이러브안과_{'BC' if a.bc else ''}카드계정고치기_{time.strftime('%Y%m%d_%H%M')}.xlsx")
    wb.save(dst)
    print(f"[저장] {dst} ({sum(1 for _ in openpyxl.load_workbook(dst, read_only=True).active.iter_rows(min_row=2))}줄)")
    print(f"[시간] {time.time() - t0:.0f}초")


if __name__ == "__main__":
    main()
