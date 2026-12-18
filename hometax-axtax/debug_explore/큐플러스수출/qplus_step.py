"""큐플러스 수출 한 줄 단계 입력. 인자: 줄번호(0~2) 단계(A=분개 앞까지 / B=분개 3 치기 / S=찍기만)
SmartA 탭은 닫지 않는다(단계 사이 유지)."""
import json, os, sys
sys.path.insert(0, r"C:\hometax-axtax")
import ilove_slip_axtax as L
from axtax_common import wehago_main, SEARCH_PH
from playwright.sync_api import sync_playwright

S = os.path.dirname(os.path.abspath(__file__))
idx, stage = int(sys.argv[1]), sys.argv[2]
ln = json.load(open(os.path.join(S, "qplus_export_plan.json"), encoding="utf-8"))[idx]
y, m, d = (int(x) for x in ln["date"].split("-"))
G = L.G


def find_tab(ctx):
    for x in ctx.pages:
        if "smarta" in x.url and "큐플러스매니지먼트" in x.title():
            return x
    main = wehago_main(ctx)
    box = main.get_by_placeholder(SEARCH_PH); box.fill("5398802479"); box.press("Enter"); main.wait_for_timeout(3000)
    btn = main.locator("button.btn_quick:visible", has_text="회계")
    if btn.count() != 1:
        raise SystemExit(f"회계 버튼 {btn.count()}개 — 멈춤")
    with ctx.expect_page(timeout=20000) as np:
        btn.click()
    sa = np.value; sa.wait_for_load_state("domcontentloaded"); sa.wait_for_timeout(6000)
    if L.is_login(sa):
        raise SystemExit("로그인 화면 — 멈춤")
    return sa


def to_menu(sa):
    if L.MENU in sa.url:
        return
    promo = sa.locator("button[class*=commonDialog][class*=__close]:visible")
    if promo.count():
        promo.first.click(); sa.wait_for_timeout(800)
    link = sa.locator(f"a#{L.MENU}")
    for i in range(1, 10):
        if link.filter(visible=True).count():
            break
        mb = sa.locator(f"a#menu_{i}")
        if mb.count():
            mb.first.click(); sa.wait_for_timeout(1200)
    link.filter(visible=True).first.click(); sa.wait_for_timeout(5000)
    L.cancel_cfg(sa)
    if L.MENU not in sa.url:
        raise SystemExit("매입매출전표입력 화면으로 못 옮김 — 멈춤")


def good_cell(sa, s):
    """글자 칸(쉼표 그대로 비교). L.text_cell 은 쉼표를 빼고 비교해 '$100,000' 에서 틀린다."""
    sa.keyboard.press("x"); sa.wait_for_timeout(250)
    sa.evaluate("()=>document.activeElement.select()"); sa.keyboard.press("Backspace")
    sa.keyboard.insert_text(s); sa.wait_for_timeout(250)
    if sa.evaluate("()=>document.activeElement.value") != s:
        raise SystemExit("품명 값 확인 실패 — 멈춤")
    sa.keyboard.press("Enter"); sa.wait_for_timeout(700)


def cur(sa):
    return sa.evaluate(f"()=>{{try{{return {G}.getCurrent().column}}catch(e){{return 'ERR '+e}}}}")


def dialogs(sa):
    return sa.evaluate("""()=>[...document.querySelectorAll('div')].filter(e=>{const s=getComputedStyle(e);
      return (s.position=='fixed'||s.position=='absolute') && +s.zIndex>100 && e.offsetWidth>200 && e.offsetHeight>80 && e.innerText.trim()})
      .map(e=>e.innerText.trim().replace(/\\s+/g,' ').slice(0,120)).slice(0,5)""")


def shot(sa, name):
    sa.screenshot(path=os.path.join(S, name)); print("찍음", name)


def row_vals(sa, n):
    return sa.evaluate(f"()=>{{const d={G}.getDataProvider();return ['mon','day','ty_mth2','nm_good','qt_qty','mn_mnam','mn_vat','cd_trade','nm_trade','ty_bungae']"
                       f".map(k=>[k, d.getFieldIndex(k)<0?'(없음)':d.getValue({n},k)])}}")


def mask(vals, krw):
    return [(k, "<공급가액 일치>" if v == krw else (f"<{len(str(v))}자리>" if k in ("mn_mnam",) and v else v)) for k, v in vals]


with sync_playwright() as p:
    ctx = p.chromium.connect_over_cdp(L.CDP).contexts[0]
    sa = find_tab(ctx); sa.bring_to_front(); to_menu(sa)
    if stage == "S":
        print("칸", cur(sa), "| 창", dialogs(sa)); shot(sa, f"s_{idx}.png"); sys.exit()
    if stage == "A":
        rows, _ = L.query(sa, m)
        same = [r for r in rows if str(r["da_date"]) == ln["date"].replace("-", "") and str(r["ty_mth2"]) == "16"]
        if same:
            raise SystemExit(f"그날 수출 줄이 이미 {len(same)}개 — 멈춤(중복)")
        n = sa.evaluate(f"()=>{G}.getDataProvider().getRowCount()") - 1
        if sa.evaluate(f"()=>{G}.getDataProvider().getValue({n},'nm_good')"):
            raise SystemExit("맨 아래가 빈 줄이 아님 — 멈춤")
        sa.evaluate(f"()=>{G}.setCurrent({{dataRow:{n},column:'mon'}})"); sa.wait_for_timeout(400)
        L.text_cell(sa, str(m)); print("월 뒤", cur(sa))
        L.text_cell(sa, str(d)); print("일 뒤", cur(sa))
        sa.keyboard.type("16", delay=150); sa.wait_for_timeout(1200)
        print("유형 뒤", cur(sa), "| 창", dialogs(sa))
        if str(sa.evaluate(f"()=>{G}.getDataProvider().getValue({n},'ty_mth2')")) != "16":
            shot(sa, f"a_{idx}_type.png"); raise SystemExit("유형이 16 이 아님 — 멈춤")
        if cur(sa) != "nm_good":
            shot(sa, f"a_{idx}_type.png"); raise SystemExit("품명 칸이 아님 — 멈춤")
        good_cell(sa, ln["good"])
    if stage in ("A", "A2"):
        n = sa.evaluate(f"()=>{G}.getDataProvider().getRowCount()") - 1
        if stage == "A2":   # 품명 편집칸이 열린 채 멈춘 경우: 값이 정확히 같을 때만 확정
            if cur(sa) != "nm_good" or sa.evaluate("()=>document.activeElement.value") != ln["good"]:
                raise SystemExit("품명 편집칸 상태가 다름 — 멈춤")
            sa.keyboard.press("Enter"); sa.wait_for_timeout(700)
        print("품명 뒤", cur(sa))
        if cur(sa) == "qt_qty":
            L.text_cell(sa, str(ln["qty"])); print("수량 뒤", cur(sa))
        for _ in range(3):
            if cur(sa) == "mn_mnam":
                break
            sa.keyboard.press("Enter"); sa.wait_for_timeout(500)
        if cur(sa) != "mn_mnam":
            shot(sa, f"a_{idx}_amt.png"); raise SystemExit(f"공급가액 칸이 아님({cur(sa)}) — 멈춤")
        L.text_cell(sa, str(ln["krw"])); print("공급가액 뒤", cur(sa))
        for _ in range(3):
            if cur(sa) == "cd_trade":
                break
            sa.keyboard.press("Enter"); sa.wait_for_timeout(500)
        if cur(sa) != "cd_trade":
            shot(sa, f"a_{idx}_tr.png"); raise SystemExit(f"거래처 칸이 아님({cur(sa)}) — 멈춤")
        L.text_cell(sa, ln["trade"].lstrip("0")); sa.wait_for_timeout(800)
        print("거래처 뒤", cur(sa), "| 창", dialogs(sa))
        if cur(sa) == "cd_elckind":
            sa.keyboard.press("Enter"); sa.wait_for_timeout(600)
        print("값", mask(row_vals(sa, n), ln["krw"]))
        print("지금 칸", cur(sa)); shot(sa, f"a_{idx}.png")
    if stage == "V":   # 다시 조회 → 서버 값으로 대조
        rows, _ = L.query(sa, m)
        hit = [r for r in rows if str(r["da_date"]) == ln["date"].replace("-", "") and str(r["ty_mth2"]) == "16"]
        if len(hit) != 1:
            raise SystemExit(f"그날 수출 줄 {len(hit)}개 — 확인 필요")
        h = hit[0]; sq = h["sq_acttax1"]; i = L.row_index(sa, sq)
        with sa.expect_response(lambda x: f"/smarta/sabk0103/{sq}/" in x.url, timeout=15000) as rr:
            sa.evaluate(f"()=>{G}.setCurrent({{dataRow:{i},column:'nm_trade'}})")
        b = json.loads(rr.value.body()); bl = b["resultData"] if isinstance(b, dict) else b
        k = ln["krw"]
        chk = {"품명": h["nm_good"] == ln["good"], "공급가액": h["mn_mnam"] == k, "부가세0": not h["mn_vat"],
               "합계": h["mn_sum"] == k, "거래처": h["cd_trade"] == ln["trade"], "분개3": str(h["ty_bungae"]) == "3",
               "수량": float(h.get("qt_qty") or 0) == ln["qty"],
               "분개2줄": sorted((x["nm_gubn"], x["cd_acctit"]) for x in bl) == [("대변", ln["cr"][0]), ("차변", ln["dr"][0])],
               "대변금액": all(round(float(x["mn_bungae2"] or 0)) == k for x in bl if x["nm_gubn"] == "대변"),
               "차변금액": all(round(float(x["mn_bungae1"] or 0)) == k for x in bl if x["nm_gubn"] == "차변"),
               "분개거래처": all((x["cd_trade"] or "") == ln["trade"] for x in bl)}
        print(ln["date"], "통과" if all(chk.values()) else "✗ 다름", {a: v for a, v in chk.items() if not v})
    if stage in ("C", "D"):
        if stage != "D":   # D 는 C 에서 열어 둔 칸에 이어 친다(누르면 다른 줄로 감)
            bb = sa.locator("#gridTop canvas").first.bounding_box()
            sa.mouse.click(bb["x"] + 120, bb["y"] + 40); sa.wait_for_timeout(700)   # 아래 분개 그리드 첫 줄
        F = ["ty_gubn", "cd_acctit", "nm_acctit", "mn_bungae1", "mn_bungae2", "cd_trade", "nm_remark"]
        rows = lambda: sa.evaluate(f"()=>{{const d={G}.getDataProvider();if(d.getFieldIndex('cd_acctit')<0) return null;"
                                   f"return [...Array(d.getRowCount()).keys()].map(i=>{json.dumps(F)}.map(k=>d.getValue(i,k)))}}")
        show = lambda: [[("<금액 일치>" if v == ln["krw"] else v) for v in r] for r in (rows() or [])]
        if rows() is None:
            raise SystemExit("아래 분개 그리드를 못 잡음 — 멈춤")
        print("분개 줄", show())
        if stage == "C":
            r = rows()
            if len(r) != 2 or str(r[0][0]) != "4" or r[0][1] != ln["cr"][0] or r[1][1]:
                raise SystemExit("분개 모양이 예상(대변 1줄+빈 줄)과 다름 — 멈춤")
            sa.evaluate(f"()=>{G}.setCurrent({{dataRow:1,column:'ty_gubn'}})"); sa.wait_for_timeout(400)
            sa.keyboard.type("3", delay=100); sa.wait_for_timeout(1500)
            print("구분 3 뒤 칸", cur(sa), "| 창", dialogs(sa)); print("분개 줄", show()); shot(sa, f"c_{idx}.png")
        if stage == "D":   # 차변 줄 계정 칸에 미수금 코드
            r = rows()
            if cur(sa) != "cd_acctit" or len(r) != 2 or str(r[1][0]) != "3" or r[1][1]:
                raise SystemExit(f"차변 계정 칸이 아님({cur(sa)}) — 멈춤")
            if sa.evaluate(f"()=>{G}.getCurrent().dataRow") != 1:
                raise SystemExit("둘째 줄이 아님 — 멈춤")
            sa.keyboard.press("x"); sa.wait_for_timeout(250)
            sa.evaluate("()=>document.activeElement.select()"); sa.keyboard.press("Backspace")
            sa.keyboard.insert_text(ln["dr"][0][:3]); sa.wait_for_timeout(500)
            print("입력칸 값", sa.evaluate("()=>document.activeElement.value"))
            sa.keyboard.press("Enter"); sa.wait_for_timeout(1500)
            print("계정 뒤 칸", cur(sa), "| 창", dialogs(sa)); print("분개 줄", show()); shot(sa, f"d_{idx}.png")
    if stage == "B":
        if cur(sa) != "ty_bungae":
            raise SystemExit(f"분개 칸이 아님({cur(sa)}) — 멈춤")
        sa.keyboard.type("3", delay=60); sa.wait_for_timeout(2500)
        print("분개 뒤", cur(sa), "| 창", dialogs(sa)); shot(sa, f"b_{idx}.png")
