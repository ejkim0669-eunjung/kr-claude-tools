"""표준재무제표증명(재무제표증명원) 발급 — 홈택스 세무대리인 신청 → 처리결과 '출력' → PDF.

사용:  python -I hometax_fs_cert_axtax.py --firm 피티솔루션 --ym 202512            (미리보기: 칸만 채우고 멈춤)
       python -I hometax_fs_cert_axtax.py --firm 피티솔루션 --ym 202512 --apply    (신청·발급·PDF 저장)
기본값: 사용용도 관공서제출용 · 제출처 관공서 (사용자 지시 2026-12-14) · 수임여부 항상 '예' · 한글 · 인터넷발급(프린터출력) 1매.
사업자번호는 「김은정 부가세신고 거래처.xlsx」에서 상호로 찾는다(정확히 하나가 아니면 멈춤). --bizno 로 직접 줄 수도 있다.
★발급은 1매만 된다(발급수량 0/1). 출력 '예'를 누르면 그 1매를 쓴다. 프린터 창은 막고 뷰어 SVG 를 PDF 로 저장한다.
화면지도 섹션 51.
"""
import argparse, base64, os, re, sys, time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))   # -I 는 스크립트 폴더를 안 넣음
import openpyxl
from playwright.sync_api import sync_playwright
from axtax_common import CDP, DESKTOP, Fail, Laps, ensure_chrome

LIST_XLSX = r"C:\Users\admin\Desktop\2. 거래처 인수인계\김은정 부가세신고 거래처.xlsx"
HOME = "https://hometax.go.kr/websquare/websquare.html?w2xPath=/ui/pp/index_pp.xml&menuCd=index3"
OPEN_LINK = "#mf_txppWframe_gen_recommend_16_qMenuDivContentA"   # 첫 화면 '표준재무제표증명 바로가기'(메뉴 4315011800)
P = "#mf_txppWframe_pfm_UTECAAA0Z001_"
W = "#mf_txppWframe_"
STUB = "window.print=function(){window.__printCalled=(window.__printCalled||0)+1}"
POP = ".w2window:visible, .w2popup_window:visible"
GRAB_SVG = """async()=>{const s=document.querySelector('svg').cloneNode(true);
 for(const im of s.querySelectorAll('image')){const h=im.getAttribute('href')||im.getAttribute('xlink:href');
  if(h&&!h.startsWith('data:')){const b=await (await fetch(h)).blob();
   const d=await new Promise(r=>{const f=new FileReader();f.onload=()=>r(f.result);f.readAsDataURL(b)});
   im.setAttribute('href',d);im.setAttributeNS('http://www.w3.org/1999/xlink','xlink:href',d);}}
 return s.outerHTML}"""


def find_bizno(firm):
    nums = set()
    for ws in openpyxl.load_workbook(LIST_XLSX, read_only=True, data_only=True).worksheets:
        for r in ws.iter_rows(values_only=True):
            cells = [str(c) for c in r if c is not None]
            if any(firm in c for c in cells):
                nums |= {re.sub(r"\D", "", c) for c in cells if re.fullmatch(r"\d{3}-?\d{2}-?\d{5}", c.strip())}
    if len(nums) != 1:
        raise Fail(f"명단에서 '{firm}' 사업자번호 후보가 {len(nums)}개 — --bizno 로 직접 주세요.")
    return nums.pop()


def popup(pg, need, timeout=15):
    """보이는 레이어 팝업 중 need 글자가 든 것 하나. 없으면 Fail."""
    for _ in range(timeout * 2):
        w = pg.locator(POP)
        for i in range(w.count()):
            if need in w.nth(i).inner_text():
                return w.nth(i)
        time.sleep(0.5)
    raise Fail(f"'{need}' 창이 안 뜸")


def click_btn(box, value):
    box.locator(f"input[type=button][value='{value}']").click()
    time.sleep(2)


def sel_text(pg, sel):
    return pg.locator(sel).evaluate("e=>e.options[e.selectedIndex].text")


def save_pdf(ctx, viewer, out):
    val = lambda t: viewer.locator(f"[title='{t}']").first.evaluate("e=>(e.value||e.textContent).trim()")
    for _ in range(30):
        if viewer.locator("svg").count():
            break
        time.sleep(1)
    total = int(val("전체 페이지").strip(" /"))
    if val("현재 페이지") != "1":
        viewer.locator("[title='첫 페이지로 이동']").first.click(); time.sleep(3)
    pages = []
    for n in range(1, total + 1):
        if val("현재 페이지") != str(n):
            raise Fail("뷰어 쪽 번호 어긋남")
        svg = viewer.evaluate(GRAB_SVG)
        if svg in pages:
            raise Fail("같은 쪽이 반복됨")
        pages.append(svg)
        if n < total:
            viewer.locator("[title='다음 페이지로 이동']").first.click(); time.sleep(3)
    html = ("<html><head><meta charset='utf-8'><style>@page{size:210mm 297mm;margin:0}body{margin:0}"
            ".pg{width:210mm;height:297mm;overflow:hidden;page-break-after:always}.pg svg{width:210mm;height:297mm}</style></head><body>"
            + "".join(f"<div class='pg'>{s}</div>" for s in pages) + "</body></html>")
    t = ctx.new_page(); t.set_content(html); time.sleep(3)
    data = ctx.new_cdp_session(t).send("Page.printToPDF", {"printBackground": True, "preferCSSPageSize": True})["data"]
    t.close()
    open(out, "wb").write(base64.b64decode(data))
    got = len(re.findall(rb"/Type\s*/Page[^s]", open(out, "rb").read()))
    if got != total:
        raise Fail(f"PDF 쪽수 {got} ≠ 뷰어 {total}")
    return total


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--firm", required=True)
    ap.add_argument("--ym", required=True, help="사업년도종료연월 YYYYMM (예: 202512)")
    ap.add_argument("--bizno")
    ap.add_argument("--usage", default="관공서제출용")
    ap.add_argument("--to", default="관공서")
    ap.add_argument("--apply", action="store_true")
    a = ap.parse_args()
    if not re.fullmatch(r"20\d{2}(0[1-9]|1[0-2])", a.ym):
        raise Fail("--ym 은 YYYYMM")
    bz = re.sub(r"\D", "", a.bizno) if a.bizno else find_bizno(a.firm)
    out = os.path.join(DESKTOP, f"{a.firm}_표준재무제표증명_{a.ym}.pdf")
    if a.apply and os.path.exists(out):
        raise Fail(f"이미 있음: {out}")
    t = Laps()
    ensure_chrome()
    with sync_playwright() as p:
        b = p.chromium.connect_over_cdp(CDP); ctx = b.contexts[0]
        pages = [x for x in ctx.pages if "hometax.go.kr" in x.url and "sesw" not in x.url]
        if not pages:
            raise Fail("홈택스 탭이 없습니다.")
        pg = pages[0]
        if pg.locator("input[type=password]").filter(visible=True).count():
            raise Fail("로그인 화면입니다 — 사람이 로그인해 주세요.")
        # ① 화면 열기
        if pg.locator(W + "ibx_bsyrEndYm").count() == 0:
            pg.goto(HOME); time.sleep(5)
            if pg.locator(OPEN_LINK).count() == 0:
                raise Fail("첫 화면에 '표준재무제표증명 바로가기'가 없습니다 — 화면지도 51 참고.")
            pg.locator(OPEN_LINK).evaluate("e=>e.click()"); time.sleep(6)
        time.sleep(2)
        if pg.get_by_text("로그아웃", exact=True).filter(visible=True).count() == 0 and pg.locator(W + "ibx_bsyrEndYm").count() == 0:
            raise Fail("신청 화면이 안 열림(로그아웃 여부 확인)")
        t.lap("화면")
        # ② 칸 채우기
        pg.locator(P + "rad_txaaAplcCl_input_1").evaluate("e=>e.checked||e.click()")   # 세무대리인
        pg.locator(P + "rad_txaaClntCl_input_1").evaluate("e=>e.checked||e.click()")   # 사업자
        time.sleep(1)
        for k, v in [("ibx_txaaClntBsno1", bz[:3]), ("ibx_txaaClntBsno2", bz[3:5]), ("ibx_txaaClntBsno3", bz[5:])]:
            pg.locator(P + k).fill(v)
        pg.locator(P + "btn_txaaClntBsnoChk").click()
        box = popup(pg, "확인")
        if "확인되었" not in box.inner_text():
            raise Fail("사업자번호 확인 실패 — 화면의 알림을 보세요.")
        if box.locator("input[type=button][value='확인']").count():
            click_btn(box, "확인")
        pg.locator(W + "ibx_bsyrEndYm").fill(a.ym)
        pg.locator(W + "rad_englCvaAplnYn_input_0").evaluate("e=>e.checked||e.click()")  # 한글증명
        pg.locator(W + "sbx_cvaDcumUseUsgCd").select_option(label=a.usage)
        pg.locator(W + "sbx_cvaDcumSbmsOrgnClCd").select_option(label=a.to)
        pg.locator(W + "pfm_UTECAAA0Z002_sbx_cvaAplnRecptMthd").select_option(label="인터넷발급(프린터출력)")
        time.sleep(1)
        chk = {"종료연월": pg.locator(W + "ibx_bsyrEndYm").input_value() == a.ym,
               "사용용도": sel_text(pg, W + "sbx_cvaDcumUseUsgCd") == a.usage,
               "제출처": sel_text(pg, W + "sbx_cvaDcumSbmsOrgnClCd") == a.to,
               "수령방법": sel_text(pg, W + "pfm_UTECAAA0Z002_sbx_cvaAplnRecptMthd") == "인터넷발급(프린터출력)",
               "세무대리인·사업자": pg.locator(P + "rad_txaaAplcCl_input_1").is_checked() and pg.locator(P + "rad_txaaClntCl_input_1").is_checked()}
        print("[입력 확인]", chk)
        if not all(chk.values()):
            raise Fail("입력값이 맞지 않아 멈춤")
        t.lap("입력")
        if not a.apply:
            print(f"[미리보기] {a.firm} {a.ym} 칸 채움 — 신청은 안 함. 실제 발급은 --apply"); print(t); return
        # ③ 수임 예 · 동의 · 신청
        pg.locator(P + "rad_txaaClntAfaYn_input_0").evaluate("e=>e.click()")
        click_btn(popup(pg, "수임여부를 확인"), "예")
        pg.locator(W + "chkAgree_input_0").evaluate("e=>e.checked||e.click()")
        if not (pg.locator(P + "rad_txaaClntAfaYn_input_0").is_checked() and pg.locator(W + "chkAgree_input_0").is_checked()):
            raise Fail("수임여부·동의 체크 안 됨")
        pg.locator(W + "btn_wrtCmpl").click()
        click_btn(popup(pg, "신청하시겠습니까"), "신청하기")
        click_btn(popup(pg, "접수되었습니다", 30), "확인")
        time.sleep(4)
        t.lap("신청")
        # ④ 처리결과 → 출력
        pg.locator(W + "btn_cvaTrtRsltInqr").click(); time.sleep(7)
        row = W + "gen_cvaInf_0_"
        today = time.strftime("%Y-%m-%d")
        kind = pg.locator(row + "tbx_cvaKndNm").text_content() or ""
        stat = pg.locator(row + "btn_cvaTrtStatCdNm").text_content() or ""
        when = pg.locator(row + "tbx_rcatDtm").text_content() or ""
        qty = pg.locator(row + "tbx_cerpIsnQty").text_content() or ""
        if not (kind.startswith("표준재무제표증명") and when.startswith(today) and "처리완료" in stat and qty.startswith("0/")):
            raise Fail(f"처리결과 첫 줄이 이번 신청이 아님/미완료: {kind}·{stat}·{when[:10]}·{qty} — 사람이 확인")
        ctx.add_init_script(STUB)
        for f in pg.frames:
            try: f.evaluate(STUB)
            except Exception: pass
        n0 = len(ctx.pages)
        pg.locator(row + "btn_cvaDcumGranMthdNm").click()
        click_btn(popup(pg, "발급하시겠습니까"), "예")
        for _ in range(30):
            if len(ctx.pages) > n0:
                break
            time.sleep(1)
        viewer = [x for x in ctx.pages if "clipreport" in x.url]
        if not viewer:
            raise Fail("증명서 뷰어 탭이 안 열림 — 발급수량을 처리결과 화면에서 확인")
        time.sleep(6)
        t.lap("출력")
        n = save_pdf(ctx, viewer[-1], out)
        viewer[-1].close()
        t.lap("PDF")
        print(f"[저장] {out} ({n}쪽)")
        print(t)


if __name__ == "__main__":
    try:
        main()
    except Fail as e:
        print("[멈춤]", e); sys.exit(1)
