# -*- coding: utf-8 -*-
"""건강보험 EDI 가입자고지내역서(건강) PDF — 사회보험 조회명단 전체, 고지월 지정.

사람: 9333 크롬에서 EDI 로그인(세무법인 본사업장). 그 뒤는 자동.
순서(사업장마다): 첫 화면 사업장 전환(목록 창의 fn_firmChang 과 같은 폼 제출)
  → 공지 팝업 닫기 → '받은문서' 링크 클릭(실제 클릭이라야 창이 열림, 회원인증번호 안 물음)
  → 웹EDI 받은문서 조건 '전체'(rdo_prog_stat=0, '신규'면 열어 본 문서가 빠짐) 검색
  → BMBB_020 그 고지월 → 출력 창(ClipReport) → PDF → PDF 글자로 통보년월·관리번호 재검사.
사용: python -I nhis_edi_list_axtax.py 2026-12 [--only 1,5]
저장: 바탕화면\\사회보험_YYYY년M월\\<명단 상호>\\건강보험개인별내역_<상호>_YYYY년M월.pdf
명단: 사회보험 조회명단.xlsx (건강보험 칸 표시 줄·플레이모도 제외)
사업장 기호: nhis_edi_firms.json (EDI 수임사업장 목록에서 모은 것)
  shortcut: 수임사업장이 새로 생기면 json 을 다시 모아야 함 — 지금은 '기호 없음'으로 건너뜀.
"""
import os, re, sys, time, glob, json, argparse
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # -I 는 스크립트 폴더를 빼므로
import openpyxl, pdfplumber
from playwright.sync_api import sync_playwright
import nhis_edi_axtax as m

HERE = os.path.dirname(os.path.abspath(__file__))
LIST = os.path.join(HERE, "사회보험 조회명단.xlsx")
FIRMS_JSON = os.path.join(HERE, "nhis_edi_firms.json")
COL_HEALTH = 4          # 명단 '건강보험' 칸 — 표시 있으면 제외(wehago_notice 와 같은 뜻)
EXCLUDE = ("플레이모도",)  # 사용자 지정 2026-12-21, 모든 작업 제외
DL = m.DOWNLOAD_TEMP
NXF = "window.application.mainframe.childframe.form.div_body"
_PG = None  # 기다릴 때 브라우저 신호를 처리할 페이지


def wait(sec):
    """time.sleep 대신 — sync playwright 는 기다리는 동안 신호를 안 받아 새 창이 멈춰 있음(2026-12-21 확인)."""
    _PG.wait_for_timeout(sec * 1000) if _PG else time.sleep(sec)


def norm(s):
    return re.sub(r"[\s()（）]|주식회사|\(주\)|（주）|\(재\)|（재）", "", s or "")


def load_targets(only, all_rows=False):
    firms = json.load(open(FIRMS_JSON, encoding="utf-8"))
    ws = openpyxl.load_workbook(LIST, data_only=True).active
    out = []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 1):
        if not r[1] or (only and i not in only):
            continue
        name = str(r[1]).strip()
        biz = re.sub(r"\D", "", str(r[2] or ""))
        if any(x in name for x in EXCLUDE):
            out.append((i, name, None, "제외(플레이모도)")); continue
        if r[COL_HEALTH] is not None and not all_rows:
            out.append((i, name, None, "제외(명단 건강보험 칸 표시)")); continue
        hit = [f for f in firms.values() if biz and f[5].startswith(biz)] or \
              [f for f in firms.values() if norm(f[4]) == norm(name)]
        if len(hit) != 1:
            out.append((i, name, None, f"사업장 기호 {len(hit)}개 — 건너뜀")); continue
        out.append((i, name, hit[0], ""))
    return out


def close_pages(ctx, keys):
    for p in list(ctx.pages):
        if any(k in p.url for k in keys):
            try: p.close()
            except Exception: pass


def switch_firm(main, f):
    """목록 창 fn_firmChang 과 같은 값으로 첫 화면 폼 제출."""
    # 성공 처리기가 suimPopup.close() 뒤 reload 하므로, 목록 창 없이 부를 땐 빈 close 를 넣어 둔다
    main.evaluate("""(a) => { window.suimPopup = {close(){}}; const frm=document.getElementById('tbwepz01VO');
        frm.loginGubun.value=a[0]; frm.userId.value=a[1]; frm.firmSym.value=a[2]; frm.unitFirmSym.value=a[3];
        frm.firmNm.value=a[4]; frm.firmMgmtNo.value=a[5]; frm.action='/homeapp/wep/login/businessChangeLogin.xx';
        document.getElementById('submitTbwepz01VO').click(); }""", list(f))
    for _ in range(30):
        wait(1)
        try:
            if m.get_main(main.context) and f[5] in main.inner_text("body"):
                return True
        except Exception:
            pass
    return False


def open_webedi(ctx, main, sym):
    main.bring_to_front()
    main.evaluate("() => { document.body.style.pointerEvents='auto'; document.body.style.opacity='1'; }")
    main.locator("a[href*=\"pageLinkPopup1('201')\"]").first.click()
    for _ in range(40):
        wait(1)
        nxa = m.get_nxa(ctx)
        if nxa:
            try:
                if nxa.evaluate("() => window.application.GV_FIRM_SYM") == sym and \
                   nxa.evaluate(f"() => !!({NXF}.ds_list)"):
                    return nxa
            except Exception:
                pass
    return None


def search_all(nxa):
    """받은문서 조건 '전체'로 다시 검색."""
    m.ensure_wetc110(nxa)
    nxa.evaluate(f"() => {{ {NXF}.rdo_prog_stat.set_index(0); {NXF}.fn_command_search(); }}")
    wait(5)
    return nxa.evaluate(f"() => {NXF}.rdo_prog_stat.index")  # 0=전체 1=신규(값 0) 2=열람


def download_pdf(ctx, nxa):
    os.makedirs(DL, exist_ok=True)
    for f in glob.glob(os.path.join(DL, "*")):
        os.remove(f)
    close_pages(ctx, ["popup.html"])
    nxa.evaluate(f"() => {NXF}.fn_command_print()")
    pop = fr = None
    for _ in range(40):                      # 출력 창이 늦게 뜰 때가 있어 기다린다(옛 스크립트 10초는 짧았음)
        wait(1)
        pop = next((p for p in ctx.pages if "popup.html" in p.url), None)
        if pop:
            el = pop.query_selector("#p_div_body_form_web_report_WebBrowser")
            fr = el.content_frame() if el else None
            try:
                if fr and fr.evaluate("() => typeof m_reportHashMap!=='undefined' && Object.keys(m_reportHashMap).length>0"):
                    break
            except Exception:
                pass
        fr = None
    if not fr:
        return None
    wait(2)
    cdp = ctx.new_cdp_session(pop)
    cdp.send("Browser.setDownloadBehavior", {"behavior": "allowAndName", "downloadPath": DL, "eventsEnabled": True})
    fr.evaluate("() => { const k=Object.keys(m_reportHashMap)[0]; m_reportHashMap[k].pdfDownLoad(); }")
    path = None
    for _ in range(30):
        wait(1)
        fs = os.listdir(DL)
        if fs and os.path.getsize(os.path.join(DL, fs[0])) > 1000:
            wait(1); path = os.path.join(DL, fs[0]); break
    cdp.detach()
    pop.close()
    return path


def check_pdf(path, ym, mgmt):
    """PDF 글자에서 통보년월·사업장관리번호 확인."""
    with pdfplumber.open(path) as pdf:
        t = re.sub(r"\s", "", "".join((p.extract_text() or "") for p in pdf.pages))
    want = f"통보년월{ym[:4]}년{int(ym[5:])}월"
    return (want in t) and (mgmt in t)


def safe(name):
    return re.sub(r'[\\/:*?"<>|]', "_", name)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("ym")
    ap.add_argument("--only", default="")
    ap.add_argument("--all", action="store_true", help="(이제 기본값 — 남겨 둠)")
    ap.add_argument("--redo", action="store_true", help="이미 저장된 곳도 다시 받음(기본은 건너뜀 — 재실행 시간 단축)")
    a = ap.parse_args()
    assert re.fullmatch(r"\d{4}-\d{2}", a.ym), "YYYY-MM"
    goji = a.ym.replace("-", "")
    m.SAVE_BASE = os.path.join(os.path.join(os.path.expanduser("~"), "Desktop"), f"사회보험_{a.ym[:4]}년{int(a.ym[5:])}월")  # 건강·연금·고용 한 폴더(2026-12-21)
    only = {int(x) for x in a.only.split(",") if x.strip()}
    t0 = time.time()
    res = []
    with sync_playwright() as pw:
        ctx = pw.chromium.connect_over_cdp(m.CDP_URL).contexts[0]
        global _PG
        main = _PG = m.get_main(ctx)
        if not main:
            raise SystemExit("EDI 첫 화면(retrieveMain)이 없음 — 사람이 로그인")
        for idx, name, f, why in load_targets(only, True):  # 명단 칸 표시(X)도 받음 — 사용자 지정 2026-12-21
            tag = f"[명단 {idx}번 {name}]"
            if not f:
                res.append(f"{tag} {why}"); print(res[-1]); continue
            done = os.path.join(m.SAVE_BASE, safe(name), f"건강보험개인별내역_{safe(name)}_{a.ym[:4]}년{int(a.ym[5:])}월.pdf")
            if os.path.exists(done) and not a.redo:
                res.append(f"{tag} 이미 저장됨 — 건너뜀"); print(res[-1]); continue
            if main.locator("input[type=password]").count():
                raise SystemExit("로그인 화면 — 중단 (사람이 로그인)")
            close_pages(ctx, ["webedi/xui", "retrievePopupData", "retrieveFirmList", "main_gubun"])
            if not switch_firm(main, f):
                res.append(f"{tag} 사업장 전환 확인 실패"); print(res[-1]); continue
            wait(2)
            close_pages(ctx, ["retrievePopupData"])          # 공지 팝업
            nxa = open_webedi(ctx, main, f[2])
            if not nxa:
                res.append(f"{tag} 웹EDI 창 안 열림"); print(res[-1]); continue
            if search_all(nxa) != 0:
                res.append(f"{tag} 조건 '전체' 실패"); print(res[-1]); continue
            doc = m.find_doc(nxa, "BMBB_020", goji)
            if not doc:
                n = nxa.evaluate(f"() => {NXF}.ds_list.rowcount")
                res.append(f"{tag} {goji} 가입자고지내역서 없음 (받은문서 {n}줄 읽음)"); print(res[-1]); continue
            if not m.open_doc(nxa, doc["row"]):
                res.append(f"{tag} 문서 열기 실패"); print(res[-1]); continue
            pdf = download_pdf(ctx, nxa)
            if not pdf:
                res.append(f"{tag} PDF 받기 실패"); print(res[-1]); continue
            if not check_pdf(pdf, a.ym, f[5]):
                res.append(f"{tag} PDF 재검사 불일치(통보년월·관리번호) — 저장 안 함"); print(res[-1]); continue
            dest, size = m.save_pdf(pdf, safe(name), goji)
            res.append(f"{tag} 저장 {os.path.basename(dest)} ({size//1024}KB)"); print(res[-1])
            wait(m.DELAY_BETWEEN)
        close_pages(ctx, ["webedi/xui", "popup.html", "retrievePopupData"])
    ok = sum(("저장 " in r) or ("이미 저장됨" in r) for r in res)
    print(f"\n[요약] 대상 {len(res)}줄 · 저장 {ok} · 그 외 {len(res)-ok}")
    print(f"[시간] {int(time.time()-t0)}초  폴더: {m.SAVE_BASE}")


if __name__ == "__main__":
    main()
