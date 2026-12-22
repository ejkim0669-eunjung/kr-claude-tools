# -*- coding: utf-8 -*-
"""국민연금 EDI 2차최종결정내역(+국고지원내역) PDF — 사회보험 조회명단 전체, 결정년월 지정.
nps_edi_axtax.py 를 고치지 않고 감싼다(nps_by_list 와 같은 대상 고르기 + 플레이모도 제외 + 달 확인).
사람: 9333 크롬에서 국민연금 EDI 로그인(nexacro/index.html 열림). 그 뒤는 자동.
사용: python -I nps_edi_list_axtax.py 2026-12 [7,14] [--redo]
저장: 바탕화면\\사회보험_YYYY년M월\\<상호>\\국민연금_2차최종결정내역_<상호>_YYYY년M월.pdf (+국고지원내역)
"""
import os, re, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # -I 는 스크립트 폴더를 빼므로
import openpyxl
import nps_edi_axtax as m

ym = sys.argv[1] if len(sys.argv) > 1 else ""
assert re.fullmatch(r"\d{4}-\d{2}", ym), "사용: nps_edi_list_axtax.py YYYY-MM"
goji = ym.replace("-", "")
ALL = True  # 명단 국민연금 칸 표시(X)도 받음 — 사용자 지정 2026-12-21 "명단 모든 곳"(플레이모도는 늘 제외)
REDO = "--redo" in sys.argv  # 이미 저장된 곳도 다시 받음(기본은 건너뜀 — 재실행 시간 단축)
ONLY = {int(x) for a in sys.argv[2:] if not a.startswith("--") for x in a.split(",") if x.strip()}  # 명단 번호, 예: 7,14
NOT_IN_EDI = {"5598603954": "송평"}  # 국민연금 EDI 수임 목록(71곳)에 없음(2026-12-21 확인) — 전환 시도 시간 아끼려 건너뜀
LIST = os.path.join(os.path.dirname(os.path.abspath(__file__)), "사회보험 조회명단.xlsx")
EXCLUDE = ("플레이모도",)  # 사용자 지정 2026-12-21
key = lambda s: str(s).replace(" ", "")

targets = []
for i, r in enumerate(openpyxl.load_workbook(LIST, data_only=True).active.iter_rows(min_row=2, values_only=True), 1):
    if not r[1] or (ONLY and i not in ONLY):
        continue
    name, biz = str(r[1]).strip(), re.sub(r"\D", "", str(r[2] or ""))
    if any(x in name for x in EXCLUDE):
        print(f"[명단 {i}번] 제외(플레이모도)"); continue
    if r[3] is not None and not ALL:  # 국민연금 칸 표시 = 제외
        print(f"[명단 {i}번] 제외(명단 국민연금 칸 표시)"); continue
    if biz in NOT_IN_EDI:
        print(f"[명단 {i}번] 국민연금 EDI 수임 목록에 없음 — 건너뜀"); continue
    done = os.path.join(os.path.join(os.path.expanduser("~"), "Desktop"), f"사회보험_{ym[:4]}년{int(ym[5:])}월", name,
                        f"국민연금_2차최종결정내역_{name}_{ym[:4]}년{int(ym[5:])}월.pdf")
    if os.path.exists(done) and not REDO:
        print(f"[명단 {i}번] 이미 저장됨 — 건너뜀"); continue
    hit = [f for f in m.FIRMS if key(name) in key(f["name"]) or key(f["name"]) in key(name)]
    if len(hit) == 1:
        targets.append(dict(hit[0], name=name))   # 폴더 이름은 명단 상호로
    elif not hit and len(biz) == 10:
        # shortcut: 관리번호=사업자번호+'0' 은 짐작(nps_by_list 와 같음), switch_firm 이 전환 결과를 대조해 틀리면 실패로 남김
        targets.append({"sym": "", "bplc": biz + "0", "name": name})
    else:
        print(f"[명단 {i}번] 대조 불가(일치 {len(hit)}건) — 건너뜀")

m.SAVE_BASE = os.path.join(os.path.join(os.path.expanduser("~"), "Desktop"), f"사회보험_{ym[:4]}년{int(ym[5:])}월")  # 건강·연금·고용 한 폴더(2026-12-21)
m.FIRMS = targets
_orig = m.print_and_save_pdf


def _only_month(nps, ctx, firm_name, dcsn_ym):
    if dcsn_ym != goji:  # 가장 최근 2차 결정이 그 달이 아니면 저장하지 않음(국고지원 PDF 도 이어서 건너뜀)
        print(f"  결정년월 {dcsn_ym} ≠ {goji} — 저장 안 함")
        return None, 0
    return _orig(nps, ctx, firm_name, dcsn_ym)


m.print_and_save_pdf = _only_month

_orig_clear = m.clear_overlays


def _clear(nps):
    """사업장 전환 뒤 뜨는 공지 팝업(Comm::CommPopup)이 '사업장전환' 버튼을 가린다(2026-12-21 확인) — 닫는다."""
    _orig_clear(nps)
    try:
        nps.evaluate("""() => { const f=nexacro.getApplication().mainframe.VFrameSet.FrameSdi;
          for (const k in f) { try { const fr=f[k]; if (fr && fr._type_name==='ChildFrame' && String(fr.formurl).includes('CommPopup')) fr.form.close(); } catch(e){} } }""")
    except Exception:
        pass


m.clear_overlays = _clear

_orig_switch = m.switch_firm


def _switch(nps, bplc):
    """좌표 클릭이 안 먹을 때가 있어(2026-12-21) 사업장전환 버튼을 넥사크로로 직접 누른 뒤 원래 순서대로."""
    # 원래 함수는 좌표를 다시 눌러 열린 창을 닫아 버려(짐작) 쓰지 않고, 같은 순서(dsSearch→fnChangeLoginTran)를 직접 한다
    _clear(nps)
    cur = "() => { try { return JSON.parse(localStorage.getItem('gdsUser')||'{}').bplcMngNo||''; } catch(e) { return ''; } }"
    try:
        nps.evaluate("() => { const f=nexacro.getApplication().mainframe.VFrameSet.FrameSdi;"
                     " if (!f.ChangeBusi) f.form.divHeader.form.divHeader.form.btnChangeBusi.click(); }")
        for _ in range(10):
            nps.wait_for_timeout(1000)
            if nps.evaluate("() => !!nexacro.getApplication().mainframe.VFrameSet.FrameSdi.ChangeBusi"):
                break
        nps.evaluate("""(b) => { const pf=nexacro.getApplication().mainframe.VFrameSet.FrameSdi.ChangeBusi.form.divPopBg.form.divPopWork.form;
            pf.dsSearch.setColumn(0,'bplcMngNo',b); pf.fnChangeLoginTran(); }""", bplc)
    except Exception as e:
        print(f"  전환 창 오류: {str(e)[:80]}")
        return False
    for _ in range(15):
        nps.wait_for_timeout(1000)
        try:
            if nps.evaluate(cur) == bplc:
                nps.wait_for_timeout(2000); _clear(nps)
                return True
        except Exception:
            pass  # 전환 중 화면이 새로 그려짐
    return False


m.switch_firm = _switch
print(f"명단 대상 {len(targets)}곳 → {m.SAVE_BASE}", flush=True)
m.main()
