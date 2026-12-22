"""위택스 지방세 과세증명서 발급 (세무대리인 위임자) — 2026-12-20 박영순(송도) 실제 발급한 순서 그대로.

★발급 = 쓰기. 사용자 예외 허용(2026-12-20). --apply 없으면 신청서 칸만 채우고 멈춘다(미리보기).
★로그인·보안문자(자동입력 방지문자)는 사람이 한다. 보안문자 창이 뜨면 사람이 '확인' 누를 때까지 기다린다.
★주민등록번호는 넣지 않는다. 위임자목록(위임·수임 동의된 사람)에서 이름으로만 찾는다.

쓰는 법:
  python -I wetax_tax_cert_axtax.py --name 박영순 --biz 237-08-02402 --sido 인천광역시 --sgg 연수구 [--tel 010...] [--from 2026 --to 2026]
  → 미리보기 확인 뒤 같은 인자 + --apply
  --biz 생략: 위임자목록 줄이 하나일 때만 진행(여러 줄이면 목록 보여 주고 멈춤)
  --addr 송도 : 고른 뒤 납세자 주소에 이 글자가 있는지 확인(다르면 멈춤)
  --taxes "재산세,자동차세" : 세목 고르기(서울 관할은 세목 필수 — 위택스 안내)
  --selftest
화면지도 섹션 59.
"""
import os, sys, re, time, base64, argparse
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from axtax_common import CDP, DESKTOP, is_login, rest, Laps, Fail

BASE = "https://www.wetax.go.kr"
GUIDE = BASE + "/etq/etm/ism/G020101M01.do"      # 발급 > 문서발급 안내 및 발급
FORM_KEY = "G010301M91"                           # 지방세 과세증명서 발급신청
HIST = BASE + "/etq/etm/cti/G010401M91.do"        # 문서발급 신청내역
POP_KEY = "H020303P04"                            # 위임자목록 조회 iframe


def pick_rows(rows, biz):
    """위임자목록 줄 [{biz, dt, ...}] 에서 고를 한 줄. 같은 사업자번호가 여러 줄이면 동의일 최근 것."""
    if biz:
        d = re.sub(r"\D", "", biz)
        rows = [r for r in rows if re.sub(r"\D", "", r["biz"]) == d]
        if not rows:
            raise Fail("위임자목록에 그 사업자번호 줄 없음")
    elif len({r["biz"] for r in rows}) > 1:
        raise Fail("사업자번호가 여러 개 — --biz(명단은 사업자번호 칸)로 고르기")
    if not rows:
        raise Fail("위임자목록에 그 이름 없음(위임·수임 동의 안 됨?)")
    return sorted(rows, key=lambda r: r["dt"])[-1]


def selftest():
    R = [{"biz": "139-99-61707", "dt": "2024-04-01"}, {"biz": "237-08-02402", "dt": "2025-11-27"},
         {"biz": "139-99-61707", "dt": "2025-11-27"}]
    assert pick_rows(R, "2370802402")["biz"] == "237-08-02402"
    assert pick_rows(R, "139-99-61707")["dt"] == "2025-11-27"
    for bad in ((R, None), (R, "1111111111"), ([], None)):
        try:
            pick_rows(*bad); raise AssertionError(bad)
        except Fail:
            pass
    assert pick_rows(R[:1], None)["biz"] == "139-99-61707"
    import tempfile, openpyxl                 # 명단 읽기: 빈 줄 건너뜀·연도 기본·빈 필수칸 멈춤
    fn = os.path.join(tempfile.mkdtemp(), "t.xlsx"); make_list(fn)
    wb = openpyxl.load_workbook(fn); ws = wb["명단"]
    ws.append(["홍길동", "123-45-67890", "송도", "인천광역시", "연수구", "", 2025, None, ""]); ws.append([None] * 9)
    ws.append(["김철수", "", "", "서울특별시", "강남구", "01000000000", "", "", "재산세"]); wb.save(fn)
    j = read_list(fn)
    assert [(x.row, x.y1, x.y2, x.biz, x.taxes) for x in j] == [(2, "2025", "2025", "123-45-67890", None), (4, time.strftime("%Y"), time.strftime("%Y"), None, "재산세")], j
    ws.append(["", "", "", "인천광역시", "", "", "", "", ""]); wb.save(fn)
    try:
        read_list(fn); raise AssertionError("빈 필수칸")
    except Fail:
        pass
    print("selftest ok")


def popup(pg, timeout=40):
    """위임자목록 iframe 을 frame_locator 로 (닫아도 숨은 iframe 이 남고, Frame 객체를 붙잡으면 새로 뜬 창을 못 봄 — 2026-12-20)."""
    fl = pg.frame_locator("#cmnPopup_dlgp iframe")
    if pg.evaluate("()=>getComputedStyle(document.getElementById('cmnPopup_dlgp')||document.body).display") == "none" or not pg.locator("#cmnPopup_dlgp").count():
        pg.locator("#btnDlgpLst").click()
    fl.locator("#condDlgpNm").wait_for(state="visible", timeout=timeout * 1000)
    return fl


def taxpayer(pg):
    """납세자 표: 이름·주소·전화칸 채워짐 여부 (전화번호 값은 출력하지 않음)."""
    return pg.evaluate("""()=>{const t=[...document.querySelectorAll('table')].filter(t=>t.offsetParent&&t.innerText.includes('휴대전화번호'))[1];
      if(!t) return null; const v=[...t.querySelectorAll('input[type=text]')].map(i=>i.value);
      const tel=[...t.querySelectorAll('th')].filter(h=>/전화번호/.test(h.innerText)).some(h=>(h.nextElementSibling.querySelector('input')||{}).value);
      const name=(t.querySelector('td')||{}).innerText||'';
      return {name:name.trim(), addr:v.filter(x=>/[가-힣]/.test(x)).join(' '), tel}}""")


GET_PDF = """async()=>{const d=await PDFViewerApplication.pdfDocument.getData();let s='';
  for(let i=0;i<d.length;i+=0x8000)s+=String.fromCharCode.apply(null,d.subarray(i,i+0x8000));return btoa(s)}"""


def save_pdf(ctx, pg, name, org, day, msgs):
    """신청내역에서 (발급일·납세자·자치단체) 줄 하나 → '출력' → ezPDF 웹뷰어 새 탭 → pdf.js 문서 그대로 저장.
    '출력' 누르면 주소 안내 alert 가 먼저 뜸 — 취소되면 뷰어가 안 열리므로 dialog 핸들러(accept) 필수."""
    for k in range(13):                     # 제출 직후 민원상태 '신청' → 몇 분 뒤 '완료' (2026-12-20 양평). 30초마다 최대 6분
        if k or "G010401M91" not in pg.url:
            pg.goto(HIST); pg.wait_for_load_state("domcontentloaded"); pg.wait_for_timeout(4000)
        cand = pg.locator("table:visible tbody tr:visible").filter(has_text=name).filter(has_text=org).filter(has_text=day)
        cand = [r for r in cand.all() if "지방세 과세증명서" in r.inner_text()]
        rows = [r for r in cand if "완료" in r.inner_text()]
        if rows or not cand:
            break
        print(f"  민원상태 아직 '신청' — 30초 뒤 다시 ({k + 1}/12)")
        pg.wait_for_timeout(30000)
    if len(rows) != 1:
        raise Fail(f"신청내역에 {day} {name} {org} 완료 줄이 {len(rows)}개 — 하나가 아니라 멈춤")
    old = {id(x) for x in ctx.pages}
    rows[0].locator("button").filter(has_text="출력").first.click()
    v = None
    for _ in range(180):                    # ★time.sleep 은 alert 핸들러를 못 돌림 → wait_for_timeout (2026-12-20)
        pg.wait_for_timeout(500)
        new = [x for x in ctx.pages if id(x) not in old and "customLayout.jsp" in x.url]
        if new:
            v = new[-1]; break
    if not v:
        raise Fail("ezPDF 뷰어 탭이 안 열림 (알림: %s)" % msgs[-1:])
    f = None
    for _ in range(40):
        f = next((x for x in v.frames if "viewer.jsp" in x.url), None)
        if f and f.evaluate("()=>!!(window.PDFViewerApplication&&PDFViewerApplication.pdfDocument)"):
            break
        v.wait_for_timeout(500)
    else:
        raise Fail("뷰어 문서가 안 읽힘")
    data = base64.b64decode(f.evaluate(GET_PDF))
    v.close()
    if not data.startswith(b"%PDF"):
        raise Fail("PDF 아님")
    out = os.path.join(DESKTOP, f"{name}_지방세과세증명_{org.split()[-1]}_{day.replace('-', '')}.pdf")
    open(out, "wb").write(data)
    import pdfplumber                       # 저장본 다시 열어 대조
    with pdfplumber.open(out) as d:
        txt = "".join((pg_.extract_text() or "") for pg_ in d.pages)
        n = len(d.pages)
    ok = {k: k in txt.replace(" ", "") for k in ("과세증명", name, org.split()[-1])}
    if not all(ok.values()):
        raise Fail(f"저장본 글자 대조 실패 {ok} — {out}")
    print(f"PDF 저장: {out} ({n}쪽, 대조 {ok})")
    return out


def beep():
    try:
        import winsound
        for _ in range(3):
            winsound.Beep(1200, 250)
    except Exception:
        pass


def one(ctx, pg, a, msgs, t, mode):
    """한 건. mode = check(보안문자 전까지, 일괄 점검) / preview(신청서 칸까지) / apply(제출+PDF)
    / resume(미리보기로 채워 둔 신청서를 확인만 하고 이어서 제출 — 보안문자 한 번으로 끝)."""
    if mode == "resume":
        if FORM_KEY not in pg.url:
            raise Fail("신청서 화면이 아님 — 미리보기부터 다시")
        tp, rows, org = form_state(pg)
        want = f"{a.sido} {a.sgg}"
        print("이어서 제출할 신청서:", tp and tp["name"], "|", tp and tp["addr"], "| 자치단체", org)
        for r_ in rows:
            print("  ", r_)
        bad = [k for k, ok in (("납세자", tp and tp["name"] == a.name), ("주소", not a.addr or (tp and a.addr in tp["addr"])),
                               ("전화칸", tp and tp["tel"]), ("발급대상", rows and all(want in r_ for r_ in rows)), ("자치단체", org == want)) if not ok]
        if bad:
            raise Fail(f"채워 둔 신청서가 다름 {bad} — 미리보기부터 다시")
        t.lap("확인")
        return submit(ctx, pg, a, msgs, t, len(rows))
    # 1) 신청 화면 (안내 → '지방세 과세증명서' 신청하기)
    if FORM_KEY not in pg.url:
        if GUIDE not in pg.url:
            pg.goto(GUIDE); pg.wait_for_load_state("domcontentloaded"); time.sleep(2)
        pg.locator("a[onclick*=\"moveScrn('G0103')\"]").first.click()
        pg.wait_for_load_state("domcontentloaded"); time.sleep(3)
    if FORM_KEY not in pg.url:
        raise Fail("과세증명서 신청 화면이 안 열림: " + pg.url)
    t.lap("화면")

    # 2) 납세자 = 위임자목록에서 이름으로 (주민번호 안 넣음)
    f = popup(pg)
    f.locator("#condDlgpNm").fill(a.name); f.locator("#btnDlgpSearch").click(); time.sleep(3)
    rows = f.locator("body").evaluate("""()=>{const m=new Map();document.querySelectorAll('input[name=rdo_tbl_listDlgpUser]').forEach(e=>{if(!e.offsetParent)return;
        const c=e.closest('tr').cells;m.set(e.id,{id:e.id,name:c[1].innerText.trim(),biz:c[3].innerText.trim(),dt:c[5].innerText.trim()})});return [...m.values()]}""")
    rows = [r for r in rows if r["name"] == a.name]
    print(f"위임자목록 '{a.name}' {len(rows)}줄:")
    for r in rows:
        print(f"  사업자 {r['biz'] or '-'} | 동의일 {r['dt']}")
    r = pick_rows(rows, a.biz)   # 못 고르면 멈춤(창은 열린 채 — 사람이 보고 --biz)
    f.locator(f'label[for="{r["id"]}"]').click(); f.locator("#btnDlgpSelect").click(); time.sleep(3)
    tp = taxpayer(pg)
    print("납세자:", tp["name"], "| 주소:", tp["addr"], "| 전화칸:", "있음" if tp["tel"] else "비었음")
    if a.addr and a.addr not in tp["addr"]:
        raise Fail(f"납세자 주소에 '{a.addr}' 없음 — 다른 --biz 확인")
    if not tp["tel"]:
        if not a.tel and mode == "check":     # 점검은 멈추지 않고 적어 둠
            return {"결과": "전화 필요", "주소": tp["addr"], "사업자": r["biz"]}
        if not a.tel:
            raise Fail("납세자 전화번호 필수 — 사용자에게 번호 받아 --tel")
        pg.evaluate("""(tel)=>{const t=[...document.querySelectorAll('table')].filter(t=>t.offsetParent&&t.innerText.includes('휴대전화번호'))[1];
           const th=[...t.querySelectorAll('th')].find(h=>h.innerText.trim()=='휴대전화번호');const i=th.nextElementSibling.querySelector('input');
           i.focus();i.value=tel;i.dispatchEvent(new Event('input',{bubbles:true}));i.dispatchEvent(new Event('change',{bubbles:true}));i.blur()}""", re.sub(r"\D", "", a.tel))
        print("전화칸: --tel 로 넣음")
    t.lap("납세자")
    if mode == "check":                       # 일괄 점검: 보안문자 전까지만
        return {"결과": "점검 OK", "주소": tp["addr"], "사업자": r["biz"]}

    # 3) 발급대상 조회 → 보안문자는 사람
    n0 = len(msgs)
    pg.locator("#btnTxtDtcn").click(); time.sleep(3)
    if len(msgs) > n0:
        raise Fail("알림: " + msgs[-1])
    d = pg.locator("#divPopup")
    if not d.is_visible():
        print("★보안문자(자동입력 방지문자) 창 — 사람이 크롬에서 글자 확인하고 '확인' 누르기. 최대 3분 기다림...")
        beep()
        for _ in range(180):
            if d.is_visible():
                break
            time.sleep(1)
        else:
            raise Fail("발급대상 조회 창이 안 열림(보안문자 미확인?)")
    t.lap("보안문자")
    d.locator("#bgngTxyr").fill(a.y1); d.locator("#endTxyr").fill(a.y2)
    d.locator("#ctpv").select_option(label=a.sido); time.sleep(2)
    d.locator("#sgg").select_option(label=a.sgg); time.sleep(1)
    for tax in filter(None, (a.taxes or "").split(",")):
        lab = d.locator("label").filter(has_text=re.compile(r"^\s*" + re.escape(tax.strip()) + r"\s*$"))
        if not lab.count():
            raise Fail("세목 이름 없음: " + tax)
        d.locator("button:visible").filter(has_text="세목").first.click(); lab.first.click()
    d.locator("#btnSearchTxtDtcn").click(); time.sleep(5)
    if len(msgs) > n0:
        print("알림:", msgs[n0:])
    found = d.evaluate("""e=>{const th=[...e.querySelectorAll('th')].find(t=>t.innerText.trim()=='부과년월');const m=new Map();
        th.closest('table').querySelectorAll('tbody input[type=checkbox]').forEach(i=>{if(i.offsetParent)m.set(i.id,[...i.closest('tr').cells].slice(1).map(c=>c.innerText.trim().replace(/\\s+/g,' ')))});return [...m.entries()]}""")
    print(f"발급대상 {len(found)}건 ({a.y1}~{a.y2}, {a.sido} {a.sgg}):")
    for _, c in found:
        print("  ", " | ".join(c))
    if not found:
        raise Fail("발급대상 0건 — 연도·관할 바꿔 다시(0건을 '없음'으로 단정하지 말 것)")
    for cid, _ in found:
        d.locator(f'label[for="{cid}"]').click()
    d.locator("#btnConfirm").click(); time.sleep(3)
    summ = pg.evaluate("""()=>{const g=re=>[...document.querySelectorAll('th')].filter(h=>h.offsetParent&&re.test(h.innerText)).map(h=>h.nextElementSibling);
        const sel=(g(/발급처리/)[0]||document).querySelector('select');
        const rad=[...document.querySelectorAll('input[type=radio]:checked')].filter(i=>i.offsetParent&&!/opinion/.test(i.id)).map(i=>(document.querySelector('label[for="'+i.id+'"]')||{}).innerText);
        return {org: sel?sel.options[sel.selectedIndex].text:'', radios: rad}}""")
    print("발급처리 자치단체:", summ["org"], "| 고른 값:", summ["radios"])
    t.lap("발급대상")

    if mode == "preview":
        print("\n미리보기 끝 — 신청서 칸만 채움. 맞으면 같은 인자 + --resume (이 신청서 그대로 제출=발급, 보안문자 다시 없음)")
        return {"결과": "미리보기", "발급대상": len(found)}
    return submit(ctx, pg, a, msgs, t, len(found))


def form_state(pg):
    """채워진 신청서: 납세자 이름·주소, 발급대상 줄(세목|과세대상|관할|부과년월), 발급처리 자치단체."""
    tp = taxpayer(pg)
    rows = pg.evaluate("""()=>{const th=[...document.querySelectorAll('th')].find(t=>t.offsetParent&&t.innerText.trim()=='대상제외');if(!th)return [];
        return [...new Set([...th.closest('table').querySelectorAll('tbody tr')].filter(r=>r.offsetParent&&r.cells.length>=4).map(r=>[...r.cells].slice(0,4).map(c=>c.innerText.trim().replace(/\\s+/g,' ')).join(' | ')))]}""")
    org = pg.evaluate("""()=>{const h=[...document.querySelectorAll('th')].find(h=>h.offsetParent&&/발급처리/.test(h.innerText));const s=h&&h.nextElementSibling.querySelector('select');return s?s.options[s.selectedIndex].text:''}""")
    return tp, [r for r in rows if "발급대상이 없습니다" not in r], org


def submit(ctx, pg, a, msgs, t, nfound):
    # 4) 제출 → 완료 알림 → 신청내역 첫 줄
    n0 = len(msgs)
    pg.locator("#btnTxtCtfdIssu").click()
    for _ in range(60):
        if len(msgs) > n0:
            break
        pg.wait_for_timeout(1000)   # time.sleep 이면 alert 못 받음
    print("제출 알림:", msgs[n0:])
    if not any("완료" in m for m in msgs[n0:]):
        raise Fail("완료 알림 못 봄 — 신청내역 화면을 사람이 확인")
    t.lap("제출")
    time.sleep(3)
    pg.goto(HIST); pg.wait_for_load_state("domcontentloaded"); time.sleep(4)
    top = pg.evaluate("""()=>{const t=[...document.querySelectorAll('table')].find(t=>t.offsetParent&&t.innerText.includes('민원상태'));
        return [...t.querySelectorAll('tbody tr')].filter(r=>r.offsetParent).slice(0,3).map(r=>r.innerText.trim().replace(/\\s+/g,' '))}""")
    print("신청내역(위 3줄):"); [print("  ", x) for x in top]
    t.lap("신청내역")
    out = save_pdf(ctx, pg, a.name, f"{a.sido} {a.sgg}", time.strftime("%Y-%m-%d"), msgs)
    t.lap("PDF")
    return {"결과": "발급", "발급대상": nfound, "PDF": out}



LIST_COLS = ["성명", "사업자번호", "동네", "시도", "시군구", "전화", "시작연도", "끝연도", "세목"]
LIST_FILE = os.path.join(DESKTOP, "지방세 과세증명 명단.xlsx")


def make_list(path):
    """빈 명단 양식(머리줄 + 안내 시트). 이미 있으면 건드리지 않음."""
    import openpyxl
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "명단"; ws.append(LIST_COLS)
    for c, w in zip("ABCDEFGHI", (10, 15, 10, 12, 10, 15, 9, 9, 18)):
        ws.column_dimensions[c].width = w
    g = wb.create_sheet("안내")
    for line in ("한 줄 = 증명서 한 장(납세자 1명 × 관할 시군구 1곳).",
                 "성명·시도·시군구 필수. 시도·시군구는 위택스 목록 글자 그대로(예: 인천광역시 / 연수구, 서울특별시 / 강남구).",
                 "사업자번호: 위임자목록에서 고를 줄. 비우면 그 사람 줄이 하나일 때만 진행.",
                 "동네: 고른 뒤 납세자 주소에 이 글자가 있는지 확인(예: 송도). 비우면 확인 안 함.",
                 "전화: 위임자목록에 번호가 없으면 필수(대부분 없음).",
                 "시작·끝연도: 비우면 올해. 세목: 서울 관할은 필수(쉼표로 여러 개, 예: 재산세,자동차세).",
                 "실행: python -I wetax_tax_cert_axtax.py --list  → 점검만(보안문자 없음)",
                 "      python -I wetax_tax_cert_axtax.py --list --apply → 발급+PDF (건마다 보안문자 '확인'은 사람, 삐 소리)"):
        g.append([line])
    g.column_dimensions["A"].width = 110
    wb.save(path)


def read_list(path):
    import openpyxl
    ws = openpyxl.load_workbook(path, data_only=True)["명단"]
    head = [str(c.value or "").strip() for c in ws[1]]
    miss = [c for c in ("성명", "시도", "시군구") if c not in head]
    if miss:
        raise Fail(f"명단 머리줄에 {miss} 없음")
    jobs = []
    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        r = {h: ("" if v is None else str(v).strip()) for h, v in zip(head, row)}
        if not any(r.values()):
            continue
        if not (r.get("성명") and r.get("시도") and r.get("시군구")):
            raise Fail(f"명단 {i}행: 성명·시도·시군구 중 빈칸")
        y1 = re.sub(r"\.0$", "", r.get("시작연도") or "") or time.strftime("%Y")
        jobs.append(argparse.Namespace(row=i, name=r["성명"], biz=r.get("사업자번호") or None, addr=r.get("동네") or None,
                                       sido=r["시도"], sgg=r["시군구"], tel=r.get("전화") or None,
                                       y1=y1, y2=re.sub(r"\.0$", "", r.get("끝연도") or "") or y1, taxes=r.get("세목") or None))
    if not jobs:
        raise Fail("명단에 줄이 없음")
    return jobs


def write_result(res):
    import openpyxl
    out = os.path.join(DESKTOP, f"지방세 과세증명 결과_{time.strftime('%Y%m%d_%H%M')}.xlsx")
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "결과"
    cols = ["행", "성명", "시도", "시군구", "결과", "사업자", "주소", "발급대상", "PDF", "멈춘 까닭"]
    ws.append(cols)
    for r in res:
        ws.append([r.get(c, "") for c in cols])
    wb.save(out)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--name"); ap.add_argument("--biz"); ap.add_argument("--addr")
    ap.add_argument("--sido"); ap.add_argument("--sgg")
    ap.add_argument("--from", dest="y1", default=time.strftime("%Y")); ap.add_argument("--to", dest="y2")
    ap.add_argument("--tel", help="납세자 전화칸이 비었을 때 넣을 번호(사용자가 준 번호)")
    ap.add_argument("--taxes", help="세목 이름 쉼표로(서울은 필수)")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--resume", action="store_true", help="미리보기로 채운 신청서 그대로 제출(보안문자 다시 없음)")
    ap.add_argument("--pdf", action="store_true", help="이미 발급된 건 출력→PDF 저장만 (--day 기본 오늘)")
    ap.add_argument("--day", default=time.strftime("%Y-%m-%d"))
    ap.add_argument("--list", nargs="?", const=LIST_FILE, help="일괄: 바탕화면 '지방세 과세증명 명단.xlsx' (없으면 양식 만듦)")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if a.list:
        if not os.path.exists(a.list):
            make_list(a.list)
            raise Fail(f"명단 양식을 만듦 → 채운 뒤 다시: {a.list}")
        jobs = read_list(a.list)
        print(f"명단 {len(jobs)}줄 ({'발급+PDF' if a.apply else '점검만 — 보안문자 없음'})")
    else:
        if not (a.name and a.sido and a.sgg):
            ap.error("--name --sido --sgg 필요 (일괄은 --list)")
        a.y2 = a.y2 or a.y1
        jobs = [a]
    t = Laps()
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        try:
            b = p.chromium.connect_over_cdp(CDP, timeout=20000)
        except Exception:   # 앞 실행이 남긴 alert — 새 CDP 연결로는 못 닫음('No dialog is showing', 2026-12-20)
            raise Fail("크롬 연결 멈춤 — 위택스 탭에 알림창이 떠 있음. 사람이 '확인' 누른 뒤 다시")
        pages = [x for c in b.contexts for x in c.pages if "wetax.go.kr" in x.url and "/wpdf/" not in x.url]
        if not pages:
            raise Fail("9333 크롬에 위택스 탭이 없음 — 사람이 위택스 열고 로그인")
        pg = pages[0]; ctx = b.contexts[0]
        msgs = []
        pg.on("dialog", lambda d: (msgs.append(d.message.strip()), d.accept()))
        if is_login(pg) or not pg.get_by_text("로그아웃").count():
            raise Fail("위택스 로그인 화면/로그아웃 상태 — 사람이 로그인")

        if a.pdf:
            save_pdf(ctx, pg, a.name, f"{a.sido} {a.sgg}", a.day, msgs)
            t.lap("PDF"); print(t); return
        if not a.list:
            one(ctx, pg, a, msgs, t, "resume" if a.resume else "apply" if a.apply else "preview")
            print(t); return

        res = []
        for k, j in enumerate(jobs, 1):
            print(f"\n=== {k}/{len(jobs)} (명단 {j.row}행) {j.name} · {j.sido} {j.sgg} ===")
            r = {"행": j.row, "성명": j.name, "시도": j.sido, "시군구": j.sgg}
            try:
                if is_login(pg) or not pg.get_by_text("로그아웃").count():
                    raise Fail("로그아웃됨 — 사람이 로그인 뒤 남은 줄만 다시")
                pg.goto(GUIDE); pg.wait_for_load_state("domcontentloaded"); pg.wait_for_timeout(2000)   # 매 건 새 신청서
                r.update(one(ctx, pg, j, msgs, t, "apply" if a.apply else "check"))
            except Fail as e:
                r.update({"결과": "멈춤", "멈춘 까닭": str(e)}); print("멈춤:", e)
                if "로그아웃" in str(e):
                    res.append(r); break
            res.append(r)
            if k < len(jobs):
                rest()
        ok = sum(1 for r in res if r.get("결과") != "멈춤")
        print(f"\n끝: {ok}/{len(jobs)} 성공 · 결과 엑셀 {write_result(res)}")
        t.lap("일괄"); print(t)

if __name__ == "__main__":
    try:
        main()
    except Fail as e:
        print("멈춤:", e); sys.exit(1)
