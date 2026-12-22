"""위하고 새 수임처 등록 + 태그 — "새 수임처 등록" (★쓰기, 2026-12-21 선앤선 주식회사로 순서 확인, 화면지도 섹션 60)

  미리보기(기본, 위하고는 중복 조회만):
    python -I wehago_new_client_axtax.py --cert 사업자등록증.pdf [--form 법인설립신고서.pdf] [--open-date 2026-12-04]
  실제 등록 + 태그:
    ... --apply --open-date YYYY-MM-DD      (법인은 --open-date = 등기부 '회사성립연월일', 없으면 멈춤)
  이미 있는 수임처에 태그만:
    python -I wehago_new_client_axtax.py --tag-only --biz 6118803751 [--tag 김은정법인사업자]

규칙(사용자 지정 2026-12-21):
  - 법인 개업년월일 = 법인등기부 설립일(--open-date). 사업연도 12월 말 법인 → 1기 = 설립일 ~ 그해 12/31.
    12월 결산이 아니면(설립신고서 사업연도) 멈추고 사람에게 묻는다.
  - 태그 '김은정법인사업자'(수임처정보 태그, 검색 가능한 쪽). 회사등록 칸(이름 앞 표시)은 안 씀.
  - 업종코드 필수(없으면 생성 거부) = 설립신고서 '주업종코드' 또는 --code. 코드도움 이름이 등록증 종목과 다르면 멈춤.
  - 'AI 수임등록'(홈택스 수임동의 문자)은 체크하지 않음. 주민번호 칸은 다루지 않음.
  - 법인등록번호는 넣어 보고 위하고가 '비정상'이라 하면 비우고 진행(선앤선 사례, 필수 아님).
  - 사업자번호 검색은 하이픈 없이(하이픈 넣으면 0건). Esc·'취소(esc)' 쓰지 않음.
"""
import os, re, sys, time, argparse
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from axtax_common import CDP, wehago_main, SEARCH_PH, Laps

LEAF = """([t])=>[...document.querySelectorAll('*')].filter(e=>e.offsetParent&&e.children.length===0&&e.innerText.trim()===t)
 .map(e=>{const b=e.getBoundingClientRect();return [b.x+b.width/2,b.y+b.height/2]})"""


# ── 서류 읽기 ──────────────────────────────────────────
def pdf_text(path):
    import pdfplumber
    with pdfplumber.open(path) as p:
        return "\n".join((pg.extract_text() or "") for pg in p.pages)


def read_cert(path):
    """사업자등록증 PDF → dict. 못 읽은 칸이 있으면 멈춤."""
    t = pdf_text(path)
    g = lambda pat: (re.search(pat, t) or [None, None])[1]
    d = {"biz": g(r"등록번호\s*:\s*(\d{3}-\d{2}-\d{5})"),
         "name": g(r"(?:법인명\(단체명\)|상\s*호)\s*:\s*(.+?)\s*(?:\n|성\s*명|$)"),
         "ceo": g(r"대\s*표\s*자(?:\(대표유형\))?\s*:\s*(\S+)"),
         "corpno": g(r"법인등록번호\s*:\s*(\d{6}-\d{7})"),
         "addr": g(r"사\s*업\s*장\s*소\s*재\s*지\s*:\s*(.+)")}
    m = re.search(r"개\s*업\s*연\s*월\s*일\s*:\s*(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일", t)
    d["open"] = f"{m[1]}-{int(m[2]):02d}-{int(m[3]):02d}" if m else None
    m = re.search(r"업태\s+(.+?)\s+종목\s+(.+)", t)
    d["uptae"], d["jongmok"] = (m[1].strip(), m[2].strip()) if m else (None, None)
    d["corp"] = "법인사업자" in t or bool(d["corpno"])
    miss = [k for k in ("biz", "name", "ceo", "addr", "open", "uptae", "jongmok") if not d[k]]
    if miss:
        raise SystemExit(f"사업자등록증에서 못 읽은 칸: {miss} — 멈춤")
    return d


def read_form(path):
    """법인설립신고서 PDF → 주업종코드·사업연도 끝 달."""
    t = pdf_text(path)
    code = None
    lines = t.splitlines()
    for i, l in enumerate(lines):
        if "주업종코드" in l and i + 1 < len(lines):
            m = re.search(r"\b(\d{6})\b", lines[i + 1]); code = m[1] if m else None; break
    m = re.search(r"사업연도\s*(\d{1,2})월\s*(\d{1,2})일\s*\S\s*(\d{1,2})월\s*(\d{1,2})일", t)
    return {"code": code, "fy": (int(m[1]), int(m[2]), int(m[3]), int(m[4])) if m else None}


# ── 위하고 화면 ────────────────────────────────────────
def search_count(m, key):
    box = m.get_by_placeholder(SEARCH_PH).first
    box.fill(key); box.press("Enter"); time.sleep(2)
    for _ in range(60):                       # 위하고가 느릴 때 옛 결과를 읽지 않게 'Loading' 이 사라질 때까지(최대 60초)
        if not m.locator("text=/^Loading/ >> visible=true").count() and not m.locator("text=/^loading/ >> visible=true").count():
            break
        time.sleep(1)
    else:
        raise SystemExit("위하고 목록이 60초 넘게 Loading — 멈춤")
    time.sleep(1)
    t = m.locator("text=/담당 수임처/ >> visible=true").first.inner_text()
    return int(re.search(r"(\d+)", t.replace("\n", " "))[1])


def close_news(m):
    loc = m.locator("text=닫기 >> visible=true")
    if m.locator("text=WEHAGO 소식 >> visible=true").count() and loc.count():
        loc.last.click(); time.sleep(1)


def click_leaf(m, text, pick=lambda c: c[0]):
    c = m.evaluate(LEAF, [text])
    if not c:
        raise SystemExit(f"'{text}' 요소 없음 — 멈춤")
    m.mouse.click(*pick(c)); time.sleep(0.6)


def dialog_ok(m, title):
    """제목 글자가 든 알림창의 '확인' 버튼 중심을 찾아 누름(좌표 배율 문제 피함)."""
    r = m.evaluate("""([t])=>{const s=[...document.querySelectorAll('*')].find(e=>e.offsetParent&&e.children.length===0&&e.innerText.trim()===t);
      if(!s)return null;let d=s;for(let i=0;i<7&&d;i++){const b=[...d.querySelectorAll('button')].filter(x=>x.offsetParent&&/^확인/.test(x.innerText.trim()));
      if(b.length===1){const r=b[0].getBoundingClientRect();return [r.x+r.width/2,r.y+r.height/2]}d=d.parentElement}return null}""", [title])
    if r:
        m.mouse.click(*r); time.sleep(1)
    return bool(r)


def set_period(m, start, end):
    """기수 회계기간 범위 달력: 시작은 조각 타자, 끝은 '끝날 칸' 달력의 오른쪽 달력에서 고름."""
    pick = m.locator("tr:has(th:has-text('기수 회계기간'))").first.locator(".WSC_LUXDatePicker")
    txt = lambda k: ".".join(pick.nth(k).locator("span[tabindex='0']").all_inner_texts())
    seg = pick.nth(0).locator("span[tabindex='0']")
    for i, v in ((0, start[:4]), (1, start[5:7]), (2, start[8:10])):
        seg.nth(i).click(); time.sleep(0.2); m.keyboard.type(v, delay=80); time.sleep(0.4)
    m.locator("tr:has(th:has-text('인사연도'))").first.locator("th").click(); time.sleep(0.6)
    if txt(0) != start.replace("-", "."):
        raise SystemExit(f"회계기간 시작이 {txt(0)} — 멈춤")
    pick.nth(1).locator("button[tabindex='-1']").click(); time.sleep(1)
    heads = m.locator("text=/^20\\d\\d\\.\\d\\d$/ >> visible=true")
    want = end[:7].replace("-", ".")
    for _ in range(30):                          # 오른쪽 달력을 끝 달로: «(1년)·<(1달)
        hb = sorted([(heads.nth(i).bounding_box(), heads.nth(i).inner_text()) for i in range(heads.count())], key=lambda z: z[0]["x"])
        rb, rt = hb[-1]
        if rt == want:
            break
        cx, cy = rb["x"] + rb["width"] / 2, rb["y"] + rb["height"] / 2
        diff = (int(rt[:4]) - int(want[:4])) * 12 + int(rt[5:]) - int(want[5:])
        dx = (-82 if diff >= 12 else -57) if diff > 0 else (79 if diff <= -12 else 54)
        m.mouse.click(cx + dx, cy); time.sleep(0.6)
    else:
        raise SystemExit("끝날 달력을 원하는 달로 못 옮김 — 멈춤")
    day = str(int(end[8:10]))
    c = [pt for pt in m.evaluate(LEAF, [day]) if abs(pt[0] - (rb["x"] + rb["width"] / 2)) < 130 and 40 < pt[1] - rb["y"] < 220]
    if not c:
        raise SystemExit(f"끝날 {day}일 칸 없음 — 멈춤")
    m.mouse.click(*(c[-1] if int(day) > 20 else c[0])); time.sleep(0.6)
    m.locator("button:has-text('확인') >> visible=true").last.click(); time.sleep(0.8)
    got = (txt(0), txt(1))
    if got != (start.replace("-", "."), end.replace("-", ".")):
        raise SystemExit(f"회계기간이 {got[0]}~{got[1]} — 멈춤")


def fill_form(m, v, lap):
    m.locator("text=새 수임처 >> visible=true").first.click(timeout=5000); time.sleep(2)
    m.locator("button:has-text('신규 회사로 생성') >> visible=true").first.click(timeout=5000); time.sleep(3)
    if not m.locator("text=수임처 신규생성 >> visible=true").count():
        raise SystemExit("신규생성 창이 안 뜸 — 멈춤")
    ph = lambda p: m.locator(f"input[placeholder^='{p}'] >> visible=true").first
    # 업종코드 먼저(코드도움이 업태·업종을 덮을 수 있어) → 그 뒤 등록증 글자로 업태·업종
    inp = m.locator("tr:has(th:has-text('업종코드'))").first.locator(".WSC_LUXPopover input[type=text]").first
    inp.click(); inp.fill(v["code"]); inp.press("Enter"); time.sleep(2.5)
    rows = m.evaluate("([c])=>[...document.querySelectorAll('*')].filter(e=>e.offsetParent&&e.children.length===0&&e.innerText.trim()===c).length", [v["code"]])
    help_txt = m.locator("button:has-text('확인(enter)') >> visible=true")
    if help_txt.count():
        names = m.evaluate("()=>[...document.querySelectorAll('*')].filter(e=>e.offsetParent&&e.children.length===0).map(e=>e.innerText.trim()).filter(Boolean)")
        if v["jongmok"] not in names:
            raise SystemExit(f"코드 {v['code']} 이름에 등록증 종목 '{v['jongmok']}' 없음 — 멈춤 (코드도움 {rows}줄)")
        help_txt.first.click(); time.sleep(1)
    if inp.input_value() != v["code"]:
        raise SystemExit(f"업종코드 칸이 '{inp.input_value()}' — 멈춤")
    for p, val in (("회사명을", v["name"]), ("대표자명을", v["ceo"]), ("사업자등록번호를", v["bizd"]),
                   ("업태를", v["uptae"]), ("업종을", v["jongmok"])):
        e = ph(p); e.click(); e.fill(val); e.press("Tab"); time.sleep(0.4)
    if v.get("corpno"):
        e = ph("법인등록번호를"); e.click(); e.fill(v["corpno"].replace("-", "")); e.press("Tab"); time.sleep(0.6)
        if m.locator("text=비정상적인 법인등록번호 >> visible=true").count():
            e.click(); e.press("Control+a"); e.press("Backspace"); time.sleep(0.4)
            v["corpno_note"] = "위하고 '비정상' 표시 → 비움"
    lap("기본 칸")
    # 주소: 카카오 우편번호 → 결과 정확히 1건
    road, rest_ = (v["addr"].split(",", 1) + [""])[:2]
    m.locator("button:has-text('주소검색') >> visible=true").first.click(); time.sleep(3)
    f = [fr for fr in m.frames if "postcode" in fr.url]
    if not f:
        raise SystemExit("주소검색 창 없음 — 멈춤")
    f = f[0]; q = f.locator("input >> visible=true").first
    q.fill(road.strip()); q.press("Enter"); time.sleep(3)
    tail = " ".join(road.split()[-2:])            # '기아자동차로 701'
    hits = f.locator(f"text=/^[^()]*{re.escape(tail)}$/ >> visible=true")
    if hits.count() != 1:
        raise SystemExit(f"주소 결과 {hits.count()}건(정확히 1건 아님) — 멈춤")
    hits.first.click(); time.sleep(2)
    if rest_.strip():
        e = ph("나머지 주소"); e.click(); e.fill(rest_.strip())
    lap("주소")
    if m.locator("#serviceType").inner_text().strip() != "0.기장":
        m.locator("#serviceType").click(); time.sleep(0.6)
        click_leaf(m, "0.기장", pick=lambda c: c[-1])
    m.locator("#openDate .fakeinput").click(); time.sleep(0.3)
    m.keyboard.press("Control+a"); m.keyboard.press("Backspace"); m.keyboard.type(v["open"].replace("-", ""), delay=60); m.keyboard.press("Tab"); time.sleep(0.6)
    set_period(m, v["fy_start"], v["fy_end"])
    k = m.locator("#entCnt"); k.click(); k.fill("1"); k.press("Tab")
    lap("날짜")


def readback(m):
    ph = lambda p: m.locator(f"input[placeholder^='{p}'] >> visible=true").first.input_value()
    pick = m.locator("tr:has(th:has-text('기수 회계기간'))").first.locator(".WSC_LUXDatePicker")
    txt = lambda k: ".".join(pick.nth(k).locator("span[tabindex='0']").all_inner_texts())
    ai = m.evaluate("()=>{const l=[...document.querySelectorAll('label,span')].find(e=>e.innerText.trim()==='AI 수임등록 진행하기');const c=l&&(l.closest('label')||l.parentElement).querySelector('input[type=checkbox]');return c?c.checked:null}")
    return {"상호": ph("회사명을"), "대표": ph("대표자명을"), "사업자번호": ph("사업자등록번호를"), "법인번호": ph("법인등록번호를"),
            "주소": ph("주소검색을") + " / " + ph("나머지 주소"), "업태": ph("업태를"), "업종": ph("업종을"),
            "업종코드": m.locator("tr:has(th:has-text('업종코드'))").first.locator(".WSC_LUXPopover input[type=text]").first.input_value(),
            "서비스": m.locator("#serviceType").inner_text().strip(), "개업": m.locator("#openDate .fakeinput").inner_text(),
            "회계기간": f"{txt(0)}~{txt(1)}", "기수": m.locator("#entCnt").input_value(), "AI수임등록": ai}


def add_tag(m, bizd, tag):
    """수임처정보 태그에 tag 추가(이미 있으면 건너뜀). 태그 없는 줄은 hover→[태그추가], 있는 줄은 태그 버튼(btn_tag)이 같은 창을 엶."""
    if search_count(m, bizd) != 1:
        raise SystemExit("태그: 사업자번호 검색이 1건 아님 — 멈춤")
    row = m.locator(f"li:has-text('{bizd[:3]}-{bizd[3:5]}-{bizd[5:]}') >> visible=true")
    if row.count() != 1:
        raise SystemExit(f"태그: 목록 줄 {row.count()}개 — 멈춤")
    have = row.first.locator("button.btn_tag")
    if have.count() and tag in re.split(r"[,\s]+", have.first.inner_text()):   # 정확히 같은 태그만('김은정법인'≠'김은정법인사업자')
        print(f"  태그 '{tag}' 이미 있음"); return
    if have.count():
        have.first.click()
    else:
        row.first.locator(f"text={bizd[:3]}-{bizd[3:5]}-{bizd[5:]}").first.hover(); time.sleep(0.8)   # 줄에 올려야 [태그추가]가 보임
        row.first.locator("button:has-text('태그추가')").click()
    time.sleep(1.5)
    chips = lambda: m.locator(".WSC_LUXTag span >> visible=true").all_inner_texts()
    before = chips()
    lab = m.locator("text=수임처정보 >> visible=true").first.bounding_box()
    m.mouse.click(lab["x"] + 200, lab["y"] + lab["height"] + 40); time.sleep(0.5)
    m.keyboard.type(tag, delay=60); m.keyboard.press("Enter"); time.sleep(0.8)
    if chips() != before + [tag]:
        raise SystemExit(f"태그 칩이 {chips()} — 등록 누르지 않고 멈춤")
    b = m.locator("button:has-text('등록') >> visible=true").filter(has_text=re.compile("^등록$"))
    if b.count() != 1:
        raise SystemExit(f"태그 [등록] 버튼 {b.count()}개 — 멈춤")
    b.first.click(); time.sleep(2)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--cert"); ap.add_argument("--form"); ap.add_argument("--open-date"); ap.add_argument("--code")
    ap.add_argument("--tag", default="김은정법인사업자"); ap.add_argument("--apply", action="store_true")
    ap.add_argument("--tag-only", action="store_true"); ap.add_argument("--biz")
    a = ap.parse_args()
    lap = Laps()
    from playwright.sync_api import sync_playwright
    if a.tag_only:
        with sync_playwright() as p:
            m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0]); close_news(m)
            bizd = re.sub(r"\D", "", a.biz or ""); before = search_count(m, a.tag)
            add_tag(m, bizd, a.tag); after = search_count(m, a.tag)
            print(f"태그 '{a.tag}' 검색 {before} → {after}건"); lap.lap("태그"); print(lap)
        return
    v = read_cert(a.cert)
    fm = read_form(a.form) if a.form else {"code": None, "fy": None}
    v["bizd"] = re.sub(r"\D", "", v["biz"])
    v["code"] = a.code or fm["code"]
    if a.open_date:
        v["open_cert"], v["open"] = v["open"], a.open_date
    fy = fm["fy"] or (1, 1, 12, 31)
    year = v["open"][:4]
    v["fy_start"], v["fy_end"] = v["open"], f"{year}-12-31"
    print("[미리보기] 새 수임처 — 등록증·설립신고서에서 읽은 값")
    for k in ("name", "corp", "ceo", "biz", "corpno", "addr", "uptae", "jongmok", "code", "open", "fy_start", "fy_end"):
        print(f"  {k:9} {v.get(k)}")
    print(f"  사업연도(설립신고서) {fy}  태그 {a.tag}")
    stop = []
    if fy[2:] != (12, 31):
        stop.append(f"12월 결산 아님 {fy} — 기간 규칙 없음, 사람에게 물을 것")
    if not v["code"]:
        stop.append("업종코드 없음(--form 또는 --code)")
    if v["corp"] and not a.open_date:
        stop.append("법인: --open-date(등기부 회사성립연월일) 필요" + (" — 등록증 개업일 " + v["open"]))
    if a.open_date and v.get("open_cert") and v["open_cert"] != a.open_date:
        print(f"  ※ 등록증 개업일 {v['open_cert']} ≠ 설립일 {a.open_date} (설립일로 넣음)")
    with sync_playwright() as p:
        m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0]); close_news(m)
        n = search_count(m, v["bizd"]); lap.lap("중복 조회")
        print(f"  위하고 기존 수임처(사업자번호 검색) {n}건")
        if n:
            stop.append("이미 등록돼 있음 — 태그만이면 --tag-only")
        if stop or not a.apply:
            for s in stop:
                print("  [멈춤]", s)
            print("  → 실제 등록은 --apply" if not stop else ""); print(lap); return
        fill_form(m, v, lap.lap)
        rb = readback(m)
        print("[생성 전 칸 값]"); [print(f"  {k:6} {x}") for k, x in rb.items()]
        want = {"서비스": "0.기장", "개업": v["open"].replace("-", "."), "회계기간": f"{v['fy_start'].replace('-', '.')}~{v['fy_end'].replace('-', '.')}",
                "기수": "1", "업종코드": v["code"], "AI수임등록": False}
        bad = {k: rb[k] for k in want if rb[k] != want[k]}
        if bad or rb["상호"] != v["name"] or re.sub(r"\D", "", rb["사업자번호"]) != v["bizd"]:
            raise SystemExit(f"칸 값이 다름 {bad} — 생성 누르지 않고 멈춤(창은 그대로)")
        m.locator("button:has-text('수임처 생성') >> visible=true").first.click(); time.sleep(4)
        if not dialog_ok(m, "수임처 생성 완료"):
            msg = m.evaluate("()=>[...document.querySelectorAll('h1,h2,h3,p,div')].filter(e=>e.offsetParent&&e.children.length===0&&/확인|입력|오류/.test(e.innerText)).map(e=>e.innerText.trim()).slice(0,5)")
            raise SystemExit(f"생성 완료 창이 안 뜸 {msg} — 멈춤")
        lap.lap("생성")
        if search_count(m, v["bizd"]) != 1:
            raise SystemExit("생성 뒤 사업자번호 검색이 1건 아님 — 확인 필요")
        before = search_count(m, a.tag)
        add_tag(m, v["bizd"], a.tag)
        after = search_count(m, a.tag); lap.lap("태그")
        print(f"[완료] 수임처 생성 · 태그 '{a.tag}' 검색 {before} → {after}건" + (f" · 법인번호 {v['corpno_note']}" if v.get("corpno_note") else ""))
        print("[개선점] 명단 엑셀(담당거래처·부가세신고 거래처) 추가는 따로 — 필요하면 말해 주세요")
        print(lap)


if __name__ == "__main__":
    main()
