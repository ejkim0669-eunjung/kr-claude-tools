"""위하고 수임처 태그 이름 일괄 바꾸기 (2026-12-21 '김은정법인' → '김은정법인사업자', 사용자 지시).
  python -I tag_rename.py            # 미리보기: 바꿀 줄 목록(읽기만)
  python -I tag_rename.py --apply    # 줄마다 태그 창 열어 old 칩 X → new 칩 추가 → 칩 재확인 → [등록]
다른 칩은 그대로. 플레이모도클럽(전 작업 제외)은 건너뜀. 끝에 old 정확히 남은 줄 0 확인.
"""
import re, sys, time
sys.path.insert(0, r"C:\hometax-axtax")
from axtax_common import CDP, wehago_main, Laps
from wehago_new_client_axtax import search_count
from playwright.sync_api import sync_playwright

OLD, NEW = "김은정법인", "김은정법인사업자"
SKIP = ("플레이모도",)


def rows(m):
    """검색 결과 줄 전부(스크롤로 끝까지 불러옴) → [(사업자번호, 상호, 태그목록)]."""
    li = m.locator("li:has(button.btn_tag) >> visible=true")
    last, same = -1, 0
    for _ in range(40):                     # 끝까지 내려야 다음 묶음을 불러옴 — 두 번 연속 그대로면 끝
        n = li.count()
        same = same + 1 if n == last else 0
        if same >= 2:
            break
        last = n
        if n: li.nth(n - 1).scroll_into_view_if_needed()
        m.mouse.wheel(0, 4000); time.sleep(1.5)
    out = []
    for i in range(li.count()):
        t = li.nth(i).inner_text().split("\n")
        biz = next((x for x in t if re.fullmatch(r"\d{3}-\d{2}-\d{5}", x.strip())), None)
        name = next((x.strip() for x in t if x.strip() and x.strip() != "N"), "")
        tags = re.split(r"\s*,\s*", li.nth(i).locator("button.btn_tag").first.inner_text().strip())
        out.append((biz, name, tags))
    return out


def fix_one(m, biz, name):
    """같은 사업자번호가 여러 줄(지점·[엣지] 등)일 수 있어 사업자번호 검색 뒤 상호까지 정확히 같은 줄 하나만."""
    search_count(m, biz.replace("-", ""))
    li = m.locator(f"li:has(button.btn_tag):has-text('{biz}') >> visible=true")
    hit = [i for i in range(li.count())
           if next((x.strip() for x in li.nth(i).inner_text().split("\n") if x.strip() and x.strip() != "N"), "") == name]
    if len(hit) != 1:
        return f"상호 같은 줄 {len(hit)}개"
    row = li.nth(hit[0])
    row.locator("button.btn_tag").first.click(); time.sleep(1.5)
    chips = lambda: m.locator(".WSC_LUXTag span >> visible=true").all_inner_texts()
    before = chips()
    if OLD not in before:
        return f"창 칩에 {OLD} 없음 {before}"
    m.locator(".WSC_LUXTag").filter(has=m.locator(f"span:text-is('{OLD}')")).locator("button").first.click(); time.sleep(0.6)
    if NEW not in chips():
        lab = m.locator("text=수임처정보 >> visible=true").first.bounding_box()
        m.mouse.click(lab["x"] + 200, lab["y"] + lab["height"] + 40); time.sleep(0.4)
        m.keyboard.type(NEW, delay=50); m.keyboard.press("Enter"); time.sleep(0.8)
    after = chips()
    want = [c for c in before if c != OLD] + ([] if NEW in before else [NEW])
    if sorted(after) != sorted(want):
        return f"칩 {after} ≠ 기대 {want} — 등록 안 누름(창 열린 채 멈춤)"
    b = m.locator("button:has-text('등록') >> visible=true").filter(has_text=re.compile("^등록$"))
    if b.count() != 1:
        return f"[등록] 버튼 {b.count()}개"
    b.first.click(); time.sleep(2)
    return "바꿈"


def main():
    apply = "--apply" in sys.argv
    lap = Laps()
    with sync_playwright() as p:
        m = wehago_main(p.chromium.connect_over_cdp(CDP).contexts[0])
        total = search_count(m, OLD)
        rs = rows(m); lap.lap("목록")
        tgt = [r for r in rs if OLD in r[2]]
        skip = [r for r in tgt if any(s in r[1] for s in SKIP)]
        tgt = [r for r in tgt if r not in skip]
        print(f"'{OLD}' 검색 {total}건 · 읽은 줄 {len(rs)} · 정확히 '{OLD}' 칩 {len(tgt) + len(skip)}곳(제외 {len(skip)}) · 이미 '{NEW}'만 {sum(1 for r in rs if OLD not in r[2])}곳")
        for b, n, t in skip:
            print("  [제외]", n, b)
        for b, n, t in tgt:
            print("  ", b, n, ",".join(t))
        if len(rs) != total:
            raise SystemExit(f"읽은 줄 {len(rs)} ≠ 검색 {total} — 멈춤")
        if not apply:
            print("→ 실제는 --apply"); print(lap); return
        res = []
        for b, n, t in tgt:
            r = fix_one(m, b, n); res.append((b, n, r)); print(f"  {r}  {n} {b}")
            if r != "바꿈":
                break
            time.sleep(1)
        lap.lap("바꾸기")
        search_count(m, OLD); left = [r for r in rows(m) if OLD in r[2]]
        print(f"[결과] 바꿈 {sum(1 for x in res if x[2] == '바꿈')}/{len(tgt)} · '{OLD}' 정확히 남은 곳 {len(left)}(제외 {len(skip)} 포함) · '{NEW}' 검색 {search_count(m, NEW)}건")
        for b, n, t in left:
            print("  남음", n, b, ",".join(t))
        lap.lap("재검사"); print(lap)


if __name__ == "__main__":
    main()
