"""위하고 연말정산전자(전산매체)신고 SWER0103 — 구분 8가지 파일제작 (화면지도 섹션 21)
대상: '2026귀속 연말정산 및 지급명세서.xlsx' 시트 거래처 (+ EXTRA 지점). 구분마다 화면 목록에서 체크만 하고 '제작(F4)'.
화면에 맞는 회사가 없는 구분은 건너뛴다(4·8번은 '해당되면' 제작, 사용자 지정 2026-12-04).

  python -I wehago_yearend_efile_axtax.py --dry      ← 조회·체크·누락검사만 (제작 안 함)
  python -I wehago_yearend_efile_axtax.py            ← 실제 제작 (구분마다 비밀번호는 사람이 입력)
  --forms 근로 퇴직 사업 사업연말 기타 이자배당 비거주 종교인   (일부만)

제출대상기간 '1. 연간'·제출년월일은 화면 기본값 그대로 둔다(바꾸지 않음).
부품은 wehago_efile_axtax.py 것을 그대로 쓴다(목록 고르기·명단 맞추기·체크·제작 대기). 안전 규칙도 같다:
파일 비밀번호는 읽지도 입력하지도 않고, 창이 닫힐 때까지 기다린다.
"""
import argparse, re, sys, time
from datetime import datetime
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent))  # python -I 는 스크립트 폴더를 경로에 안 넣는다
import wehago_efile_axtax as ef
from playwright.sync_api import sync_playwright

SID = "SWER0103"
OUT = ef.OUT.parent / "연말정산전자신고"
# 서식 → '구분' 목록 글자(앞부분). 화면 글자는 '1.  근로…' 처럼 띄어쓰기 두 칸이지만 has_text 가 한 칸으로 맞춰 준다.
FORMS = {"근로": "1. 근로소득", "퇴직": "2. 퇴직소득", "사업": "3. 거주자 사업소득", "사업연말": "4. 사업소득연말정산",
         "기타": "5. 거주자 기타소득", "이자배당": "6. 이자/배당", "비거주": "7. 비거주 사업", "종교인": "8. 종교인소득"}
CUR = re.compile(r"^[1-8]\. (근로|퇴직|거주자|사업|이자|비거주|종교)")


def query(sa, opt):
    ef.pick(sa, CUR, opt)
    if sa.locator("span.fakeinput:visible", has_text="연간").count() == 0:
        raise RuntimeError("제출대상기간이 '연간'이 아님 — 멈춤")
    # 수임처가 비면 '조회조건 누락' 창 → 담당자 칸 누르고 Enter 두 번 = 수임처 '전체수임처'로 조회 (간이 화면과 같음)
    sa.locator("span.fakeinput:visible", has_text="0. 전체").first.click(); sa.wait_for_timeout(500)
    sa.keyboard.press("Enter"); sa.wait_for_timeout(500); sa.keyboard.press("Enter")
    t0 = time.time()
    while time.time() - t0 < 180:
        sa.wait_for_timeout(2000)
        if "불러오고 있습니다" not in sa.evaluate("() => document.body.innerText") and time.time() - t0 > 6: break
    else:
        raise RuntimeError("3분 넘게 조회가 안 끝남")
    sa.wait_for_timeout(1500)
    body = sa.evaluate("() => document.body.innerText")
    if "조회할 데이터가 존재하지 않습니다" in body:  # 해당 회사 0곳 — 창을 안 닫으면 다음 조작이 다 막힌다
        sa.locator("button:visible", has_text=re.compile(r"^확인$")).first.click(); sa.wait_for_timeout(800)
        return False
    if "누락된 부분" in body or "Not Acceptable" in body:
        raise RuntimeError("조회 오류 창: " + next(t for t in body.split("\n") if "누락" in t or "Acceptable" in t))
    if sa.locator("span.fakeinput:visible", has_text="전체수임처").count() == 0:
        raise RuntimeError("수임처가 '전체수임처'가 아님 — 조회 조건 확인 필요")
    return True


def read_rows(sa):  # 이 화면엔 YN_EXCEPT 가 없다 (필드: KEY_CLOSE,CCODE,CNO,NM_KRCOM,NO_BIZ,COL_n)
    return sa.evaluate("""() => { const g = Grids.getActiveGrid(); if (!g) return null; const d = g.getDataProvider();
      return [...Array(d.getRowCount()).keys()].map(i => [d.getValue(i, 'NM_KRCOM'), d.getValue(i, 'NO_BIZ')]); }""")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--forms", nargs="+", default=list(FORMS), choices=list(FORMS))
    ap.add_argument("--dry", action="store_true", help="조회·체크·누락검사만, 제작 안 함")
    a = ap.parse_args()
    names, book = ef.load_lists()
    out = OUT / datetime.now().strftime("%Y%m%d_%H%M%S"); out.mkdir(parents=True)
    fh = (out / "결과.txt").open("w", encoding="utf-8")
    def log(s):
        print(s, flush=True); fh.write(s + "\n"); fh.flush()
    log(f"연말정산 전자신고 파일제작 {'(dry)' if a.dry else '(실제)'} forms={a.forms} 시트회사={len(names)}")
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
        sa = ctx.new_page()
        opened = False  # 시간 단축: 화면은 한 번만 열고 구분만 바꾼다 (실패·제작 뒤에만 다시 엶)
        try:
            for form in a.forms:
                log(f"[{form}] {FORMS[form]}")
                try:
                    if not opened:
                        for _ in range(3):  # 남은 안내창(확인 하나짜리)이 메뉴 클릭을 막는다
                            b = sa.locator(".WSC_LUXDialog button:visible", has_text=re.compile(r"^확인$"))
                            if b.count() == 0: break
                            b.first.click(); sa.wait_for_timeout(600)
                        ef.open_screen(sa, SID); opened = True
                    if not query(sa, FORMS[form]):
                        log("  화면 0곳 ('조회할 데이터가 존재하지 않습니다') → 건너뜀")
                        continue
                    rows = read_rows(sa)
                    if rows is None: raise RuntimeError("그리드를 못 찾음")
                    want, notes = ef.match(rows, names, book)
                    # 이 화면은 그 소득이 있는 회사만 나온다 → 화면에 없는 시트는 정상. ★(번호가 화면에 있는데 안 맞음)·포함·EXTRA 만 줄로
                    keep = [s for s in notes if "★" in s or "포함" in s or "EXTRA" in s]
                    log(f"  화면 {len(rows)}곳 / 맞춘 회사 {len(want)}곳 / 화면에 없는 시트 {len(notes) - len(keep)}곳(그 소득 없음)")
                    for s in keep: log(s)
                    if not want:
                        log("  시트 회사 없음 → 건너뜀")
                        continue
                    r, foot = ef.check_rows(sa, want)
                    log(f"  체크 {r['n']}곳 (맞춘 결과와 같음={r['same']}) {foot}")
                    sa.screenshot(path=str(out / f"{form}_체크.png"))
                    if not r["same"]: raise RuntimeError("체크 결과가 맞춘 결과와 다름 — 멈춤")
                    if a.dry: continue
                    opened = False  # 제작 뒤 화면 상태는 아직 못 봄 → 다음 구분은 새로 연다
                    files = ef.make(sa, log)
                    log(f"  제작 끝 — 바탕화면 새 파일: {files or '못 찾음(저장 위치 확인 필요)'}")
                    sa.screenshot(path=str(out / f"{form}_제작후.png"))
                except SystemExit:
                    raise
                except Exception as e:
                    opened = False
                    log(f"  ✗ {form} 실패: {str(e).splitlines()[0]}")
                    try: sa.screenshot(path=str(out / f"{form}_실패.png"))
                    except Exception: pass
                time.sleep(3)
        finally:
            sa.close()
    log(f"끝 → {out}")


if __name__ == "__main__":
    main()
