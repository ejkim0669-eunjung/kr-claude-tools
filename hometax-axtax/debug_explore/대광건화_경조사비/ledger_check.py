# 대광건화 경조사비: 계정별원장(SABK0107) 81300·10100 줄 ↔ 입력표 대조(읽기만), 2026-12-14. ledger_many.py 방식
import sys, os, json, re, openpyxl
from playwright.sync_api import sync_playwright
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(os.path.expanduser("~"), "Desktop", "대광건화_경조사비_입력표_20261214.xlsx")
want = {"813": [], "101": []}
for r in openpyxl.load_workbook(XLSX)["입력표"].iter_rows(min_row=2, values_only=True):
    want["813" if r[2] == "차변" else "101"].append((str(r[1])[5:10], r[6], int(r[5]), r[2]))
got, out = [], {}
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp("http://127.0.0.1:9333").contexts[0]
    tabs = [pg for pg in c.pages if "/account/SABK0107" in pg.url]
    assert len(tabs) == 1, f"원장 탭 {len(tabs)}개 — 대광건화 계정별원장을 하나만 열어 두세요"
    sa = tabs[0]; sa.bring_to_front()
    head = sa.evaluate("()=>[...document.querySelectorAll('button')].filter(b=>b.offsetParent&&/~/.test(b.innerText)).map(b=>b.innerText.trim()).join(' ')")
    assert "2026.01.01" in head, head
    sa.on("response", lambda r: got.append(r) if "sabk0107/jungi_slip" in r.url else None)
    # 목록 휠·키가 잘 안 먹어서 계정과목 칸(600,188 css)에 코드 → Enter → 조회 → 그 줄 하나 클릭 (2026-12-14 확인)
    for code in [c for c in want if c in (sys.argv[1:] or ["813"])]:  # 101 현금은 계정별원장에 안 나옴(조회된 데이터 없음, 2026-12-14)
        sa.evaluate("()=>[...document.querySelectorAll('._isDialog button')].filter(b=>b.offsetParent&&b.innerText.trim()==='확인').forEach(b=>b.click())"); sa.wait_for_timeout(500)  # '조회된 데이터가 없습니다' 창 닫기(Esc 금지)
        sa.mouse.click(600, 188); sa.wait_for_timeout(800)
        sa.keyboard.press("Control+A"); sa.keyboard.type(code); sa.keyboard.press("Enter"); sa.wait_for_timeout(1200)
        sa.locator("button:visible", has_text="조회").last.click(); sa.wait_for_timeout(4000)
        cell = sa.locator("div,td,span", has_text=re.compile(rf"^\s*{code}\s*$")).locator("visible=true")
        assert cell.count(), f"{code} 줄 못 찾음"
        if not got:  # 조회 때 첫 줄이 저절로 골라져 응답이 왔을 수 있음
            cell.first.click(); sa.wait_for_timeout(4000)
        assert got, f"{code} 응답 없음"
        out[code] = got[-1].json(); got.clear()
json.dump(out, open(os.path.join(HERE, "원장_경조사비.json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
bad = 0
for code, rows in want.items():
    if code not in out: continue
    led = [r for r in out[code] if r.get("da_date") and re.match(r"^(조의금|축의금)", str(r.get("nm_remark") or ""))]
    for d, rm, amt, side in rows:
        k = "mn_bungae_cha" if side == "차변" else "mn_bungae_dae"
        hit = [r for r in led if r["da_date"] == d and str(r.get("nm_remark")).strip() == rm and int(float(r.get(k) or 0)) == amt]
        if len(hit) != 1:
            bad += 1; print(f"✗ {code} {d} {rm}: 원장 {len(hit)}줄")
    print(f"{code}: 입력표 {len(rows)}줄 · 원장 경조 적요 줄 {len(led)}")
print("대조 결과: 다름", bad)
