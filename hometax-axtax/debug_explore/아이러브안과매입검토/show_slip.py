# -*- coding: utf-8 -*-
"""아이러브안과 매입 검토 줄을 위하고 매입매출전표(SABK0103)에서 하나씩 띄워 보여 줌 (2026-12-19, 일회용, ★읽기만).

  python -I show_slip.py 매입매출장.xlsx 행번호      → 그 달 조회 후 그 줄을 골라(분개가 아래 표에 보임) 멈춤
  python -I show_slip.py 매입매출장.xlsx --keys 9     → 9월 응답 칸 이름만 출력(조사용)

화면 열기·기간 조회는 ilove_slip_axtax.py 의 open_screen·query 를 그대로 씀. 칸은 누르기만 하고 입력하지 않음(Esc 금지).
"""
import os, re, sys
import openpyxl
from playwright.sync_api import sync_playwright
sys.path.insert(0, r"C:\hometax-axtax")
from ilove_slip_axtax import open_screen, query, CDP, G

DATE, ITEM, SUPPLY = 1, 5, 8     # 매입매출장 B 전표일자 · F 품명 · I 합계 (0부터) — 응답 mn_won 은 비어 있어 합계(mn_sum)로 맞춤


def key(s):
    return re.sub(r"\s", "", str(s or ""))


def main():
    src, arg = sys.argv[1], sys.argv[2]
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(CDP).contexts[0]
        sa, _ = open_screen(ctx)
        sa.bring_to_front()
        if arg == "--keys":
            rows, _ = query(sa, int(sys.argv[3]))
            print(sorted(rows[0].keys()))
            return
        ws = openpyxl.load_workbook(src, read_only=True).active
        v = next(ws.iter_rows(min_row=int(arg), max_row=int(arg), values_only=True))
        y, m, d = map(int, str(v[DATE]).split("-"))
        rows, _ = query(sa, m)
        want = int(float(v[SUPPLY]))
        hit = [i for i, r in enumerate(rows)
               if str(r.get("da_date") or "").replace("-", "")[-2:] == f"{d:02d}"
               and int(float(r.get("mn_sum") or 0)) == want
               and key(r.get("nm_good"))[:6] == key(v[ITEM])[:6]]
        if len(hit) != 1:
            for r in rows[:3] + [r for r in rows if key(r.get("nm_good"))[:4] == key(v[ITEM])[:4]][:5]:
                print(r.get("da_date"), r.get("day"), r.get("mn_won"), r.get("nm_good"))
            raise SystemExit(f"{arg}행과 맞는 전표가 {len(hit)}줄 — 정확히 1줄이 아니라 멈춤")
        sa.mouse.click(320, 265); sa.wait_for_timeout(500)     # 위 표 활성(누르기만)
        sa.evaluate(f"()=>{{const g={G};g.setTopItem(Math.max(0,{hit[0]}-3));g.setCurrent({{itemIndex:{hit[0]},fieldName:'nm_good'}})}}")
        sa.wait_for_timeout(1500)
        got = sa.evaluate(f"()=>{{const g={G},c=g.getCurrent(),d=g.getDataProvider();"
                          f"return [c.itemIndex,d.getValue(c.dataRow,'nm_good'),d.getValue(c.dataRow,'nm_trade')]}}")
        if got[0] != hit[0] or got[1] != rows[hit[0]]["nm_good"]:
            raise SystemExit(f"화면에 골라진 줄이 다름 {got} — 멈춤")
        print("화면 확인:", got[1], "/", got[2])
        print(f"{arg}행 → {m}월 목록 {hit[0] + 1}번째 줄 선택함 ({len(rows)}줄 중). 아래 표에 분개가 보임")


if __name__ == "__main__":
    main()
