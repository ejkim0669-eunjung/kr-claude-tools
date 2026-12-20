# -*- coding: utf-8 -*-
"""wehago_journal_entry_axtax.py 를 그대로 쓰되, 거래처 칸이 비어야 하는 줄에 자동완성 거래처가 끌려오면
코드·이름 칸을 편집칸에서 지운 뒤 계속한다 (2026-12-19 아이러브안과 11/30 — 마지막 줄 '한화생명 연금' 이 끌려옴).
비워지지 않으면 금액 넣기 전(=저장 전)에 멈춘다. 인자는 원래 스크립트와 같음.
  python -I journal_no_trade.py 입력표.xlsx --firm 상호 [--apply]"""
import sys
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_journal_entry_axtax as J

_edit = J.W.edit


def edit(sa, i, col, old, new):
    _edit(sa, i, col, old, new)
    if col != "cd_acctit":
        return
    got = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
    if not str(got.get("cd_trade") or "").strip():
        return
    print(f"  자동완성 거래처 '{got.get('nm_trade')}' → 비움")
    for c in ("cd_trade", "nm_trade"):   # Delete 키는 안 먹음 — 편집칸 열어 지우고 Enter(코드·이름 따로, 2026-12-19 시험)
        sa.evaluate(f"() => {{ const g = Grids.getActiveGrid(); g.setFocus(); g.setCurrent({{dataRow: {i}, column: '{c}'}}); g.showEditor(); }}")
        sa.wait_for_timeout(700)
        sa.evaluate("() => document.activeElement.select && document.activeElement.select()")
        sa.keyboard.press("Backspace"); sa.wait_for_timeout(800); sa.keyboard.press("Enter"); sa.wait_for_timeout(2000)
        if sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").count():
            raise J.Stop("거래처 비우는 중 창이 뜸 — 저장 전 멈춤")
    t = sa.evaluate(f"() => Grids.getActiveGrid().getDataProvider().getJsonRow({i})")
    if str(t.get("cd_trade") or "").strip() or str(t.get("nm_trade") or "").strip():   # 비운 코드는 공백 10칸으로 남음
        raise J.Stop(f"거래처가 안 비워짐 ({t.get('cd_trade')} {t.get('nm_trade')}) — 저장 전 멈춤")


J.W.edit = edit
try:
    J.main()
except J.Stop as e:
    print(f"멈춤 — {e}"); sys.exit(1)
