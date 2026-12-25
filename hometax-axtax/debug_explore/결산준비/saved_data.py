# -*- coding: utf-8 -*-
"""엑셀·위하고 안 엶: 이미 읽어 둔 자료로 자료\\<상호>\\ tb_2026.json·ledger_pl_2026.json 만들기(크롬이 바쁠 때).
  AX_FIRM=도화구조 python -I saved_data.py 15     # 15 = 김은정 담당거래처 명단번호
시산표 = 이익비교\\자료\\NNN.json(wehago_profit_up --read), 원장 = 장부점검\\자료\\NNN.json 일반전표(wehago_book_check --read).
813·517·817·960 전표 합 = 시산표 잔액이 아니면 멈춤(그때는 settlement_prep_axtax.py 로 새로 읽기). 고정자산대장은 없음 → 설정 cars·cars_src."""
import sys, os, json, datetime
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE); import cfg
sys.stdout.reconfigure(encoding="utf-8")
rd = lambda d: json.load(open(os.path.join(HERE, "..", d, "자료", f"{int(sys.argv[1]):03d}.json"), encoding="utf-8"))
t, b = rd("이익비교"), rd("장부점검")
assert t["biz"] == b["biz"] == cfg.CONF["biz"], "사업자번호 다름 — 명단번호 확인"
assert t["gisu"] == ["20260101", "20261231"], "2026 기수 아님"
TB = {r["cd_acctit"][:3]: float(r.get("llp") or 0) - float(r.get("rrp") or 0) for r in t["tb"]["main_rows"] if r.get("cd_acctit")}
L = {}
for c in ("813", "517", "817", "960"):
    R = [{"da_date": r["da_date"], "nm_remark": r["nm_remark"], "nm_trade": r["nm_trade"], "mn_bungae_cha": (r["mn_bungae1"] or 0) - (r["mn_bungae2"] or 0)}
         for r in b["gl"] if r["cd_acctit"][:3] == c]
    assert sum(r["mn_bungae_cha"] for r in R) == TB.get(c, 0), f"{c} 전표 합 ≠ 시산표 — 새로 읽기"
    if R: L[c + "00"] = {"nm": c, "cnt": len(R), "rows": R}
cfg.save("tb_2026.json", t["tb"]); cfg.save("ledger_pl_2026.json", L)
ts = datetime.datetime.strptime(b["read"], "%Y-%m-%d %H:%M").timestamp(); os.utime(cfg.p("ledger_pl_2026.json"), (ts, ts))   # 준비상황의 '읽음' 날짜
print("시산표", t["read"], "· 전표", b["read"], "· 원장 줄", {k: v["cnt"] for k, v in L.items()}, "· 합계 = 시산표")
