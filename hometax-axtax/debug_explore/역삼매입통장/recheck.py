"""재점검(읽기만): 새로 읽은 saac0103·ledger(역삼매출부서)·card·cash·bank·led 로 판단을 처음부터 다시. 계획 파일은 안 씀(무엇이 이번 전송분인지 키만)."""
import json, collections, re, sys
sys.stdout.reconfigure(encoding="utf-8"); C = collections.Counter; won = lambda v: int(float(v or 0))
S = r"C:\hometax-axtax\debug_explore\역삼매출부서" + "\\"; H = r"C:\hometax-axtax\debug_explore\역삼매입통장" + "\\"
J = lambda f: json.load(open(f, encoding="utf-8")); z = lambda v: str(v or "").strip().zfill(10); dep = lambda r: (r.get("cd_dept") or "").strip().zfill(8) if (r.get("cd_dept") or "").strip() else ""
L = J(S + "ledger.json"); A = [dict(r, a=a) for a, R in L.items() for r in R if r.get("da_date_all")]
print("== 매출"); inv = J(S + "saac0103.json"); print("상태", C(r["ty_jungstat"] for r in inv), "11~12월 미전송", sum(r["ty_jungstat"] != "2" for r in inv if r["da_sbook"] >= "202611"))
sale = [r for r in A if won(r.get("mn_bungae_cha")) and str(r.get("ty_mth2") or "") not in ("", "0", "None")]
want = C((r["da_sbook"], z(r["cd_trade"]), won(r["mn_total"])) for r in inv if r["da_sbook"][:6] == "202612"); have = C((str(r["da_date_all"]), z(r["cd_trade"]), won(r["mn_bungae_cha"])) for r in sale if str(r["da_date_all"])[:6] == "202612")
print("12월 세금계산서", sum(want.values()), "원장", sum(have.values()), "차이", want - have, have - want)
for r in sale:
    if str(r["da_date_all"])[:6] != "202612": continue
    p = [(x["a"], dep(x)) for x in sale if z(x["cd_trade"]) == z(r["cd_trade"]) and str(x["da_date_all"])[:6] in ("202610", "202611")]
    if not dep(r) or not p or set(p) != {(r["a"], dep(r))}: print("  볼 것", r["da_date_all"], r["nm_trade"], r["nm_remark"], r["a"], r.get("nm_dept"), "이전", C(p))
print("부서 빈 외상매출금 줄(차·대)", [(r["da_date_all"], r["a"], r["nm_trade"]) for r in A if r["a"] in ("108", "112") and not dep(r) and won(r.get("mn_bungae_cha")) + won(r.get("mn_bungae_dae"))])
print("입금 계정·부서가 그 거래처 매출과 다른 12월 줄", [(r["da_date_all"], r["nm_trade"], r["a"], r["nm_dept"]) for r in A if won(r.get("mn_bungae_dae")) and str(r["da_date_all"]) >= "20261201" and r["a"] in ("108", "112") and (r["a"], dep(r)) not in {(x["a"], dep(x)) for x in sale if z(x["cd_trade"]) == z(r["cd_trade"])}])
print("== 카드"); R = J(H + "card.json"); PK = J(H + "plan_card.json"); led = J(H + "led.json"); k = lambda r: re.sub(r"\D", "", r.get("bisocial_no") or "") or r["nm_trade"].strip(); key = lambda r: f"{r['da_sbook']}-{r['sq_sbook']}"
print("상태", C(r["ty_jungstat"] for r in R)); ok = C()
for r in R:
    if key(r) not in PK: continue
    old = [x for x in R if key(x) not in PK and k(x) == k(r)]; now = (r["ty_mth2"], r["cd_acctit_cha"]); f = C((x["ty_mth2"], x["cd_acctit_cha"]) for x in old)
    last = max(old, key=lambda x: x["da_sbook"]) if old else None
    s = "이력없음" if not old else "모든 이력과 같음" if set(f) == {now} else "이력 섞임"; ok[s] += 1
    if s != "모든 이력과 같음": print("  ", s, r["da_sbook"], r["nm_trade"][:20], (r.get("bizcate") or "")[:14], now, r["nm_acctit_cha"], dict(f), "카드", r["cd_ctrade"][-4:])
    if r["ty_mth2"] == "57" and (not won(r["mn_vat"]) or r["_biz"] in ("간이", "면세")): print("   ★공제 불가", r["nm_trade"])
print(ok, "대변", C(r["cd_acctit_dae"] for r in R if key(r) in PK), "품명≠거래처", sum(r["nm_remark"].strip() != r["nm_trade"].strip() for r in R if key(r) in PK))
print("== 이전 달 줄 중 업종과 안 맞는 것(이번 전송분 아님)", [(r["da_sbook"], r["nm_trade"][:14], r["ty_mth2"], r["nm_acctit_cha"]) for r in R if key(r) not in PK and ("(제)" in r["nm_acctit_cha"] or "주유소" in r["nm_trade"] + (r.get("bizcate") or "") and r["cd_acctit_cha"] != "82200" or "우리카드" in r["nm_trade"] and r["cd_acctit_cha"] != "82200")])
print("== 이중: 같은 날 같은 금액 비용(원장)"); cr = C((str(r["da_date_all"]), won(r["mn_bungae_dae"])) for r in led["26200"] if won(r["mn_bungae_dae"])); cc = C((r["da_sbook"], won(r["mn_total"])) for f in ("card", "cash") for r in J(H + f + ".json") if r["ty_jungstat"] == "2")
print("  미지급비용 대변이 카드·현금 줄보다 많은 것(10/30~)", {q: (n, cc[q]) for q, n in cr.items() if q in cc and n > cc[q] and q[0] >= "20261030"})
print("== 현금·통장", C(r["ty_jungstat"] for r in J(H + "cash.json")), C(str(r["ty_jungstat"]) for r in J(H + "bank.json")))
B = J(H + "bank.json"); print("통장 12월 코드 없음", [(r["da_sbook"], r["nm_good"], r["nm_sang_acctit"]) for r in B if r["da_sbook"][:6] == "202612" and r["ty_jungstat"] == "2" and not r["cd_trade"].strip()])
print("통장 제외 3줄", [(r["da_sbook"], r["nm_good"], r["nm_sang_acctit"], r["nm_trade"]) for r in B if str(r["ty_jungstat"]) == "3"])
