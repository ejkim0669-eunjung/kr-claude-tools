# 케이엔태경 지방세 과세증명(2026, 16건) ↔ 위하고 2026 일반전표 대조(읽기만) — 2026-12-16
import json, sys
sys.stdout.reconfigure(encoding="utf-8")
# (번호, 세목, 납부일 or 체납, 소계, 구성 세액들)
T = [(1,"등록면허세(토지형질변경 수시)","0227",27000,[27000]),
 (2,"지방소득세 25.12귀속","0110",30270,[30270]),
 (3,"등록면허세(토지형질변경 신고)","0115",27000,[27000]),
 (4,"취득세 건물신축(취득·교육·농특)","0206",35708000,[31640000,1808000,2260000]),
 (5,"등록면허세 말소","0212",21600,[18000,3600]),
 (6,"등록면허세 증축","0306",9000,[9000]),
 (7,"등록면허세 공작물축조","0909",9000,[9000]),
 (8,"등록면허세 변경","0409",43200,[36000,7200]),
 (9,"지역자원시설세 지하수(7월)","0909",2720,[2720]),
 (10,"지방소득세 26.06귀속","0710",93710,[93710]),
 (11,"재산세 건축물","0909",2217950,[1563940,453510,200500]),
 (12,"재산세 지하수시설","0909",20700,[18350,2350]),
 (13,"재산세 토지(체납)",None,15291380,[13314440,1976940]),
 (14,"주민세 사업소분","1130",55000,[50000,5000]),
 (15,"지역자원시설세 지하수(10월, 체납)",None,14720,[14720]),
 (16,"취득세 지하수시설","1023",185360,[171000,14360])]
assert sum(t[3] for t in T) == 53756610 and all(sum(t[4]) == t[3] for t in T)
rows = json.load(open("일반전표_2026.json", encoding="utf-8"))
amt = lambda r: int(float(r.get("mn_bungae1") or 0)) or int(float(r.get("mn_bungae2") or 0))
out = []
for n, name, day, tot, parts in T:
    hits = [r for r in rows if amt(r) in {tot, *parts}]
    exact = [r for r in hits if day and str(r["da_date"])[-4:] == day]
    st = "있음(날짜같음)" if exact else ("금액만 있음(날짜다름)" if hits else "없음")
    out.append(f"{n}. {name} | 납부 {day or '체납'} | 소계 {tot:,} | {st}")
    for r in (exact or hits)[:6]:
        out.append(f"     {r['da_date']} {r['no_acct']} {r['ty_gubn']} {r['cd_acctit']} {r['nm_acctit']} {amt(r):,} {r['nm_trade'] or ''} / {r['nm_remark'] or ''}")
open("대조결과.txt", "w", encoding="utf-8").write("\n".join(out))
print("\n".join(l for l in out if not l.startswith("     ")))
