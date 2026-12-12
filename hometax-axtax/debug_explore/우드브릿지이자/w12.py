exec(open(os.path.join(HERE,"lib.py"),encoding="utf-8").read())
import json
VALS = """() => [...document.querySelectorAll('div[tabindex="0"]')].filter(e=>{const b=e.getBoundingClientRect();return b.top>170&&b.top<210&&b.width>0}).map(e=>e.innerText.trim())"""
# 귀속 시작 → 11 (끝 자동), 지급 시작 → 11 (끝 자동). 목록 항목은 화면 좌표(dpr 1.25)로
sa.mouse.click(202,189); sa.wait_for_timeout(1000); sa.mouse.click(175,454); sa.wait_for_timeout(800)
sa.mouse.click(574,189); sa.wait_for_timeout(1000); sa.mouse.click(547,454); sa.wait_for_timeout(800)
v = sa.evaluate(VALS); print(v)
if v != ['2026','11']*4: raise SystemExit("기간 안 맞음")
sa.get_by_role("button", name="조회", exact=True).click(); sa.wait_for_timeout(3000)
d = sa.locator(".WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible").filter(has_text="저장된 데이터를 불러오시겠습니까")
print("저장본 창:", d.count())
if d.count()!=1: raise SystemExit("저장본 창 없음 — 저장 안 된 것")
with sa.expect_response(lambda r: r.url.split("?")[0].rstrip("/").endswith("swta0101"), timeout=30000) as rr:
    d.get_by_role("button", name="확인", exact=True).click()
j = rr.value.json(); sa.wait_for_timeout(2500)
json.dump(j, open(os.path.join(HERE,"s0103","신고서_저장본_202611.json"),"w",encoding="utf-8"), ensure_ascii=False, indent=1)
rows_ = {x['cd_srctax']:x for x in j['grp1'] if x.get('num_incompay') or x.get('am_totincom') or x.get('am_incomrtntax')}
print("값 있는 줄:", list(rows_))
for c in ('A80','A99'):
    x = rows_.get(c, {})
    print(c, "인원", x.get('num_incompay'), "/ 총지급 같음", x.get('am_totincom')==27586200, "/ 소득세등 같음", x.get('am_incomrtntax')==6896550, "/ 납부 같음", x.get('am_incomaddtax')==6896550)
print("창:", dlg())
