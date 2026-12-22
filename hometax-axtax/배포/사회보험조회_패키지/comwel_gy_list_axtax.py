# -*- coding: utf-8 -*-
"""고용산재 토탈서비스 — 고용보험 당월보험료·지원금 엑셀, 사회보험 조회명단 전체·연월 지정.
comwel_gy_axtax.py 를 고치지 않고 소스의 YEAR·MONTH·FIRMS·SAVE_BASE 값만 바꿔 실행(subsidy_by_list 와 같은 방식).
사람: 9333 크롬에서 고용산재 토탈서비스 로그인 → 부과고지 보험료 조회(20209) 화면. 그 뒤는 자동.
사용: python -I comwel_gy_list_axtax.py 2026-12 [1,24] [--redo]
저장: 바탕화면\\사회보험_YYYY년M월\\<명단 상호>\\ (건강·연금과 같은 폴더)
"""
import os, re, sys, ast
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
LIST = os.path.join(HERE, "사회보험 조회명단.xlsx")
COL_GY = 5               # 명단 '고용보험' 칸 — 표시 있으면 제외
EXCLUDE = ("플레이모도",)  # 사용자 지정 2026-12-21
key = lambda s: str(s).replace(" ", "")
# 고용보험 가입 안 됨(사용자 확인 2026-12-21, 사업장 정보조회에도 없음) — 조회 실패 기다리는 시간 아낌
NOT_IN_GY = {"4898802946": "케이엔태경이엔씨", "1418114221": "한신소망사랑", "2063067848": "유비컴퍼니", "5598603954": "송평", "2152125291": "베리포커스드", "3458601380": "비엠홀딩스", "3541403314": "폴라멜로"}

ym = sys.argv[1] if len(sys.argv) > 1 else ""
assert re.fullmatch(r"\d{4}-\d{2}", ym), "사용: comwel_gy_list_axtax.py YYYY-MM"
year, month = ym.split("-")
only = {int(x) for a in sys.argv[2:] if not a.startswith("--") for x in a.split(",") if x.strip()}  # 예: 1,24 (명단 번호)
REDO = "--redo" in sys.argv  # 이미 받은 곳도 다시(기본은 건너뜀 — 재실행 시간 단축)
save = os.path.join(os.path.join(os.path.expanduser("~"), "Desktop"), f"사회보험_{year}년{int(month)}월")

path = os.path.join(HERE, "comwel_gy_axtax.py")
src = open(path, encoding="utf-8").read()
# 원본은 setValue('2026 년')·setValue('12 월')(글자)로 넣어 부과월이 안 바뀌고 01월로 조회됨(2026-12-21 확인) — 값('2026','12')으로 넣는다
for a, b in (("setValue('{YEAR} 년')", "setValue('{YEAR}')"), ("setValue('{MONTH} 월')", "setValue('{MONTH}')")):
    assert src.count(a) == 1, f"comwel_gy_axtax 모양이 바뀜: {a}"
    src = src.replace(a, b)
# 조회 직후 화면의 부과년월이 맞는지 확인하고, 틀리면 그 사업장은 저장하지 않고 건너뛴다
a = "        close_samu_popup(comwel)\n"
assert src.count(a) == 1, "comwel_gy_axtax 모양이 바뀜: close_samu_popup"
src = src.replace(a, a + """        _ym = comwel.evaluate("() => $w.getComponentById('mf_wfm_content_comYear').getValue() + $w.getComponentById('mf_wfm_content_comMM').getValue()")
        if _ym != YEAR + MONTH:
            print(f"  부과년월 {_ym} ≠ {YEAR}{MONTH} — 건너뜀")
            skip_count += 1
            continue
""")
# ★조회가 실패해도 화면에 앞 회사 자료가 남아 그대로 저장되던 문제(2026-12-21 확인: 이웃 회사끼리 같은 파일) —
#   조회 전에 사업장명 칸을 비우고, 조회 뒤 그 칸이 채워질 때까지(최대 15초) 기다린다. 안 채워지면 원본의 '조회 실패'로 건너뜀.
a = "        comwel.evaluate(\"document.getElementById('mf_wfm_content_btnSearch').click()\")\n        time.sleep(5)\n"
assert src.count(a) == 1, "comwel_gy_axtax 모양이 바뀜: 조회 버튼"
src = src.replace(a, """        comwel.evaluate("() => { try { $w.getComponentById('mf_wfm_content_edtSaeopjangNm').setValue(''); } catch(e) {} const e=document.getElementById('mf_wfm_content_edtSaeopjangNm'); if (e) e.value=''; }")
        comwel.evaluate("document.getElementById('mf_wfm_content_btnSearch').click()")
        for _t in range(15):
            comwel.wait_for_timeout(1000)
            if _t >= 2 and comwel.evaluate("(document.getElementById('mf_wfm_content_edtSaeopjangNm')||{}).value||''"):
                break
""")
# 조회된 사업장명이 명단 상호와 다르면(관리번호 짐작이 틀린 경우) 저장하지 않는다
a = "        print(f\"  사업장명: {sjnm}\")\n"
assert src.count(a) == 1, "comwel_gy_axtax 모양이 바뀜: 사업장명"
src = src.replace(a, a + """        _n = lambda s: __import__("re").sub(r"[\\s()（）]|주식회사|\\(주\\)|（주）|\\(재\\)|（재）|[A-Za-z.]", "", s or "")
        if not (_n(sjnm) and (_n(sjnm) in _n(firm["name"]) or _n(firm["name"]) in _n(sjnm))):
            print(f"  사업장명 불일치(명단: {firm[\x27name\x27]}) — 건너뜀")
            skip_count += 1
            continue
""")
tree = ast.parse(src)
old = next(ast.literal_eval(n.value) for n in tree.body
           if isinstance(n, ast.Assign) and getattr(n.targets[0], "id", "") == "FIRMS")

firms = []
for i, r in enumerate(openpyxl.load_workbook(LIST, data_only=True).active.iter_rows(min_row=2, values_only=True), 1):
    if not r[1] or (only and i not in only):
        continue
    name, biz = str(r[1]).strip(), re.sub(r"\D", "", str(r[2] or ""))
    if any(x in name for x in EXCLUDE):
        print(f"[명단 {i}번] 제외(플레이모도)"); continue
    # 고용보험 칸 표시(X·이름X)는 거르지 않는다 — 사용자 지정 2026-12-21 "명단에 있는 모든 곳"
    hit = [f for f in old if key(name) in key(f["name"]) or key(f["name"]) in key(name)]
    if biz in NOT_IN_GY:
        print(f"[명단 {i}번] 고용보험 가입 안 됨 — 건너뜀"); continue
    d = os.path.join(save, name)
    if not REDO and os.path.isdir(d) and any(x.startswith("당월보험료") for x in os.listdir(d)):
        print(f"[명단 {i}번] 이미 저장됨 — 건너뜀"); continue
    if len(hit) == 1:
        firms.append({"name": name, "mgr": hit[0]["mgr"]})   # 폴더 이름은 명단 상호로
    elif not hit and len(biz) == 10:
        # shortcut: 관리번호=사업자번호+'0' 은 짐작(subsidy_by_list 와 같음), 조회가 안 되면 그 곳만 '조회 실패'
        firms.append({"name": name, "mgr": biz + "0"})
    else:
        print(f"[명단 {i}번] 대조 불가(일치 {len(hit)}건) — 건너뜀")

new = {"YEAR": year, "MONTH": month, "FIRMS": firms, "SAVE_BASE": save}
n = 0
for node in tree.body:
    if isinstance(node, ast.Assign) and getattr(node.targets[0], "id", "") in new:
        node.value = ast.parse(repr(new[node.targets[0].id]), mode="eval").body; n += 1
assert n == 4, "comwel_gy_axtax 상수 모양이 바뀜"
print(f"[고용보험] {ym} 대상 {len(firms)}곳 → {save}", flush=True)
exec(compile(ast.fix_missing_locations(tree), path, "exec"), {"__name__": "__main__", "__file__": path})
