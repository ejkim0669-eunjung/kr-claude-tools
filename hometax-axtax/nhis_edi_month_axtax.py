# -*- coding: utf-8 -*-
"""건강보험 EDI 가입자고지내역서 PDF - 고지월 지정 + 바탕화면 새 폴더 저장.
nhis_edi_axtax.py 를 고치지 않고 감싼다(지금 웹EDI에 선택된 사업장 1곳).
사용: python -I nhis_edi_month_axtax.py 2026-12
저장: 바탕화면\\건강보험_2026년12월\\<상호>\\건강보험개인별내역_<상호>_2026년12월.pdf
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # -I 는 스크립트 폴더를 빼므로
import nhis_edi_axtax as m

ym = sys.argv[1] if len(sys.argv) > 1 else ""
assert len(ym) == 7 and ym[4] == "-", "사용: nhis_edi_month_axtax.py YYYY-MM"
goji = ym.replace("-", "")  # GOJI_YYYYMM 형식
m.SAVE_BASE = os.path.join(r"C:\Users\admin\Desktop", f"건강보험_{ym[:4]}년{int(ym[5:])}월")
_orig = m.find_doc
m.find_doc = lambda nxa, docid, target_month=None: _orig(nxa, docid, goji)  # 그 달 없으면 '문서 없음'으로 멈춤
print(f"고지월 {goji} → {m.SAVE_BASE}")
m.main()
