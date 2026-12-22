# 'wehago_paystmt_sheet_axtax' 를 '…지급명세서 수정.xlsx' 로 돌림 (원본 스크립트는 안 고침). 인자는 그대로 넘김.
import sys
sys.path.insert(0, r"C:\hometax-axtax")
import wehago_paystmt_sheet_axtax as m
m.XLSX = m.XLSX.replace("지급명세서.xlsx", "지급명세서 수정.xlsx")
assert m.XLSX.endswith("지급명세서 수정.xlsx"), m.XLSX
print("엑셀:", m.XLSX, flush=True)
m.main()
