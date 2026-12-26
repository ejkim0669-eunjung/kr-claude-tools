# 고칠 칸 미리보기 엑셀 (원본 안 고침). 바꿀 값은 전부 값\*.json(위하고)에서 가져옴
import sys, os, json
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
import wehago_paystmt_year_check_axtax as W
v = openpyxl.load_workbook(W.XLSX, data_only=True); f = openpyxl.load_workbook(W.XLSX)
J = lambda k: json.load(open(os.path.join(W.OUT, v.worksheets[k - 1].title.strip() + ".json"), encoding="utf-8"))
P = lambda k, m, t: J(k)["근로"]["월"][str(m)][t]
Q = lambda k, sec, ym, t: J(k)["그외"][sec][f"2026{ym:02d}"][t]
A, B = [], []
H = "위하고 두 화면의 인원이 같음"
for k, m, c in ((9, 3, "C8"), (14, 9, "C15"), (14, 10, "C16"), (17, 10, "C16"), (22, 6, "C11"), (26, 2, "C7"), (26, 7, "C13"), (31, 11, "C17"), (38, 9, "C15"), (38, 10, "C16"), (38, 11, "C17"), (42, 9, "C15")):
    A.append((k, "근로", m, c, "인원", P(k, m, "인원"), H))
A += [(k, "사업", m, c, "인원", Q(k, "사업", y, "인원"), n) for k, m, c, y, n in ((27, 7, "C49", 7, "위하고 지급 인원"), (27, 10, "C52", 10, "위하고 지급 인원"), (32, 5, "C46", 6, "위하고 6월 지급분"), (42, 7, "C49", 7, "위하고 9줄 중 한 사람이 두 번 → 8명"))]
A += [(32, "사업", 10, c, t, Q(32, "사업", 11, t), "빈칸, 위하고 11월 지급분") for c, t in (("C52", "인원"), ("D52", "금액"), ("G52", "소득세"), ("H52", "주민세"))]
A += [(41, "근로", 12, c, t, P(41, 12, t), "빈칸 (비과세·급여는 이미 적혀 있고 위하고와 같음)") for c, t in (("C18", "인원"), ("G18", "소득세"), ("H18", "주민세"))]
A += [(38, "근로", 12, c, t, P(38, 12, t), "빈칸") for c, t in (("C18", "인원"), ("D18", "총지급"), ("G18", "소득세"), ("H18", "주민세"))]
A.append((38, "근로", 12, "F18", "급여", "=SUM(D18-E18)", "다른 달과 같은 수식"))
A += [(31, "퇴직", 9, c, "옮김", None, "10월 줄로 옮기고 비움") for c in ("K33", "L33", "M33", "N33")]
A += [(31, "퇴직", 10, c, t, Q(31, "퇴직", 10, t), "위하고 지급월 10월, 세액은 머리글 열에 맞춤") for c, t in (("K34", "인원"), ("L34", "금액"), ("N34", "소득세"), ("O34", "주민세"))]
A += [(40, "기타", 4, c, "옮김", None, "5월 줄로 옮기고 비움") for c in ("J45", "K45", "L45", "M45")]
A += [(40, "기타", 5, c, t, Q(40, "기타", 5, t), "위하고 지급월 5월") for c, t in (("J46", "인원"), ("K46", "금액"), ("L46", "소득세"), ("M46", "주민세"))]
A += [(31, "합계 수식", "계", "F19", "비과세(미제출)", "=SUM(F13:F18)", "수식 없음"), (31, "합계 수식", "합계", "F20", "비과세(미제출)", "=F12+F19", "수식 없음"),
      (31, "합계 수식", "계", "M19", "중도퇴사 비과세", "=SUM(M13:M18)", "수식 없음"), (31, "합계 수식", "합계", "M20", "중도퇴사 비과세", "=M12+M19", "수식 없음"),
      (35, "합계 수식", "계", "C19", "인원", "=SUM(C12:C18)", "옆 금액 열과 같은 모양으로(6월 포함)"), (35, "합계 수식", "합계", "C20", "인원", "=SUM(C11+C19)", "1~5월 계가 빠져 있음"),
      (41, "합계 수식", "합계", "C39", "인원", "=SUM(C31+C38)", "소계까지 두 번 더함")]
B += [(6, "퇴직", 3, "J27", "인원", Q(6, "퇴직", 3, "인원"), "금액은 같음. 엑셀 3명 / 위하고 1명 — 실제 퇴직자 수 확인"),
      (33, "근로", 12, "C18", "인원", None, "위하고에 12월 급여가 아직 없음 — 급여 입력 뒤 맞추기"),
      (35, "근로", 6, "C12", "인원", P(35, 6, "인원"), "중도퇴사 1명을 옆 칸에 따로 적어 더하면 위하고와 같음 — 그대로 둬도 됨"),
      (38, "근로", 12, "E18", "비과세", P(38, 12, "비과세"), "비과세 나눔은 위하고와 달라도 두기로 한 곳 — 넣을 금액 확인(오른쪽은 위하고 값)")]
for m, r1, r2 in ((7, 32, 50), (8, 33, 51)):
    n = "위하고는 일용, 엑셀은 사업 — 어느 소득이 맞는지 확인. 일용이 맞으면 이 값으로"
    B += [(37, "일용", m, f"C{r1}", "인원", Q(37, "일용", m, "인원"), n), (37, "일용", m, f"D{r1}", "금액", Q(37, "일용", m, "금액"), n), (37, "사업", m, f"C{r2}", "인원", None, n), (37, "사업", m, f"D{r2}", "금액", None, n)]
wb = openpyxl.Workbook(); wb.remove(wb.active)
for name, L in (("고칠 칸", A), ("확인 필요", B)):
    s = wb.create_sheet(name); s.append(["시트", "거래처", "구역", "월", "칸", "항목", "지금 값", "지금 수식", "바꿀 값", "근거" if L is A else "확인할 것"])
    for k, sec, m, c, t, new, why in sorted(L, key=lambda x: x[0]):
        cur, fx = v.worksheets[k - 1][c].value, f.worksheets[k - 1][c].value
        isf = isinstance(fx, str) and fx.startswith("=")
        assert L is B or not isf or str(new).startswith("="), (k, c, "수식 칸에 숫자를 쓰려 함")
        assert L is B or (cur or None) != new or new is None, (k, c, "이미 같음")
        s.append([k, v.worksheets[k - 1].title, sec, m, c, t, cur, fx if isf else None, "(비움)" if new is None else new, why])
        for c_ in s[s.max_row]:
            if c_.data_type == "f": c_.data_type = "s"      # 수식을 글자로 보이게
    for i, w in enumerate((6, 24, 11, 7, 7, 16, 15, 20, 18, 62), 1): s.column_dimensions[chr(64 + i)].width = w
    for c in s[1]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDDDDD")
    for r in s.iter_rows(min_row=2):
        r[6].number_format = r[8].number_format = "#,##0"; r[8].fill = PatternFill("solid", fgColor="FFF2CC"); r[8].alignment = Alignment(horizontal="right")
    s.freeze_panes = "C2"; s.auto_filter.ref = s.dimensions; print(name, len(L), "칸")
wb.save(sys.argv[1]); print("저장", sys.argv[1])
