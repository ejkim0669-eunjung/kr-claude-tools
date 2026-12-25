# -*- coding: utf-8 -*-
r"""트레이드콤코리아 외화통장 원화 적용 엑셀 — 강차장 양식(JPY·USD 시트, 읽기만) → 바탕화면 정리본 (화면지도 섹션 65).

python -I tradecom_fx_krw_axtax.py      요약 + 엔화(JPY) + 달러(USD) 시트. 입금 = 외화×그날 환율, 출금 = 외화×이동평균환율(양식과 같은 계산, 수식으로).
저장 뒤 양식의 외화·원화 잔액과 줄마다 대조, 환율은 서울외국환중개와 대조(다르면 알려만 주고 양식 값을 그대로 씀).
"""
import os, sys, re, tempfile, time, urllib.request
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from tradecom_fx_jpy_axtax import FORM, to_xlsx, num, Stop
from axtax_common import DESKTOP, excel_batch

# 시트 → (제목, 메모·입금·환율·출금·외화잔액·원화잔액 칸, 환율 고시 단위, 외화 표시)
CUR = {"JPY": ("엔화(JPY)", (3, 4, 5, 6, 8, 10), 100, "#,##0"),
       "USD": ("달러(USD)", (None, 3, 4, 5, 7, 9), 1, "#,##0.00")}
HEAD = ["거래일시", "내용", "메모", "입금(외화)", "적용환율(원/1단위)", "입금 원화", "출금(외화)", "이동평균환율", "출금 원화", "외화 잔액", "원화 잔액"]
WON = "#,##0;[Red]-#,##0"
FIRST = 5  # 정리본 첫 거래 줄 (4행 = 시작 잔액)


def read_form(ws, cols):
    memo, inn, rate, out, bal, won = cols
    rows = []
    for r in range(4, min(ws.max_row, 2000) + 1):
        a = str(ws.cell(r, 1).value or "").strip()
        i, o = num(ws.cell(r, inn).value), num(ws.cell(r, out).value)
        if not re.match(r"20\d\d\.\d\d\.\d\d", a):
            if i or o:
                raise Stop(f"{ws.title} {r}행: 날짜 없이 금액이 있음")
            continue
        rows.append(dict(r=r, dt=a, name=str(ws.cell(r, 2).value or "").strip(), memo=str(ws.cell(r, memo).value or "").strip() if memo else "",
                         inn=i, rate=num(ws.cell(r, rate).value), out=o, bal=num(ws.cell(r, bal).value), won=num(ws.cell(r, won).value)))
    if not rows or num(ws.cell(3, bal).value):
        raise Stop(f"{ws.title}: 거래가 없거나 시작 잔액이 0 이 아님")
    if any(x["inn"] and not x["rate"] for x in rows):
        raise Stop(f"{ws.title}: 환율 없는 입금 줄")
    return rows


def smbs(cur, days):
    a, b = (f"{d[:4]}-{d[4:6]}-{d[6:]}" for d in (min(days), max(days)))
    u = f"http://www.smbs.biz/ExRate/StdExRate_xml.jsp?arr_value={cur}_{a}_{b}"
    t = urllib.request.urlopen(urllib.request.Request(u, headers={"User-Agent": "Mozilla/5.0"}), timeout=30).read().decode("euc-kr", "replace")
    return {"20" + d.replace(".", ""): float(v) for d, v in re.findall(r"label='(\d\d\.\d\d\.\d\d)' value='([\d.]+)'", t)}


def style(ws, widths, head_row):
    ws["A1"].font = Font(bold=True, size=14)
    line = Border(*[Side(style="thin", color="BFBFBF")] * 4)
    for row in ws.iter_rows(min_row=head_row, max_col=len(widths)):
        for c in row:
            c.border = line
    for c in ws[head_row]:
        c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for k, w in enumerate(widths):
        ws.column_dimensions[openpyxl.utils.get_column_letter(k + 1)].width = w
    ws.freeze_panes = ws.cell(head_row + 1, 1)
    ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 1  # shortcut: 시트당 한 장, 거래가 60줄을 넘으면 0(여러 장)으로
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)


def sheet(wb, title, rows, fx):
    ws = wb.create_sheet(title)
    ws["A1"] = f"트레이드콤코리아 외화통장 원화 적용 — {title}"
    ws["A2"] = "입금 = 외화 × 거래일 매매기준율, 출금 = 외화 × 직전 이동평균환율"
    ws.append(HEAD)
    ws.append(["시작 잔액"] + [None] * 8 + [0, 0])
    for r, x in enumerate(rows, FIRST):
        avg = f"=IF(J{r - 1}=0,0,K{r - 1}/J{r - 1})"
        ws.append([x["dt"], x["name"], x["memo"] or None, x["inn"] or None, x["rate"] or None, f"=D{r}*E{r}" if x["inn"] else None,
                   x["out"] or None, avg if x["out"] else None, f"=G{r}*H{r}" if x["out"] else None,
                   f"=ROUND(J{r - 1}+D{r}-G{r},2)", f"=K{r - 1}+F{r}-I{r}"])
    z = ws.max_row
    ws.append(["합계", None, None, f"=SUM(D{FIRST}:D{z})", None, f"=SUM(F{FIRST}:F{z})", f"=SUM(G{FIRST}:G{z})", None, f"=SUM(I{FIRST}:I{z})", f"=J{z}", f"=K{z}"])
    for row in ws.iter_rows(min_row=4, max_col=11):
        for k in (3, 6, 9): row[k].number_format = fx
        for k in (4, 7): row[k].number_format = "#,##0.0000"
        for k in (5, 8, 10): row[k].number_format = WON
        row[2].alignment = Alignment(wrap_text=True, vertical="center")
    style(ws, [20, 38, 34, 14, 13, 16, 14, 13, 16, 14, 16], 3)
    for c in ws[z + 1]: c.font = Font(bold=True)
    return z


def build(data, dst):
    wb = openpyxl.Workbook(); s = wb.active; s.title = "요약"
    s["A1"] = "트레이드콤코리아 외화통장 원화 적용 — 월별 요약"
    s["A2"] = "원화 잔액은 이동평균 장부가 (기말 환율 평가 전)"
    s.append(["통장", "월", "입금(외화)", "입금 원화", "출금(외화)", "출금 원화", "월말 외화 잔액", "월말 원화 잔액"])
    for cur, rows in data.items():
        title, _, _, fx = CUR[cur]
        z = sheet(wb, title, rows, fx)
        rng = lambda c: f"'{title}'!${c}${FIRST}:${c}${z}"
        for n, m in enumerate(sorted({x["dt"][:7] for x in rows})):
            r = s.max_row + 1
            tot = lambda c: f'=SUMIF({rng("A")},B{r}&"*",{rng(c)})'
            prev = lambda c: f"{c}{r - 1}+" if n else ""
            s.append([title, m, tot("D"), tot("F"), tot("G"), tot("I"), f"=ROUND({prev('G')}C{r}-E{r},2)", f"={prev('H')}D{r}-F{r}"])
            for k in (3, 5, 7): s.cell(r, k).number_format = fx
            for k in (4, 6, 8): s.cell(r, k).number_format = WON
    style(s, [14, 11, 17, 17, 17, 17, 17, 17], 3)
    fd, tmp = tempfile.mkstemp(suffix=".xlsx"); os.close(fd)
    try:
        wb.save(tmp)
        excel_batch([(tmp, dst, 51)])  # 엑셀이 수식을 계산해 저장(미리보기에서도 값이 보이게)
    finally:
        os.remove(tmp)


def check(data, dst):
    """저장본을 다시 열어 양식과 줄마다 대조. 다르면 멈춤."""
    wb = openpyxl.load_workbook(dst, data_only=True)
    if any(isinstance(c.value, str) and c.value.startswith("#") for ws in wb for row in ws.iter_rows() for c in row):
        raise Stop("저장본에 수식 오류")
    last = {r[0]: r for r in wb["요약"].iter_rows(min_row=4, values_only=True)}
    for cur, rows in data.items():
        ws = wb[CUR[cur][0]]
        bad = [x["r"] for r, x in enumerate(rows, FIRST) if str(ws.cell(r, 1).value) != x["dt"]
               or abs(num(ws.cell(r, 10).value) - x["bal"]) > 0.005 or abs(num(ws.cell(r, 11).value) - x["won"]) > 0.5]
        tot = last[CUR[cur][0]]
        if bad or abs(num(tot[6]) - rows[-1]["bal"]) > 0.005 or abs(num(tot[7]) - rows[-1]["won"]) > 0.5:
            raise Stop(f"{cur}: 양식과 다름 — 양식 행 {bad}, 요약 끝 잔액도 확인")
        print(f"[대조] {cur} {len(rows)}줄 {rows[0]['dt'][:10]}~{rows[-1]['dt'][:10]}: 외화·원화 잔액, 요약 끝 잔액 양식과 같음")


def main():
    t0 = time.time()
    form = openpyxl.load_workbook(to_xlsx(FORM), data_only=True)
    data = {c: read_form(form[c], CUR[c][1]) for c in CUR}
    dst = os.path.join(DESKTOP, f"트레이드콤 외화통장_원화적용_{time.strftime('%Y%m%d')}.xlsx")
    build(data, dst)
    check(data, dst)
    for cur, rows in data.items():
        day = lambda x: re.sub(r"\D", "", x["dt"])[:8]
        got = smbs(cur, [day(x) for x in rows])
        used = [x for x in rows if x["inn"]]
        for x in used:
            g = got.get(day(x))
            if g is None or abs(g / CUR[cur][2] - x["rate"]) > 0.00005:
                print(f"[환율 확인] {cur} 양식 {x['r']}행 {x['dt'][:10]} 양식 {x['rate']} / 고시 {g / CUR[cur][2] if g else '없음(휴일)'}")
        print(f"[환율] {cur} 입금 {len(used)}줄 대조 끝")
    print(f"[저장] {dst}\n[시간] {int(time.time() - t0)}초")


if __name__ == "__main__":
    try:
        main()
    except Stop as e:
        sys.exit(f"멈춤: {e}")
