# -*- coding: utf-8 -*-
"""태이재 사업소득자 정리표(일자별, 사람=열) → SmartA 사업소득자료입력 업로드 양식 .xls (2026-12-10).
  정리표: 3행 이름, 4행 주민번호, 5행~ 일자별 금액, 마지막 합계 행(사람별 합). 합계 = 일자별 합 이어야 씀.
사용: python -I taeijae_saup_axtax.py "태이재(사업소득자정리)_2610.xlsx" --gwisok 202610 --pay 20261102 [--skip M,U]
  일자 칸이 모두 비고 합계 칸만 숫자인 사람은 합계 그대로 넣고 '확인필요'로 알림. 금액 0 인 사람은 뺌.
  --only M,U = 그 열만(먼저 뺀 사람 추가용, 파일 이름 끝 _MU)
  --skip = 넣지 않을 열(위하고 등록 주민번호가 다른 사람 등, 사람이 정함)
결과: 정리표 폴더 태이재_사업소득_귀속YYYYMM_업로드.xls (있으면 안 덮어씀) + 저장 뒤 다시 열어 대조."""
import sys, os, re, argparse, tempfile, shutil
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding="utf-8")
from saup_income_axtax import fill_template_and_save, DEFAULT_TPL
from dohwa_payroll_upload_axtax import excel_convert

dig = lambda s: re.sub(r"\D", "", str(s or ""))
num = lambda v: round(v) if isinstance(v, (int, float)) else 0


def read_sheet(path):
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    last = max(r for r in range(5, ws.max_row + 1) if any(isinstance(ws.cell(r, c).value, (int, float)) for c in range(3, ws.max_column + 1)))
    out, bad = [], []
    for c in range(3, ws.max_column + 1):
        name = re.sub(r"\s", "", str(ws.cell(3, c).value or ""))
        if not name:
            continue
        col = ws.cell(3, c).column_letter
        days = sum(num(ws.cell(r, c).value) for r in range(5, last))   # 합계 행(last) 전까지
        total, jumin = num(ws.cell(last, c).value), dig(ws.cell(4, c).value)
        if days != total and days:   # 일자 칸이 다 비고 합계만 적힌 사람(2610 D열)은 합계 그대로 — 확인필요로 보고
            bad.append(f"{col}열 일자합≠합계")
        if len(jumin) != 13:
            bad.append(f"{col}열 주민번호 자리수")
        out.append(dict(col=col, name=name, jumin=jumin, total=total, only_total=bool(total and not days), foreign=jumin[6:7] in "5678" if jumin else False))
    return out, bad


def recheck(xls, rows, tmp):
    x = os.path.join(tmp, "back.xlsx"); excel_convert(xls, x, 51)
    ws = openpyxl.load_workbook(x).active
    got = [(dig(ws.cell(r, 2).value), dig(ws.cell(r, 3).value), str(ws.cell(r, 4).value), dig(ws.cell(r, 5).value), num(ws.cell(r, 10).value))
           for r in range(4, ws.max_row + 1) if ws.cell(r, 4).value]
    want = [(d["gwisok"], d["pay_date"], d["name"], d["jumin"], d["total"]) for d in rows]
    return [] if got == want else [f"{i + 4}행" for i, (g, w) in enumerate(zip(got, want)) if g != w] or [f"줄 수 {len(got)}≠{len(want)}"]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src"); ap.add_argument("--gwisok", required=True); ap.add_argument("--pay", required=True)
    ap.add_argument("--skip", default=""); ap.add_argument("--template", default=DEFAULT_TPL)
    ap.add_argument("--only", default="", help="이 열만 (먼저 뺀 사람을 나중에 추가로 올릴 때, 파일 이름 끝 _열이름)")
    a = ap.parse_args()
    only = {x.strip().upper() for x in a.only.split(",") if x.strip()}
    tail = ("_" + "".join(sorted(only))) if only else ""
    out = os.path.join(os.path.dirname(os.path.abspath(a.src)), f"태이재_사업소득_귀속{a.gwisok}_업로드{tail}.xls")
    if os.path.exists(out):
        sys.exit(f"이미 있음(안 덮어씀): {out}")
    people, bad = read_sheet(a.src)
    if bad:
        sys.exit(f"정리표 검사 틀림 {bad} — 멈춤")
    skip = {s.strip().upper() for s in a.skip.split(",") if s.strip()}
    rows = [dict(d, gwisok=a.gwisok, pay_date=a.pay) for d in people if d["col"] not in skip and d["total"] and (not only or d["col"] in only)]
    print(f"정리표 {len(people)}명 → 넣음 {len(rows)}명 / 뺌 {sorted(skip)} / 금액0 {[d['col'] for d in people if not d['total']]}")
    print(f"확인필요(일자 칸 없이 합계만 적힘, 합계 그대로 넣음): {[d['col'] for d in rows if d['only_total']]}")
    tmp = tempfile.mkdtemp(); tx = os.path.join(tmp, "u.xls")   # 엑셀은 '[ ]' 든 폴더에 저장 못 함 → 임시에 만들고 복사
    fill_template_and_save(rows, a.template, tx, "기타인적용역자", 3)
    err = recheck(tx, rows, tmp)
    shutil.copyfile(tx, out)
    print(f"저장: {out}  재검사: {'통과' if not err else '틀림 ' + str(err[:10])}")


if __name__ == "__main__":
    assert dig("580919-2219624") == "5809192219624" and num(1.6) == 2 and num(None) == 0
    main()
