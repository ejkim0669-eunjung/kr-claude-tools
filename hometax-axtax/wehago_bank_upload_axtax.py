"""은행 통장 거래내역 엑셀 → 위하고 통장 '엑셀서식'(tongjang_excel.xls) 으로 옮겨 담기 (+ 위하고 불러오기는 뒤 단계).

python -I wehago_bank_upload_axtax.py "통장1.xls" "통장2.xlsx" ... [--out 폴더]
- 양식: 작업폴더 서식\\위하고_통장_tongjang_excel.xls (위하고 SAAC0107 '기능 → 엑셀서식 내려받기', 2026-12-07)
  1행 제목, 2행 머리(거래일자·적요·내용·입금액·출금액·잔액·취급점), 3행부터 자료. 거래일자 = 숫자 YYYYMMDD.
- 칸 옮기기(사용자 결정 전 짐작 → 2026-12-07 그대로 진행): 적요 = 보낸분/받는분·의뢰인/수취인(없으면 은행 적요),
  내용 = 은행 적요 + 메모. 기존 통장 규칙이 '전표적요 앞 두 글자 → 거래처'라서 적요에 상대방 이름을 둔다.
- 오래된 거래부터 줄 세움. 잔액 이어짐(앞 잔액 + 입금 − 출금 = 잔액)이 한 줄이라도 안 맞으면 멈춤.
- 저장 뒤 다시 열어 줄 수·입금 합·출금 합·마지막 잔액을 원본과 대조 (금액은 출력 안 함).
- 원본은 안 건드림. 결과: 원본 폴더\\위하고업로드\\<원본이름>_위하고업로드.xls (있으면 덮어씀)
"""
import argparse, datetime, os, re, shutil, sys, tempfile
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from card_sheet_tidy_axtax import excel_batch, Fail, txt  # 엑셀 한 번 띄우기 부품 재사용

TEMPLATE = os.path.join(HERE, "서식", "위하고_통장_tongjang_excel.xls")
HEAD_ROW, FIRST = 2, 3
# 은행 머리 글자 → 뜻 (국민: No·거래일시·보낸분/받는분·출금액(원)·입금액(원)·잔액(원)·내 통장 표시·메모·적요·처리점·구분,
#                     하나: No·거래일시·적요·메모·의뢰인/수취인·입금·출금·거래후잔액·구분·거래점·거래특이사항)
COLS = {"date": ("거래일시", "거래일자", "거래일"), "who": ("보낸분/받는분", "의뢰인/수취인", "받는분", "보낸분"),
        "memo": ("적요",), "memo2": ("메모",), "in": ("입금",), "out": ("출금",), "bal": ("잔액",), "branch": ("처리점", "거래점", "취급점")}


def money(v):
    if v in (None, ""):
        return 0
    if isinstance(v, (int, float)):
        return round(v)
    s = re.sub(r"[,원\s]", "", str(v))
    if not re.fullmatch(r"-?\d+(\.\d+)?", s):
        raise Fail(f"금액이 아닌 값: {str(v)[:10]!r}")
    return round(float(s))


def ymd(v):
    if isinstance(v, datetime.datetime):
        return v.strftime("%Y%m%d"), v
    s = str(v or "").strip()
    m = re.match(r"(\d{4})[.\-/]?(\d{2})[.\-/]?(\d{2})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?", s)
    if not m:
        return None, None
    y, mo, d, hh, mm, ss = m.groups()
    dt = datetime.datetime(int(y), int(mo), int(d), int(hh or 0), int(mm or 0), int(ss or 0))
    return f"{y}{mo}{d}", dt


def read_bank(xlsx):
    """은행 파일(.xlsx 로 바꾼 것) → [{date, dt, who, memo, in, out, bal, branch}] 오래된 순. 잔액 이어짐 검사."""
    ws = openpyxl.load_workbook(xlsx, data_only=True).worksheets[0]
    hr = col = None
    for r in range(1, min(ws.max_row, 30) + 1):
        heads = [txt(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        found = {}
        for key, names in COLS.items():
            hit = [i for i, h in enumerate(heads) if h and any(n in h for n in names)]
            if key == "memo":   # '적요' 가 '전표적요' 같은 다른 칸에 섞이지 않게 딱 맞는 것 먼저
                hit = [i for i in hit if heads[i] == "적요"] or hit
            if hit:
                found[key] = hit[0]
        if {"date", "in", "out", "bal"} <= found.keys():
            hr, col = r, found
            break
    if not hr:
        raise Fail("머리줄(거래일시·입금·출금·잔액)을 못 찾음")
    rows = []
    for r in range(hr + 1, ws.max_row + 1):
        g = lambda k: ws.cell(r, col[k] + 1).value if k in col else None
        d, dt = ymd(g("date"))
        if not d:   # 합계줄·빈줄
            continue
        rows.append({"date": d, "dt": dt, "who": txt(g("who")), "memo": txt(g("memo")), "memo2": txt(g("memo2")),
                     "in": money(g("in")), "out": money(g("out")), "bal": money(g("bal")), "branch": txt(g("branch")), "src": r})
    if not rows:
        raise Fail("거래 줄 없음")
    # 은행 파일은 최근 거래가 위인 것이 많다 → 잔액 이어짐이 맞는 방향으로 (같은 시각 순서 보존)
    for cand in (rows, list(reversed(rows))):
        seq = sorted(cand, key=lambda x: x["dt"]) if cand is rows else cand
        if all(seq[i - 1]["bal"] + seq[i]["in"] - seq[i]["out"] == seq[i]["bal"] for i in range(1, len(seq))) and \
                all(seq[i - 1]["dt"] <= seq[i]["dt"] for i in range(1, len(seq))):
            return seq
    raise Fail("잔액이 이어지지 않음 (앞 잔액 + 입금 − 출금 ≠ 잔액) — 줄이 빠졌거나 순서가 이상함, 멈춤")


def fill(tpl_xlsx, rows, out_xlsx):
    wb = openpyxl.load_workbook(tpl_xlsx)
    ws = wb.worksheets[0]
    if [txt(ws.cell(HEAD_ROW, c).value) for c in range(1, 8)] != ["거래일자", "적요", "내용", "입금액", "출금액", "잔액", "취급점"]:
        raise Fail("위하고 양식 머리줄이 바뀜 — 서식을 다시 내려받아 확인")
    if len(rows) > ws.max_row - FIRST + 1:
        raise Fail(f"양식 줄({ws.max_row - FIRST + 1})보다 거래가 많음")
    fmt = {c: ws.cell(FIRST, c).number_format for c in range(1, 8)}
    fmt.update({4: "0", 5: "0", 6: "0"})   # 양식의 '#,##0' 그대로면 위하고 불러오기가 220,000 을 220 으로 읽음(2026-12-08 세무포털 CMS) → 쉼표 없는 숫자
    for i, r in enumerate(rows):
        memo = " ".join(x for x in (r["memo"], r["memo2"]) if x)
        vals = [int(r["date"]), r["who"] or r["memo"], memo, r["in"] or None, r["out"] or None, r["bal"], r["branch"] or None]
        for c, v in enumerate(vals, 1):
            x = ws.cell(FIRST + i, c, v)
            x.number_format = fmt[c]
    wb.save(out_xlsx)


def recheck(back_xlsx, rows):
    ws = openpyxl.load_workbook(back_xlsx, data_only=True).worksheets[0]
    got = []
    r = FIRST
    while ws.cell(r, 1).value not in (None, ""):
        got.append([ws.cell(r, c).value for c in range(1, 8)])
        r += 1
    errs = []
    if len(got) != len(rows):
        errs.append(f"줄 수 {len(got)} ≠ 원본 {len(rows)}")
    if sum(money(g[3]) for g in got) != sum(x["in"] for x in rows):
        errs.append("입금 합 다름")
    if sum(money(g[4]) for g in got) != sum(x["out"] for x in rows):
        errs.append("출금 합 다름")
    if got and money(got[-1][5]) != rows[-1]["bal"]:
        errs.append("마지막 잔액 다름")
    if any(str(g[0]) != x["date"] for g, x in zip(got, rows)):
        errs.append("거래일자 다름")
    return errs


def selftest():
    assert ymd("2026.10.05 13:22:11")[0] == "20261005" and ymd("2026-10-05")[0] == "20261005" and ymd("합계")[0] is None
    assert money("1,234원") == 1234 and money(None) == 0
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("files", nargs="*")
    ap.add_argument("--out")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if not a.files:
        ap.error("통장 파일을 주세요")
    if not os.path.exists(TEMPLATE):
        raise Fail(f"양식 없음: {TEMPLATE}")
    tmp = tempfile.mkdtemp(prefix="bankup_")
    try:
        srcx = [os.path.join(tmp, f"s{i}.xlsx") for i in range(len(a.files))]
        tplx = os.path.join(tmp, "tpl.xlsx")
        excel_batch([(f, x, 51) for f, x in zip(a.files, srcx)] + [(TEMPLATE, tplx, 51)])
        made, info = [], []
        for i, (f, x) in enumerate(zip(a.files, srcx)):
            rows = read_bank(x)
            outdir = a.out or os.path.join(os.path.dirname(f), "위하고업로드")
            os.makedirs(outdir, exist_ok=True)
            out = os.path.join(outdir, os.path.splitext(os.path.basename(f))[0] + "_위하고업로드.xls")
            o = os.path.join(tmp, f"o{i}.xlsx")
            fill(tplx, rows, o)
            if os.path.exists(out):
                os.remove(out)
            made.append((o, out, 56))
            info.append((f, out, rows))
        excel_batch(made)
        backs = [(out, os.path.join(tmp, f"b{i}.xlsx"), 51) for i, (_, out, _) in enumerate(made)]
        excel_batch(backs)
        bad = 0
        for (f, out, rows), (_, b, _) in zip(info, backs):
            errs = recheck(b, rows)
            bad += bool(errs)
            months = sorted({r["date"][:6] for r in rows})
            print(f"[{'통과' if not errs else '확인필요'}] {os.path.basename(out)} — {len(rows)}줄 (입금 {sum(1 for r in rows if r['in'])}·출금 "
                  f"{sum(1 for r in rows if r['out'])}), {rows[0]['date']}~{rows[-1]['date']}, 달 {months}, 잔액 이어짐 맞음"
                  f"{'  ' + '; '.join(errs) if errs else ''}")
        if bad:
            raise Fail(f"재검사 확인필요 {bad}개")
        print(f"저장 폴더: {os.path.dirname(made[0][1])}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    try:
        main()
    except Fail as e:
        sys.exit(f"멈춤: {e}")
