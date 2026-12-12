# -*- coding: utf-8 -*-
"""세무포털(세무사 CMS) 월별조회 엑셀 → 위하고 통장 엑셀서식 업로드 파일 (본점 세무법인 역삼, 화면지도 섹션 36)
python -I semuportal_cms_upload_axtax.py "월별조회.xls" [--gl 일반전표.json] [--out 폴더] | --selftest
- 결제상태 '성공'(출금성공·재출금성공) 줄만. 결제일 = 거래일자, 적요 = 회원명, 내용 = 'CMS ' + 결제기관, 입금액 = 결제금액.
- --gl(debug_explore\\세무포털\\gl_dump_yeoksam.py 가 저장한 본점 일반전표 json)을 주면, 같은 달에 같은 거래처명·같은 금액의
  외상매출금/외상매출금(인센) 대변 줄이 이미 있는 건은 뺀다(중복 방지). 빠진 건수는 화면에 보임.
- 잔액: CMS 엔 잔액이 없어 0부터 입금 누계로 채움(shortcut: 양식이 잔액 칸을 요구해서, 위하고가 앞 잔액과 맞추라 하면 시작값을 받아 바꿀 것).
- 저장 뒤 다시 열어 줄 수·입금 합·마지막 잔액·일자 재검사. 상호·금액은 화면에 안 냄(파일에만)."""
import argparse, json, os, re, shutil, sys, tempfile, unicodedata
import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from card_sheet_tidy_axtax import excel_batch, Fail
from wehago_bank_upload_axtax import TEMPLATE, fill, recheck, money

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
N = lambda s: re.sub(r"\(주\)|㈜|주식회사|\(유\)|유한회사|\(재\)|\(사\)|[\s\W_]", "", unicodedata.normalize("NFKC", str(s or "")))


def read_cms(xlsx):
    ws = openpyxl.load_workbook(xlsx, data_only=True).worksheets[0]
    R = list(ws.iter_rows(values_only=True))
    H = [str(h or "").strip() for h in R[0]]
    need = ["회원명", "결제일", "결제금액", "결제상태", "결제기관"]
    if not all(n in H for n in need):
        raise Fail(f"월별조회 머리줄이 다름: {H}")
    D = [dict(zip(H, r)) for r in R[1:]]
    return [d for d in D if "성공" in str(d["결제상태"] or "")]


def done_keys(gl_json):
    """일반전표 json → {(YYYYMM, 거래처명N, 금액)} 외상매출금·인센 대변 줄."""
    G = [r for r in json.load(open(gl_json, encoding="utf-8")) if r.get("da_date")]
    out = set()
    for r in G:
        if str(r.get("cd_acctit")) in ("10800", "11200") and str(r.get("ty_gubn")) == "4":
            k = (str(r["da_date"])[:6], int(r.get("mn_bungae2") or r.get("mn_bungae") or 0))
            out |= {(k[0], N(r.get("nm_trade")), k[1]), (k[0], N(r.get("nm_remark")), k[1])}   # 적요 = 업로드 때 회원명(거래처명과 다른 회원도 잡힘, 2026-12-08)
    return out


def to_rows(ok, done):
    ok = sorted(ok, key=lambda d: str(d["결제일"]))
    rows, skip, bal = [], 0, 0
    for d in ok:
        date, amt = re.sub(r"\D", "", str(d["결제일"]))[:8], money(d["결제금액"])
        if len(date) != 8:
            raise Fail(f"결제일 모양이 이상함: {str(d['결제일'])[:12]!r}")
        if (date[:6], N(d["회원명"]), amt) in done:
            skip += 1
            continue
        bal += amt
        rows.append({"date": date, "who": str(d["회원명"]).strip(), "memo": "CMS", "memo2": str(d["결제기관"] or "").strip(),
                     "in": amt, "out": 0, "bal": bal, "branch": ""})
    return rows, skip


def selftest():
    ok = [{"회원명": "(주)가나", "결제일": "20261202", "결제금액": 110000, "결제상태": "출금성공", "결제기관": "농협"},
          {"회원명": "다라", "결제일": "20261201", "결제금액": "55,000", "결제상태": "재출금성공", "결제기관": None}]
    rows, skip = to_rows(ok, {("202612", "가나", 110000)})
    assert skip == 1 and len(rows) == 1 and rows[0]["bal"] == 55000 and rows[0]["date"] == "20261201", rows
    rows, skip = to_rows(ok, set())
    assert [r["date"] for r in rows] == ["20261201", "20261202"] and rows[-1]["bal"] == 165000
    print("selftest 통과")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("file", nargs="?")
    ap.add_argument("--gl")
    ap.add_argument("--out")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if not a.file:
        ap.error("월별조회 엑셀을 주세요")
    tmp = tempfile.mkdtemp(prefix="cmsup_")
    try:
        src, tpl, o = (os.path.join(tmp, n) for n in ("s.xlsx", "t.xlsx", "o.xlsx"))
        excel_batch([(os.path.abspath(a.file), src, 51), (TEMPLATE, tpl, 51)])   # 엑셀은 절대경로라야 열림
        ok = read_cms(src)
        rows, skip = to_rows(ok, done_keys(a.gl) if a.gl else set())
        print(f"성공 {len(ok)}건, 이미 장부에 있어 뺌 {skip}건, 올릴 {len(rows)}건" + ("" if a.gl else " (--gl 없음: 중복 검사 안 함)"))
        if not rows:
            return print("올릴 줄 없음 — 파일 안 만듦")
        outdir = a.out or os.path.join(os.path.dirname(os.path.abspath(a.file)), "위하고업로드")
        os.makedirs(outdir, exist_ok=True)
        out = os.path.join(outdir, f"CMS_{rows[0]['date'][:6]}_위하고업로드.xls")
        fill(tpl, rows, o)
        if os.path.exists(out):
            os.remove(out)
        excel_batch([(o, out, 56)])
        b = os.path.join(tmp, "b.xlsx")
        excel_batch([(out, b, 51)])
        errs = recheck(b, rows)
        print(f"[{'통과' if not errs else '확인필요'}] {out} — {len(rows)}줄, {rows[0]['date']}~{rows[-1]['date']}" + (" " + "; ".join(errs) if errs else ""))
        if errs:
            raise Fail("재검사 확인필요")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
