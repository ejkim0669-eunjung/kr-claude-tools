# -*- coding: utf-8 -*-
"""도화구조 월 급여 → 위하고 급여자료입력 '엑셀 불러오기' 파일 2개 만들기 (2026-12-06 시작). 위하고는 건드리지 않는다.
  본급여: 급여대장 시트 '1111'(사원당 3줄) → 10월 내려받기 양식(구분 1.급여)
  특근  : 특근 .xls '특근자명단' 4~ 줄(합계 줄 전까지) → 10월 추급 내려받기 양식(구분 5.추급)의 '특근수당'
사원코드는 10월 내려받기 두 파일의 사원명으로 찾는다. 못 찾거나 이름이 겹치면 그 사람은 넣지 않고 목록에 남긴다.
사용:  python -I dohwa_payroll_upload_axtax.py "급여.xlsx" "특근.xls" --month 2026-11
결과: 급여 파일 폴더에 도화구조_YYYY-MM_급여_업로드.xls / _특근추급_업로드.xls (있으면 안 덮어씀) + 저장 뒤 다시 열어 원본과 대조.
"""
import sys, os, re, argparse, subprocess, tempfile, shutil, filecmp
import openpyxl

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "도화급여")
TPL_PAY = os.path.join(HERE, "도화구조_급여자료_2026-10_내려받기.xlsx")         # 1.급여 양식
TPL_EXTRA = os.path.join(HERE, "도화구조_급여자료_2026-10_작은줄_내려받기.xlsx")  # 5.추급 양식
# --firm 값 → 위하고 카드 회사명(띄어쓰기 뺀 것)·검색어·양식. 도화건축사는 특근 없음(2026-11 첫 작업, 급여대장 양식이 도화구조와 같음)
FIRMS = {"도화구조": dict(name="도화구조", search="도화구조", tpl=(TPL_PAY, TPL_EXTRA)),
         "도화건축사": dict(name="도화건축사사무소", search="1232561303",
                       tpl=(os.path.join(HERE, "도화건축사사무소_급여자료_2026-10_내려받기.xlsx"), None)),
         # 태이재(2026-12-10): 급여대장 한 줄 = 사원 한 명, 위하고 구분 1.급여, 사원코드는 대장 사번과 달라 이름으로 찾음
         "태이재": dict(name="태이재", search="태이재", row=True, runs=[("1", "1. 급여", "급여")],
                     tpl=(os.path.join(os.path.dirname(HERE), "태이재", "태이재_급여자료_2026-10_내려받기.xlsx"), None)),
         # 대진메탈(2026-12-23): 시트 '급여대장(세무)' 사원당 3줄, 구분 2.급여+상여
         "대진메탈": dict(name="대진메탈", search="7278103528", tax=True,
                      tpl=(os.path.join(os.path.dirname(HERE), "대진메탈급여", "대진메탈_급여자료_2026-12_내려받기.xlsx"), None)),
         # 도화기술·피티솔루션(2026-12-23): 시트 '급여대장' 한 줄 = 한 명, 구분 2.급여+상여. 상여·연차도 대장 안에 있음(특근 파일 없음)
         "도화기술": dict(name="도화기술", search="도화기술", row=True,
                      tpl=(os.path.join(os.path.dirname(HERE), "피티기술급여", "도화기술_급여자료_2026-11_내려받기.xlsx"), None)),
         "피티솔루션": dict(name="피티솔루션", search="피티솔루션", row=True,
                       tpl=(os.path.join(os.path.dirname(HERE), "피티기술급여", "피티솔루션_급여자료_2026-11_내려받기.xlsx"), None))}
# '급여대장(세무)' 칸(줄 0~2, 열) → (대장 머리글, 위하고 머리글). 머리글은 5~7행에서 대조
TAX_PAY = {(0, "C"): ("기본급", "기본급"), (0, "D"): ("식대", "식대"), (0, "E"): ("차량유지비", "차량유지비"),
           (0, "F"): ("무급휴가", "무급휴가"), (0, "H"): ("전월소급", "전월소급"), (1, "C"): ("연장근로수당", "연장근로수당"),
           (1, "D"): ("상여금", "상여"), (1, "E"): ("추가휴일수당", "추가휴일수당"), (2, "C"): ("휴일근로수당", "휴일근로수당"),
           (2, "D"): ("미사용연차수당", "미사용연차수당")}
TAX_DED = {(0, "J"): ("국민연금", "국민연금"), (0, "K"): ("건강보험", "건강보험"), (0, "L"): ("장기요양보험", "장기요양보험료"),
           (0, "M"): ("고용보험", "고용보험"), (0, "N"): ("소득세", "소득세"), (1, "J"): ("소득세연말정산", "소득세 연말정산"),
           (1, "K"): ("지방세연말정산", "지방세 연말정산"), (1, "L"): ("건강보험퇴직정산", "건강보험 퇴직정산"),
           (1, "M"): ("장기요양퇴직정산", "장기요양보험 퇴직정산"), (1, "N"): ("지방소득세", "지방소득세"), (2, "J"): ("기지급금", "기지급"),
           (2, "K"): ("국민연금두루누리", "국민연금 두루누리")}   # 지원금(마이너스)은 따로 표기 — 위하고 공제 607 (2026-12-23 새로 등록)
TAX_TOT = {"지급": (2, "I", "지급합계"), "공제": (1, "O", "공제합계"), "차인": (2, "O", "차인지급계")}
# 한 줄 대장(row=True) 머리글(띄어쓰기 뺀 것) → 위하고 머리글. TOT_ROW 는 합계 칸, 그 밖의 숫자 칸이 있으면 '모르는 칸'
ROW_PAY = {"기본급": "기본급", "연차수당": "연차수당", "포괄연장수당": "포괄연장수당",
           # 도화기술·피티솔루션 대장 이름 — 상여/휴가는 '상여금 LIST' 라 상여, 휴일/미사용/연차는 연차수당
           **{k: k for k in ("시간외수당", "연구개발비", "식대", "자격수당", "직책수당", "근속수당", "특근수당", "현장수당", "보육수당", "기타수당")},
           "미사용연차수당": "연차수당", "휴일/미사용/연차수당": "연차수당", "휴일/미사용연차수당": "연차수당", "상여/휴가": "상여", "상여/휴가비": "상여"}
ROW_DED = {"소득세": "소득세", "지방소득세": "지방소득세", "국민연금": "국민연금", "건강보험": "건강보험",
           "요양보험": "장기요양보험료", "고용보험": "고용보험",
           "장기요양": "장기요양보험료", "건보정산": "건강보험정산", "연말정산": "연말정산", "기타공제": "기타공제"}
TOT_ROW = {"지급합계": "지급", "공제합계": "공제", "차인지급액": "차인", "지급액계": "지급", "공제액계": "공제"}
# 급여대장 사원 블록(3줄) 칸 → 위하고 머리글. (줄 0/1, 열)
PAY_MAP = {(0, "C"): "기본급", (0, "D"): "연구개발비", (0, "E"): "식대", (0, "F"): "차량유지비", (0, "G"): "육아수당",
           (1, "C"): "시간외수당", (1, "D"): "자격수당", (1, "E"): "직책수당", (1, "F"): "근속수당"}
DED_MAP = {(0, "J"): "국민연금", (0, "K"): "건강보험", (0, "L"): "고용보험", (0, "M"): "소득세", (0, "N"): "지방소득세",
           (1, "J"): "장기요양보험료", (1, "K"): "건강보험정산", (1, "M"): "원천공제 상환", (1, "N"): "협회비"}
TOT = {"지급": (2, "H"), "공제": (2, "M"), "차인": (2, "N")}   # 급여대장 셋째 줄 합계 칸
IGNORE_COLS = set("ABOPQRSTUV")   # 날짜·이름·비고·옆 계산칸


def excel_convert(src, dst, fmt):
    """ilove_income 에서 복사 + 매크로 끔(AutomationSecurity=3)."""
    ps = (f"$x=New-Object -ComObject Excel.Application;$x.DisplayAlerts=$false;$x.AutomationSecurity=3;"
          f"try{{$w=$x.Workbooks.Open('{src}',0,$true);$x.CalculateFull();$w.SaveAs('{dst}',{fmt});$w.Close($false)}}finally{{$x.Quit()}}")
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, timeout=180)
    if not os.path.exists(dst):
        sys.exit(f"엑셀 변환 실패: {os.path.basename(src)} {r.stderr.strip()[:200]}")


def nm(s):
    return re.sub(r"\s", "", str(s or ""))


def n(v):
    return round(v) if isinstance(v, (int, float)) else 0


def codes(tpls):
    """10월 양식들의 사원명 → 사원코드 (같은 이름 여럿이면 None)."""
    out = {}
    for p in filter(None, tpls):
        ws = openpyxl.load_workbook(p).active
        for r in range(3, ws.max_row + 1):
            c, name = ws.cell(r, 1).value, nm(ws.cell(r, 2).value)
            if c is None or not name:
                continue
            out[name] = c if out.get(name, c) == c else None
    return out


def header(ws):
    """2줄 머리글 → {이름: 열번호} (같은 이름은 첫 열 — 근속수당 N열이 10월 실제 쓰인 열)."""
    h = {}
    for c in range(1, ws.max_column + 1):
        k = ws.cell(2, c).value or ws.cell(1, c).value
        if k and k not in h:
            h[str(k).strip()] = c
    return h


def read_pay(path):
    ws = openpyxl.load_workbook(path, data_only=True)["1111"]
    people, r = [], 7
    while r <= ws.max_row:
        name = ws.cell(r, 2).value
        if isinstance(name, str) and name.strip():
            blk = {(i, col): ws[f"{col}{r + i}"].value for i in range(3) for col in "ABCDEFGHIJKLMNOPQRSTUV"}
            odd = [f"{col}{r + i}" for (i, col), v in blk.items() if isinstance(v, (int, float)) and v
                   and (i, col) not in PAY_MAP and (i, col) not in DED_MAP and (i, col) not in TOT.values()
                   and col not in IGNORE_COLS]
            people.append(dict(row=r, name=nm(name),
                               pay={k: n(blk[c]) for c, k in PAY_MAP.items() if n(blk[c])},
                               ded={k: n(blk[c]) for c, k in DED_MAP.items() if n(blk[c])},
                               tot={k: n(blk[c]) for k, c in TOT.items()}, odd=odd))
            r += 3
        else:
            r += 1
    return people


def read_pay_row(path):
    """한 줄 대장(태이재): 첫 시트 '성명' 머리글 줄 아래, 성명 있는 줄마다 한 사람(부서 소계 줄은 성명 없음)."""
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    hr = next(r for r in range(1, 15) if any(nm(c.value) == "성명" for c in ws[r]))
    h = {}
    for row in (hr, hr - 1) if hr > 1 else (hr,):   # 윗줄은 두 줄 합친 머리글(차인지급액)용. 오른쪽 옆 계산칸에 같은 이름이 또 있어 첫 열만 씀
        for c in ws[row]:
            if c.value and (row == hr or not ws.cell(hr, c.column).value):  # 윗줄 묶음 제목은 뺌
                h.setdefault(nm(c.value), c.column)
    people = []
    for r in range(hr + 1, ws.max_row + 1):
        if nm(ws.cell(r, 1).value) == "합계":   # 아래 다른 숫자 줄이 있음(피티솔루션)
            break
        name = nm(ws.cell(r, h["성명"]).value)
        if not name or name == "합계":
            continue
        v = lambda k: ws.cell(r, h[k]).value
        known = set(ROW_PAY) | set(ROW_DED) | set(TOT_ROW) | {"사번", "순번"}
        odd = [f"{k}{r}" for k, c in h.items() if k not in known and isinstance(v(k), (int, float)) and v(k)]
        people.append(dict(row=r, name=name, odd=odd,
                           pay={w: n(v(k)) for k, w in ROW_PAY.items() if k in h and n(v(k))},
                           ded={w: n(v(k)) for k, w in ROW_DED.items() if k in h and n(v(k))},
                           tot={w: n(v(k)) for k, w in TOT_ROW.items() if k in h}))
    return people


def read_pay_tax(path):
    """대진메탈 '급여대장(세무)' 시트: 8행부터 사원당 3줄. 머리글(5~7행)이 다르면 멈춤."""
    ws = openpyxl.load_workbook(path, data_only=True)["급여대장(세무)"]
    for (i, col), title in [(k, v[0]) for k, v in (TAX_PAY | TAX_DED).items()] + [((i, c), t) for i, c, t in TAX_TOT.values()]:
        if nm(ws[f"{col}{5 + i}"].value) != title:
            sys.exit(f"세무 시트 머리글 {col}{5 + i} 이 '{title}' 아님 — 멈춤")
    known = set(TAX_PAY) | set(TAX_DED) | {(i, c) for i, c, _ in TAX_TOT.values()}
    people = []
    for r in range(8, ws.max_row - 1, 3):
        if nm(ws.cell(r, 1).value) == "합계":
            break
        name = ws.cell(r, 2).value
        if not isinstance(name, str) or not name.strip():
            continue
        v = lambda i, c: ws[f"{c}{r + i}"].value
        people.append(dict(row=r, name=nm(name), tot={k: n(v(i, c)) for k, (i, c, _) in TAX_TOT.items()},
                           odd=[f"{c}{r + i}" for i in range(3) for c in "CDEFGHIJKLMNO" if (i, c) not in known and n(v(i, c))],
                           pay={w: n(v(*k)) for k, (_, w) in TAX_PAY.items() if n(v(*k))},
                           ded={w: n(v(*k)) for k, (_, w) in TAX_DED.items() if n(v(*k))}))
    return people


def read_extra(path, tmp):
    x = os.path.join(tmp, "tg.xlsx")
    excel_convert(os.path.abspath(path), x, 51)
    ws = openpyxl.load_workbook(x, data_only=True)["특근자명단"]
    out, r = [], 4
    while isinstance(ws.cell(r, 2).value, str) and ws.cell(r, 2).value.strip():
        d, e, f = ws.cell(r, 4).value or 0, ws.cell(r, 5).value or 0, n(ws.cell(r, 6).value)  # 일수는 0.5 같은 소수 있음
        out.append(dict(row=r, name=nm(ws.cell(r, 2).value), amt=f, ok=(f == round(d * e))))
        r += 1
    total = next((n(ws.cell(k, 6).value) for k in range(r, r + 10) if "합계" in str(ws.cell(k, 1).value or "")), None)
    return out, total


def fill(tpl, rows, dst_xlsx):
    """양식(2줄 머리글)의 열 순서대로 **제목 1줄** 새 파일을 만든다 — 위하고 업로드는 제목 줄 수 = 사원당 줄 수(1) 여야 함(유의사항).
    rows=[(코드, 이름, {머리글: 금액})]. 지급액계·공제액계·차인지급액도 채움. 같은 이름 열(근속수당 U)은 뺌."""
    h = header(openpyxl.load_workbook(tpl).active)
    h["차인지급액"] = h["공제액계"] + 1
    names = sorted(h, key=h.get)
    unk = {k for _, _, vals in rows for k in vals} - set(names)
    if unk:
        sys.exit(f"양식에 없는 항목 {sorted(unk)} — 멈춤(위하고 항목 이름 확인)")
    pay = [k for k in names if h["기본급"] <= h[k] < h["지급액계"]]
    wb = openpyxl.Workbook(); ws = wb.active
    ws.append(names)
    for code, name, vals in rows:
        p = sum(v for k, v in vals.items() if k in pay)
        d = sum(v for k, v in vals.items() if k not in pay)
        line = {"사원코드": code, "사원명": name, **vals, "지급액계": p, "공제액계": d, "차인지급액": p - d}
        ws.append([line.get(k) for k in names])
    wb.save(dst_xlsx)


def recheck(path_xls, rows, tmp, tag):
    """저장한 .xls 를 다시 xlsx 로 바꿔 읽고 rows 와 칸마다 비교 → 틀린 칸 목록."""
    back = os.path.join(tmp, tag + "_back.xlsx")
    excel_convert(path_xls, back, 51)
    ws = openpyxl.load_workbook(back).active
    h = {str(ws.cell(1, c).value).strip(): c for c in range(1, ws.max_column + 1) if ws.cell(1, c).value}
    bad = []
    if len(h) != ws.max_column:
        bad.append("빈 제목 또는 같은 제목 열 있음")
    for i, (code, name, vals) in enumerate(rows):
        r = 2 + i
        if str(ws.cell(r, 1).value) != str(code) or ws.cell(r, 2).value != name:
            bad.append(f"{r}줄 사원")
        for k, v in vals.items():
            if n(ws.cell(r, h[k]).value) != v:
                bad.append(f"{r}줄 {k}")
        if n(ws.cell(r, h["지급액계"]).value) - n(ws.cell(r, h["공제액계"]).value) != n(ws.cell(r, h["차인지급액"]).value):
            bad.append(f"{r}줄 차인")
    if ws.max_row != 1 + len(rows):
        bad.append("줄 수 다름")
    return bad


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pay"); ap.add_argument("extra", nargs="?"); ap.add_argument("--month", required=True)
    ap.add_argument("--firm", default="도화구조", choices=list(FIRMS))
    a = ap.parse_args()
    F = FIRMS[a.firm]
    if (a.extra is None) != (F["tpl"][1] is None):
        sys.exit(f"{a.firm}: 특근 파일 {'필요' if F['tpl'][1] else '없음'}")
    folder = os.path.dirname(os.path.abspath(a.pay))
    out_pay = os.path.join(folder, f"{F['name']}_{a.month}_급여_업로드.xls")
    out_ext = os.path.join(folder, f"{F['name']}_{a.month}_특근추급_업로드.xls")
    for p in (out_pay, out_ext if a.extra else None):
        if p and os.path.exists(p):
            sys.exit(f"이미 있음(안 덮어씀): {os.path.basename(p)}")
    cmap = codes(F["tpl"])
    tmp = tempfile.mkdtemp()

    people = (read_pay_row if F.get("row") else read_pay_tax if F.get("tax") else read_pay)(a.pay)
    rows, skip = [], []
    for p in people:
        why = []
        if p["odd"]:
            why.append("모르는 칸 " + ",".join(p["odd"]))
        if sum(p["pay"].values()) != p["tot"]["지급"]:
            why.append("지급합계 안 맞음")
        if sum(p["ded"].values()) != p["tot"]["공제"]:
            why.append("공제합계 안 맞음")
        if p["tot"]["지급"] - p["tot"]["공제"] != p["tot"]["차인"]:
            why.append("차인지급액 안 맞음")
        code = cmap.get(p["name"])
        if code is None:
            why.append("위하고 10월에 없는 이름" if p["name"] not in cmap else "같은 이름 여럿")
        if why:
            skip.append((p["row"], why)); continue
        rows.append((code, p["name"], {**p["pay"], **p["ded"]}))
    print(f"[본급여] 급여대장 {len(people)}명 → 넣음 {len(rows)}명 / 뺌 {len(skip)}명")
    for r, why in skip:
        print(f"   뺌: 급여대장 {r}줄 — {'; '.join(why)}")

    ext, total = read_extra(a.extra, tmp) if a.extra else ([], 0)
    erows, eskip = [], []
    for e in ext:
        code = cmap.get(e["name"])
        if not e["ok"] or code is None:
            eskip.append((e["row"], "일당×일수 안 맞음" if not e["ok"] else "위하고 10월에 없는 이름")); continue
        erows.append((code, e["name"], {"특근수당": e["amt"]}))
    if a.extra: print(f"[특근] {len(ext)}명 → 넣음 {len(erows)}명 / 뺌 {len(eskip)}명, 합계줄과 일치: {total == sum(e['amt'] for e in ext)}")
    for r, why in eskip:
        print(f"   뺌: 특근 {r}줄 — {why}")

    for tpl, rr, out, tag in ((F["tpl"][0], rows, out_pay, "pay"), (F["tpl"][1], erows, out_ext, "ext")):
        if tpl is None:
            continue
        x = os.path.join(tmp, tag + ".xlsx")
        fill(tpl, rr, x)
        tx = os.path.join(tmp, tag + ".xls")   # 엑셀은 '[ ]' 든 폴더에 저장 못 함 → 임시 폴더에 만들고 복사
        excel_convert(x, tx, 56)   # .xls (메모리: xlsx 업로드는 글씨 깨짐)
        bad = recheck(tx, rr, tmp, tag)
        shutil.copyfile(tx, out)
        if not filecmp.cmp(tx, out, shallow=False):
            bad.append("복사본이 재검사한 파일과 다름")
        print(f"저장: {out}  재검사: {'통과' if not bad else '틀림 ' + str(bad[:10])}")


def _selftest():
    assert nm(" 홍 길동 ") == "홍길동" and n(1.4) == 1 and n("x") == 0


if __name__ == "__main__":
    _selftest()
    main()
