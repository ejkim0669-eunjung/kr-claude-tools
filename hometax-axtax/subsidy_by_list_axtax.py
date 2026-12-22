# -*- coding: utf-8 -*-
"""원천세 대상(김은정 담당거래처.xlsx L칸 채워진 곳) 전체로 국민연금 2차결정·국고지원 PDF + 고용보험 당월보험료·지원금 엑셀 조회.
기존 nps_edi_axtax / comwel_gy_axtax 를 고치지 않고 대상·연월만 바꿔 돌린다. 읽기(조회·내려받기)만.
  python -I subsidy_by_list_axtax.py --ym 2026-12 [--only nps|gy] [--dry]
"""
import sys, os, re, ast, argparse
sys.path.insert(0, r"C:\hometax-axtax")
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
LIST = os.path.expanduser(r"~\Desktop\2. 거래처 인수인계\김은정 담당거래처.xlsx")
key = lambda s: str(s).replace(" ", "")
digits = lambda v: re.sub(r"\D", "", str(v or ""))


def load_targets():
    ws = openpyxl.load_workbook(LIST, read_only=True, data_only=True).active
    out, seen = [], set()
    for r in ws.iter_rows(values_only=True):
        if len(r) < 12 or len(digits(r[3])) != 10 or not str(r[11] or "").strip():
            continue  # L칸(원천신고대상) 빈 줄 = 원천세 대상 아님
        biz = digits(r[3])
        if biz in seen:
            continue
        seen.add(biz)
        out.append((str(r[2]).strip(), biz))
    return out


def match(name, biz, firms, num_key):
    hit = [f for f in firms if key(name) in key(f["name"]) or key(f["name"]) in key(name)]
    if len(hit) == 1:
        return hit[0]
    # shortcut: 관리번호 = 사업자번호+'0' 은 짐작, 사이트에서 전환·조회가 안 되면 그 곳만 실패로 남는다
    return {"name": name, num_key: biz + "0", **({"sym": ""} if num_key == "bplc" else {})}


def run_nps(targets):
    import nps_edi_axtax as m
    m.FIRMS = [match(n, b, m.FIRMS, "bplc") for n, b in targets]
    print(f"[국민연금] 대상 {len(m.FIRMS)}곳", flush=True)
    m.main()


def run_gy(targets, year, month):
    # comwel_gy_axtax 는 모듈 맨 위에서 바로 실행되므로, 소스의 YEAR·MONTH·FIRMS 값만 바꿔 실행한다(파일은 그대로)
    path = os.path.join(HERE, "comwel_gy_axtax.py")
    tree = ast.parse(open(path, encoding="utf-8").read())
    old = {}
    for node in tree.body:
        if isinstance(node, ast.Assign) and isinstance(node.targets[0], ast.Name):
            nm = node.targets[0].id
            if nm == "FIRMS":
                old["FIRMS"] = ast.literal_eval(node.value)
    firms = [match(n, b, old["FIRMS"], "mgr") for n, b in targets]
    new = {"YEAR": year, "MONTH": month, "FIRMS": firms}
    for node in tree.body:
        if isinstance(node, ast.Assign) and isinstance(node.targets[0], ast.Name) and node.targets[0].id in new:
            node.value = ast.parse(repr(new[node.targets[0].id]), mode="eval").body
    assert sum(isinstance(n, ast.Assign) and getattr(n.targets[0], "id", "") in new for n in tree.body) == 3
    print(f"[고용보험] {year}-{month} 대상 {len(firms)}곳", flush=True)
    exec(compile(ast.fix_missing_locations(tree), path, "exec"), {"__name__": "__main__", "__file__": path})


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--ym", required=True)
    ap.add_argument("--only", choices=["nps", "gy"])
    ap.add_argument("--dry", action="store_true")
    a = ap.parse_args()
    year, month = a.ym.split("-")
    t = load_targets()
    print(f"원천세 대상 {len(t)}곳 (김은정 담당거래처 L칸)", flush=True)
    if a.dry:
        sys.exit(0)
    if a.only in (None, "nps"):
        run_nps(t)
    if a.only in (None, "gy"):
        run_gy(t, year, month)
