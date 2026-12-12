"""자료 폴더로 넣어줘 — 바탕화면(또는 준 파일·폴더)의 낱개 파일을 거래처 폴더로 옮긴다.

  python -I file_away_axtax.py                 미리보기 (바탕화면 파일, 옮기지 않음)
  python -I file_away_axtax.py --apply         실제 옮김 → 옮긴 뒤 재검사
  python -I file_away_axtax.py 파일·폴더 ...   그 파일만 / 그 폴더 안 파일만 (예: 다운로드)
  --year 2026  (기본 올해)   --selftest

거래처 = 파일 이름에 든 폴더 이름 (김은정 거래처\\1.법인\\YYYY년 법인자료\\*, 2.개인\\YYYY년\\*).
  비교 전에 (주)·㈜·주식회사·띄어쓰기를 빼고 '앤'→'엔' 으로 맞춤. 가장 긴 이름 하나만 맞아야 함.
  둘 이상(서로 다른 거래처, 법인·개인 같은 이름) 또는 없음 → 확인필요, 옮기지 않음.
하위 폴더 (그 거래처에 그 폴더가 있을 때만, 없으면 거래처 폴더 바로 아래):
  원천 (원천·급여·노임·인건비·일용·사업소득·지급명세) → 원천\\M월 (이름의 'N월' 또는 YYYYMM, 달 없으면 확인필요, M월 폴더 없으면 만듦)
  부가 (부가·세금계산서·카드·현금영수증·매입·매출) → 부가세 폴더\\분기(1-3월 등, 있으면)
  결산 (결산·출금확인·입금확인·통장·원장) → 결산
같은 이름 파일이 이미 있으면 옮기지 않음.
"""
import os, re, shutil, sys, datetime

DESK = os.path.join(os.path.expanduser("~"), "Desktop")
ROOT = os.path.join(DESK, "1. 김은정 거래처")
BASES = {"법인": os.path.join(ROOT, "1.법인", "{y}년 법인자료"), "개인": os.path.join(ROOT, "2.개인", "{y}년")}
KINDS = [  # (종류, 하위폴더 이름 시작, 파일 이름 낱말) — 앞에 있는 것이 먼저
    ("원천", "원천", ["원천", "급여", "노임", "인건비", "일용", "사업소득", "지급명세"]),
    ("결산", "결산", ["결산", "출금확인", "입금확인", "통장", "원장"]),
    ("부가", "부가", ["부가", "세금계산서", "카드", "현금영수증", "매입", "매출"]),
]
SKIP_EXT = {".lnk", ".ini", ".tmp"}
# 인증서·보안 파일은 목록에도 안 올리고 손대지 않음 (CLAUDE.md 안전 규칙)
SECRET_EXT = {".pfx", ".p12", ".der", ".key", ".cer", ".crt", ".pem"}
SECRET_WORDS = ["인증서", "보안카드", "비밀번호", "signCert", "signPri"]


def key(s):
    s = re.sub(r"\(주\)|㈜|주식회사|\s", "", s)
    return s.replace("앤", "엔")


def firms(year):
    out = []
    for kind, base in BASES.items():
        b = base.format(y=year)
        if os.path.isdir(b):
            out += [(key(n), kind, os.path.join(b, n)) for n in os.listdir(b) if os.path.isdir(os.path.join(b, n))]
    return out


def month_of(name):
    m = re.search(r"(?<!\d)(1[0-2]|[1-9])\s*월", name) or re.search(r"20\d\d[-_.]?(0[1-9]|1[0-2])(?!\d)", name)
    return int(m.group(1)) if m else None


def sub(d, prefix):
    c = [n for n in os.listdir(d) if os.path.isdir(os.path.join(d, n)) and n.startswith(prefix)]
    return os.path.join(d, c[0]) if len(c) == 1 else None


def plan(path, fl):
    """→ (옮길 폴더, 이유) 또는 (None, 확인필요 이유)"""
    name = os.path.basename(path)
    k = key(name)
    hit = [f for f in fl if f[0] and f[0] in k]
    if not hit:
        return None, "거래처 이름 없음"
    best = max(len(f[0]) for f in hit)
    top = [f for f in hit if len(f[0]) == best]
    others = [f for f in hit if f[0] not in top[0][0]]  # 짧은 이름이 긴 이름 안에 들면 같은 거래처
    if len(top) > 1 or others:
        return None, "거래처 여럿: " + ", ".join(sorted({os.path.basename(f[2]) for f in top + others}))
    d = top[0][2]
    for kind, prefix, words in KINDS:
        if any(w in name for w in words):
            s = sub(d, prefix)
            if not s:
                return d, f"{kind}(폴더 없음 → 거래처 폴더)"
            m = month_of(name)
            if kind == "원천":
                return (os.path.join(s, f"{m}월"), kind) if m else (None, "원천인데 달을 모름")
            if kind == "부가" and m:
                q = sub(s, f"{(m - 1) // 3 * 3 + 1}-")
                return (q or s), kind
            return s, kind
    return d, "기타"


def files_from(args):
    if not args:
        args = [DESK]
    out = []
    for a in args:
        if os.path.isdir(a):
            out += [os.path.join(a, n) for n in os.listdir(a) if os.path.isfile(os.path.join(a, n))]
        elif os.path.isfile(a):
            out.append(a)
        else:
            print(f"[없음] {a}")
    ok = []
    for p in out:
        n, ext = os.path.basename(p), os.path.splitext(p)[1].lower()
        if ext in SKIP_EXT or n.startswith("~$"):
            continue
        if ext in SECRET_EXT or any(w in n for w in SECRET_WORDS):
            SECRET[0] += 1
            continue
        ok.append(p)
    return ok


SECRET = [0]


def selftest():
    fl = [("도화구조", "법인", r"X\도화구조"), ("도화기술", "법인", r"X\도화기술"), ("케이엔태경이엔씨", "법인", r"X\케이앤태경이앤씨"),
          ("폴라멜로", "법인", r"X\폴라멜로"), ("폴라멜로", "개인", r"Y\폴라멜로"), ("대광", "법인", r"X\대광")]
    sub_ = globals()["sub"]
    globals()["sub"] = lambda d, p: None
    try:
        assert plan("(주)도화구조 급여-202609.xlsx", fl)[0] == r"X\도화구조"
        assert plan("케이엔태경이엔씨_미지급금_거래처별.xlsx", fl)[0] == r"X\케이앤태경이앤씨"
        assert plan("케이엔태경이엔씨, 도화구조 보안.xlsx", fl)[0] is None
        assert plan("폴라멜로 인보이스.pdf", fl)[0] is None
        assert plan("대광건화 카드.xls", fl)[0] == r"X\대광"
        assert plan("아무거나.xlsx", fl)[0] is None
        assert month_of("11월 원천세") == 11 and month_of("도화구조-202609") == 9 and month_of("20261117") is None
    finally:
        globals()["sub"] = sub_
    print("selftest 통과")


def main():
    if "--selftest" in sys.argv:
        return selftest()
    apply = "--apply" in sys.argv
    year = datetime.date.today().year
    if "--year" in sys.argv:
        year = int(sys.argv[sys.argv.index("--year") + 1])
    args = [a for i, a in enumerate(sys.argv[1:], 1) if not a.startswith("--") and sys.argv[i - 1] != "--year"]
    fl = firms(year)
    if not fl:
        sys.exit(f"거래처 폴더를 못 찾음: {BASES}")
    moves, left = [], []
    for p in files_from(args):
        d, why = plan(p, fl)
        if d and os.path.exists(os.path.join(d, os.path.basename(p))):
            d, why = None, "같은 이름 파일이 이미 있음"
        (moves if d else left).append((p, d, why))
    print(f"[{'실제' if apply else '미리보기'}] 옮길 것 {len(moves)}건, 확인필요 {len(left)}건\n")
    for p, d, why in moves:
        print(f"  옮김  {os.path.basename(p)}\n        → {os.path.relpath(d, ROOT)}  ({why})")
    for p, _, why in left[:40]:
        print(f"  남김  {os.path.basename(p)}  — {why}")
    if len(left) > 40:
        print(f"  … 남김 {len(left) - 40}건 더 (거래처 이름 없는 파일 대부분)")
    if SECRET[0]:
        print(f"  [보안] 인증서·보안 파일 {SECRET[0]}건은 손대지 않음")
    if not apply:
        print("\n미리보기만 했습니다. 실제로 옮기려면 --apply")
        return
    bad = 0
    for p, d, _ in moves:
        os.makedirs(d, exist_ok=True)
        dst = os.path.join(d, os.path.basename(p))
        try:
            shutil.move(p, dst)
        except OSError as e:  # 열려 있는 파일 등
            print(f"  [실패] {os.path.basename(p)}: {e}")
        ok = os.path.exists(dst) and not os.path.exists(p)
        bad += not ok
    print(f"\n[재검사] 옮긴 곳에 있고 원래 자리에 없음: {len(moves) - bad}/{len(moves)}건" + (" — 다른 건 위 [실패] 확인" if bad else ""))


if __name__ == "__main__":
    main()
