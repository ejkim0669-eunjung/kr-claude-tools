"""명령 "아이러브안과 수입금액작성" — 한 번에:
  ① 요양급여비_*월.xls 여러 개 → ok 요양급여비_첫월~끝월.xls   (ilove_yoyang_axtax.py)
  ② 의료급여비_*월.xls 여러 개 → ok 의료급여비_첫월~끝월.xls   (같은 스크립트, 양식으로 자동 판별)
  ③ 수입금액표 '의료수입금액 최종 YYYY' 에 진료월별 반영 + 장애인의료비는 지급월  (ilove_income_axtax.py)
각 단계는 저장 뒤 엑셀 재계산 값으로 받은 자료와 다시 대조(틀리면 멈춤). 같은 이름 ok 파일이 있으면 재검사해서 맞으면 재사용.
수입금액표는 빈 칸만 채움(노란색, 백업 남김). 기존 값과 자료가 다른 칸은 안 바꾸고 목록만 → 사람이 정하면
  python -I ilove_income_axtax.py 표 ok요양 ok의료 --jang 장애인 --overwrite 칸,칸 --apply
사용: python -I ilove_income_all_axtax.py [--dir 자료폴더] [--dry]
  --dry : ①② 는 만들고(새 파일이라 안전) ③ 은 미리보기만
금액은 찍지 않음(칸 이름·줄 수만).
"""
import argparse, glob, os, re, subprocess, sys, time

HOME = os.path.join(os.path.expanduser("~"), "Desktop")
DATA_DIR = os.path.join(HOME, "안과 추가자료")                       # 새 자료를 두는 곳, 결과 ok 파일도 여기
BASE = os.path.join(HOME, "2026년 귀속 결산", "아이러브 안과 매출")
YO_TPL = os.path.join(BASE, "ok 요양급여비_1월~8월.xls")              # 요양 양식 (시트 3개)
ME_TPL = os.path.join(BASE, "ok 의료급여비_1월~6월.xls")              # 의료 양식 (시트 2개)
TABLE = os.path.join(BASE, "아이러브안과 수입금액 내역 2026년귀속.xlsx")
HERE = os.path.dirname(os.path.abspath(__file__))


def sources(folder, word):
    """'요양급여비_1~3월.xls' 같은 원자료(앞에 ok 없는 것)를 첫 달 순으로."""
    fs = [f for f in glob.glob(os.path.join(folder, f"{word}_*.xls"))
          if not os.path.basename(f).startswith("ok ")]
    key = lambda f: int(re.search(r"_(\d+)", os.path.basename(f)).group(1))
    return sorted(fs, key=key)


def run(args):
    t = time.time()
    r = subprocess.run([sys.executable, "-I"] + args, capture_output=True, text=True, encoding="utf-8", errors="replace")
    out = (r.stdout or "") + (r.stderr or "")
    print(out.rstrip())
    print(f"  ({time.time() - t:.0f}초)")
    if r.returncode != 0:
        sys.exit("↑ 이 단계에서 멈춤")
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", default=DATA_DIR)
    ap.add_argument("--dry", action="store_true")
    a = ap.parse_args()
    for p in (YO_TPL, ME_TPL, TABLE, a.dir):
        if not os.path.exists(p):
            sys.exit(f"없음: {p}")
    yo, me = sources(a.dir, "요양급여비"), sources(a.dir, "의료급여비")
    jang = [f for f in glob.glob(os.path.join(a.dir, "장애인의료비_*.xls"))]
    print("요양:", [os.path.basename(f) for f in yo])
    print("의료:", [os.path.basename(f) for f in me])
    print("장애인:", [os.path.basename(f) for f in jang])
    if not yo or not me:
        sys.exit("요양급여비·의료급여비 자료가 폴더에 있어야 함")
    if len(jang) > 1:
        sys.exit("장애인의료비 파일이 여러 개 — 하나만 두기")

    made = {}
    for kind, tpl, src in (("요양", YO_TPL, yo), ("의료", ME_TPL, me)):
        print(f"\n== ① {kind}급여비 정리")
        out = run([os.path.join(HERE, "ilove_yoyang_axtax.py"), tpl, *src, "--outdir", a.dir, "--reuse"])
        made[kind] = re.search(r"결과파일=(.+)", out).group(1).strip()

    print("\n== ③ 수입금액표 반영" + (" (미리보기)" if a.dry else ""))
    args = [os.path.join(HERE, "ilove_income_axtax.py"), TABLE, made["요양"], made["의료"]]
    if jang:
        args += ["--jang", jang[0]]
    if not a.dry:
        args.append("--apply")
    run(args)
    print("\n결과:", made["요양"], "/", made["의료"], "/", TABLE)


if __name__ == "__main__":
    main()
