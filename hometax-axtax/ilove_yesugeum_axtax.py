# -*- coding: utf-8 -*-
"""명령: "예수금 분개" (아이러브안과 4대보험 예수금 분개 정리, 2026-12-16 사용자 지정, 화면지도 섹션 55)
아이러브안과의원 4대보험은 신한카드 자동이체(수수료 0.8%)로 나가고 납부 전표가 '차 25400 예수금 전액 / 대 10100 현금(신한카드)' 로 들어온다.
→ 건강보험 EDI '보험료 납부/미납내역'(건강·연금·고용) 과 대조해 전표마다 나눈다:
   차 25400 근로자 몫(그 달 급여 예수) + 회사·원장 몫(건강 81100·연금 81700·고용 82100) + 연체금 81700 + 카드수수료 83100(거래처 신한카드)
   산재가 예수금이면 82100 으로 계정만.
자료 폴더 debug_explore\\아이러브안과_4대보험예수금\\ 의 스크립트를 차례로 부른다(그 폴더 것이 본체):
  납부내역_건강/연금/고용.csv ← 사람이 띄운 공단 화면을 눈으로 읽어 적음(화면 '계' 줄과 합 대조). ★새 달이면 먼저 CSV 를 갱신.
  gl_dump.py(2026 일반전표 json) → compare.py(예수금대조_2026.xlsx) → preview.py(예수금나눔_미리보기.xlsx: 나눔/계정만/확인필요/완료)
  fix.py --apply(나눔·계정만만, 전표마다 재조회)
사용: python -I ilove_yesugeum_axtax.py                       미리보기(읽기만)
      python -I ilove_yesugeum_axtax.py --apply [--only 20260210:18] [--file 예수금나눔_미리보기2.xlsx]
                                                               ★사람이 '실제 수정' 한 뒤. 끝나면 일반전표 다시 읽어 재검사
금액은 화면에 안 씀(파일에만). 로그인은 사람."""
import sys, os, subprocess, time, argparse

sys.stdout.reconfigure(encoding="utf-8")
DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "아이러브안과_4대보험예수금")
T0 = time.time()


def run(*args):
    print(f"[{time.time() - T0:4.0f}초] {' '.join(args)}", flush=True)
    r = subprocess.run([sys.executable, "-I", *args], cwd=DIR, capture_output=True, text=True, encoding="utf-8")
    out = (r.stdout + r.stderr).strip().splitlines()
    print("\n".join("  " + x for x in out[-12:]), flush=True)
    if r.returncode:
        raise SystemExit(f"{args[0]} 실패 — 멈춤")


def main():
    ap = argparse.ArgumentParser(); ap.add_argument("--apply", action="store_true"); ap.add_argument("--only"); ap.add_argument("--file")
    a = ap.parse_args()
    for k in ("건강", "연금", "고용"):
        if not os.path.exists(os.path.join(DIR, f"납부내역_{k}.csv")):
            raise SystemExit(f"납부내역_{k}.csv 없음 — 공단 화면을 먼저 읽어 적을 것")
    if a.apply:
        extra = (["--only", a.only] if a.only else []) + (["--file", a.file] if a.file else [])
        run("fix.py", "--apply", *extra)
    run("gl_dump.py"); run("compare.py"); run("preview.py")
    print(f"[시간] {time.time() - T0:.0f}초 · 결과 {DIR}\\예수금나눔_미리보기.xlsx", flush=True)


if __name__ == "__main__":
    main()
