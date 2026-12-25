# -*- coding: utf-8 -*-
"""명령: "지도 점검" — 스크립트 ↔ 지도(코드지도·화면지도·명령상세·CLAUDE.md) 대조. 읽기만, 사이트 안 건드림.
사용: python -I map_check_axtax.py [--selftest]      문제가 있으면 종료코드 1
보는 것: ①지도에 없는 스크립트·작업 폴더 ②CLAUDE.md 에 있는데 없는 스크립트·섹션 ③깨진 글자 ④파이썬 문법
못 보는 것: 적힌 설명이 맞는지, 위하고·홈택스에 넣은 값이 맞는지 (그건 각 명령의 재검사)."""
import ast, os, re, sys, warnings

HERE = os.path.dirname(os.path.abspath(__file__))
MEM = os.path.expanduser(r"~\.claude\projects\C--hometax-axtax\memory")
BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\ufffd]")   # 경로 '\a'·'\1' 이 이스케이프로 깨진 흔적


def has(name, text):
    """이름이 통째로 있을 때만 — probe 가 probe_2025 에 걸리지 않게."""
    return re.search(rf"(?<![A-Za-z0-9_]){re.escape(name)}(?![A-Za-z0-9_])", text) is not None


def read(path):
    with open(path, encoding="utf-8-sig", errors="replace") as f:
        return f.read()


def syntax(path):
    try:
        with open(path, "rb") as f:
            ast.parse(f.read())
    except (SyntaxError, ValueError) as e:
        return f"문법 오류: {os.path.relpath(path, HERE)} — {e}"


def check():
    docs = {n: read(os.path.join(HERE, n)) for n in ("코드지도.md", "화면지도.md", "명령상세.md", "CLAUDE.md")}
    code, allmaps, index = docs["코드지도.md"], "\n".join(docs.values()), docs["CLAUDE.md"]
    dbg = os.path.join(HERE, "debug_explore")
    top = [f for f in os.listdir(HERE) if f.endswith(".py")]
    loose = [f for f in os.listdir(dbg) if f.endswith(".py")]
    dirs = {d: [os.path.join(r, f) for r, _, fs in os.walk(os.path.join(dbg, d)) for f in fs if f.endswith(".py")]
            for d in os.listdir(dbg) if os.path.isdir(os.path.join(dbg, d)) and d != "__pycache__"}
    dirs = {d: fs for d, fs in dirs.items() if fs}

    out = [f"코드지도에 없음: {f}" for f in top if not has(f[:-3], code)]
    out += [f"지도에 없음: debug_explore\\{f}" for f in loose if not has(f[:-3], allmaps)]
    out += [f"지도에 없음: 폴더 debug_explore\\{d}" for d in dirs if d not in allmaps]
    names = {os.path.basename(f) for fs in dirs.values() for f in fs} | set(top) | set(loose)
    out += [f"CLAUDE.md 에 있는데 파일 없음: {f}" for f in sorted(set(re.findall(r"(?<!\w)[A-Za-z0-9]\w*\.py", index, re.A)) - names)]
    out += [f"CLAUDE.md 에 있는데 화면지도에 없음: 섹션 {n}" for n in sorted(set(re.findall(r"섹션 (\d+)", index)), key=int)
            if not re.search(rf"^#+ .*섹션 {n}(?!\d)", docs["화면지도.md"], re.M)]
    for f in os.listdir(MEM):
        if f.endswith(".md"):
            docs["기억\\" + f] = read(os.path.join(MEM, f))
    out += [f"깨진 글자: {n} {i}줄" for n, t in docs.items() for i, l in enumerate(t.split("\n"), 1) if BAD.search(l)]
    paths = [os.path.join(HERE, f) for f in top] + [os.path.join(dbg, f) for f in loose] + sum(dirs.values(), [])
    out += filter(None, map(syntax, paths))
    return out, f"스크립트 {len(top)} · 조사 조각 {len(loose)} · 작업 폴더 {len(dirs)} · 문법 본 파일 {len(paths)}"


def selftest():
    assert has("probe", "a\\probe.py") and not has("probe", "probe_2025.py") and not has("a_b", "a_b_백업.py".replace("_백업", "_c"))
    assert BAD.search("debug_explore\arisem.py") and BAD.search("바탕화면\1. 김은정") and not BAD.search("탭\t 한글 ★ → \\a")
    print("자체검사 통과")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    warnings.simplefilter("ignore")
    if "--selftest" in sys.argv:
        selftest(); sys.exit()
    bad, summary = check()
    print("\n".join(bad))
    print(f"[지도 점검] {summary} → " + (f"문제 {len(bad)}건" if bad else "빠진 것 없음"))
    sys.exit(bool(bad))
