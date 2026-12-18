"""일정메모 — 바탕화면\\클로드 ai\\일정메모.md 를 지금 형식 그대로 읽고 쓴다.

  python -I schedule_memo_axtax.py show [--all]            오늘 이후(--all 전체) 보기
  python -I schedule_memo_axtax.py add 2027-01-22 "할 일" [-d 세부 ...] [--deadline]
      → 제목 끝에 〔기한 날짜〕, 그리고 클로드 ai\일정\'기한일 제목.md' 따로 저장
  python -I schedule_memo_axtax.py done 4                  4번을 [완료] 로
  python -I schedule_memo_axtax.py --selftest

형식(2026-12-16 사용자 확정): '### ■ YYYY-MM-DD (요일)[  꼬리]' 날짜 머리,
'[ ] N. 제목' 할 일 + 7칸 들여쓴 '- 세부', 번호는 파일 전체 위→아래 순서.
쓰기 전에 원본이 읽고-다시쓰기로 똑같이 나오는지 먼저 확인하고, 다르면 손대지 않는다.
"""
import argparse, datetime as dt, re, sys
from pathlib import Path

MEMO = Path.home() / "Desktop" / "클로드 ai" / "일정메모.md"
WD = "월화수목금토일"
SEC = re.compile(r"^### ■ (\d{4}-\d{2}-\d{2}) \(.\)(.*)$")
ITEM = re.compile(r"^\[( |완료)\] (\d+)\. (.*)$")
IND = " " * 7


def parse(text):
    lines = text.split("\n")
    head, secs, cur = [], [], None
    for ln in lines:
        m = SEC.match(ln)
        if m:
            cur = {"date": m.group(1), "tail": m.group(2), "items": []}
            secs.append(cur)
        elif cur is None:
            head.append(ln)
        elif ITEM.match(ln):
            cur["items"].append([ln])
        elif cur["items"]:
            cur["items"][-1].append(ln)
        elif ln.strip():
            raise ValueError(f"날짜 머리와 할 일 사이에 모르는 줄: {ln!r}")
    for s in secs:
        for it in s["items"]:
            while it and not it[-1].strip():
                it.pop()
    return head, secs


def render(head, secs):
    out = list(head)
    for s in secs:
        d = dt.date.fromisoformat(s["date"])
        out += [f"### ■ {s['date']} ({WD[d.weekday()]}){s['tail']}", ""]
        for it in s["items"]:
            out += it + [""]
    return "\n".join(out)


def renumber(secs):
    n = 0
    for s in secs:
        for it in s["items"]:
            n += 1
            m = ITEM.match(it[0])
            it[0] = f"[{m.group(1)}] {n}. {m.group(3)}"


def add(secs, date, title, details=(), deadline=False):
    dt.date.fromisoformat(date)  # 날짜 형식 검사
    sec = next((s for s in secs if s["date"] == date), None)
    if sec is None:
        sec = {"date": date, "tail": "  ★마감" if deadline else "", "items": []}
        secs.append(sec)
        secs.sort(key=lambda s: s["date"])
    elif deadline and "★마감" not in sec["tail"]:
        sec["tail"] += "  ★마감"
    sec["items"].append([f"[ ] 0. {title}  〔기한 {date}〕"] + [f"{IND}- {x}" for x in details])
    renumber(secs)


def item_file(date, title, details=(), today=None):
    """추가한 일정 하나를 '일정\\기한일 제목.md' 로 따로 남긴다(2026-12-16 사용자 요청)."""
    d = dt.date.fromisoformat(date)
    name = re.sub(r'[\\/:*?"<>|]', "_", f"{date} {title}")[:120] + ".md"
    body = [f"# {title}", "", f"기한일: {date} ({WD[d.weekday()]})",
            f"등록일: {today or dt.date.today().isoformat()}", ""] + [f"- {x}" for x in details]
    return name, "\n".join(body) + "\n"


def done(secs, no):
    hits = [it for s in secs for it in s["items"] if ITEM.match(it[0]).group(2) == str(no)]
    if len(hits) != 1:
        raise SystemExit(f"{no}번 할 일이 정확히 하나가 아님({len(hits)}개) — 멈춤")
    it = hits[0]
    it[0] = "[완료]" + it[0][3:] if it[0].startswith("[ ]") else it[0]
    return it[0]


def show(secs, all_=False):
    today = dt.date.today().isoformat()
    picked = [s for s in secs if all_ or s["date"] >= today]
    left = sum(1 for s in picked for it in s["items"] if it[0].startswith("[ ]"))
    print(f"{'전체' if all_ else '오늘(' + today + ') 이후'} 일정 — 남은 할 일 {left}건\n")
    for s in picked:
        d = dt.date.fromisoformat(s["date"])
        print(f"■ {s['date']} ({WD[d.weekday()]}){s['tail']}")
        for it in s["items"]:
            print("\n".join(it))
        print()


def selftest():
    sample = ("# 일정메모\n\n## 일정\n\n### ■ 2027-01-02 (토)  ※ 메모\n\n[ ] 1. 가\n       - 세부\n\n"
              "       [묶음]\n         줄\n\n### ■ 2027-01-22 (금)  ★마감\n\n[ ] 2. 나\n")
    h, s = parse(sample)
    assert render(h, s) == sample, "읽고-다시쓰기 불일치"
    add(s, "2027-01-10", "다", ["x"], deadline=True)
    assert [x["date"] for x in s] == ["2027-01-02", "2027-01-10", "2027-01-22"]
    assert s[1]["items"][0][0] == "[ ] 2. 다  〔기한 2027-01-10〕" and s[2]["items"][0][0] == "[ ] 3. 나"
    assert s[1]["tail"] == "  ★마감"
    assert done(s, 3) == "[완료] 3. 나"
    h2, s2 = parse(render(h, s))
    assert render(h2, s2) == render(h, s)
    n, b = item_file("2027-03-02", "가/나: 다", ["x"], today="2026-12-16")
    assert n == "2027-03-02 가_나_ 다.md" and "기한일: 2027-03-02 (화)" in b and "등록일: 2026-12-16" in b
    print("selftest OK")


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("cmd", nargs="?", choices=["show", "add", "done"], default="show")
    ap.add_argument("args", nargs="*")
    ap.add_argument("-d", "--detail", action="append", default=[])
    ap.add_argument("--deadline", action="store_true")
    ap.add_argument("--all", action="store_true")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    text = MEMO.read_text(encoding="utf-8")
    head, secs = parse(text)
    if render(head, secs) != text:
        raise SystemExit("일정메모.md 형식이 예상과 달라 손대지 않음 — 파일을 사람이 확인")
    if a.cmd == "show":
        return show(secs, a.all)
    if a.cmd == "add":
        if len(a.args) != 2:
            raise SystemExit('add 날짜 "할 일" 로 쓴다')
        add(secs, a.args[0], a.args[1], a.detail, a.deadline)
        name, body = item_file(a.args[0], a.args[1], a.detail)
        f = MEMO.parent / "일정" / name
        f.parent.mkdir(exist_ok=True)
        if f.exists():
            raise SystemExit(f"같은 이름 파일이 이미 있음 — 멈춤: {f}")
        f.write_text(body, encoding="utf-8")
        assert f.read_text(encoding="utf-8") == body, "일정 파일 재검사 불일치"
        print(f"따로 저장: {f}")
    else:
        print(done(secs, a.args[0]))
    new = render(head, secs)
    MEMO.write_text(new, encoding="utf-8")
    h2, s2 = parse(MEMO.read_text(encoding="utf-8"))  # 저장 뒤 재검사
    assert render(h2, s2) == new, "저장본 재검사 불일치"
    print(f"저장: {MEMO}")
    show(secs)


if __name__ == "__main__":
    main()
