# -*- coding: utf-8 -*-
"""자동전표 전송을 '열린 탭의 회사 확인'을 붙여 실행 (2026-12-25). 인자는 wehago_autoslip_send_axtax.py 와 같다.
★--apply 는 쓰기. 다른 작업의 탭이 잘못 잡히면 그 회사·항목은 고치지 않고 멈춤으로 남긴다.
python -I -u debug_explore/autoslip_safe_run.py --apply --left   /  --check (자체 점검)"""
import datetime, json, os, re, sys, unicodedata
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import wehago_autoslip_send_axtax as A

cur = {"name": None, "title": None}
old_login, old_open = A.is_login, A.open_smarta


def key(s):
    return re.sub(r"\(주\)|주식회사|유한회사|[()\s]", "", unicodedata.normalize("NFKC", s))


def similar(name, firm):
    """명단 상호와 제목 상호: 이어진 3글자(68번은 앞말이 다름)"""
    n, h = key(name), key(firm)
    return bool(h) and any(n[i:i + 3] in h for i in range(max(1, len(n) - 2)))


def is_login(pg):
    """원본은 새 탭을 열 때마다 is_login 을 부른다 → 그 자리에서 회사도 확인"""
    if old_login(pg):
        return True
    if "smarta.wehago.com" in pg.url:
        for _ in range(20):
            if " - " in pg.title():
                break
            pg.wait_for_timeout(500)
        firm = pg.title().split(" - ", 1)[1] if " - " in pg.title() else ""
        ok = key(firm) == key(cur["title"]) if cur["title"] else similar(cur["name"], firm)
        if not ok:
            raise A.Fail("열린 탭의 회사가 다름(또는 제목 못 읽음) — 손대지 않음")
        cur["title"] = firm
    return False


def open_smarta(ctx, main, biz, name, row=None):
    cur.update(name=name, title=None)
    return old_open(ctx, main, biz, name, row)


old_dups = A.transfer_dups


def transfer_dups(allrows):
    """--dry 때: 전송완료(2)인데 거래처코드 없는 통장 줄을 회사별로 저장(읽기만, 원본은 이 줄을 '못찾음'에 다 세지 않음)"""
    if "--dry" in sys.argv:
        rows = [dict(r, acct=k + 1) for k, ra in enumerate(allrows) for r in ra if r["st"] == "2" and not r["code"]]
        with open(BLANK, "a", encoding="utf-8") as f:
            f.write(json.dumps({"name": cur["name"], "sent": sum(r["st"] == "2" for ra in allrows for r in ra), "rows": rows}, ensure_ascii=False) + "\n")
    return old_dups(allrows)


old_survey = A.survey


def survey(sa):
    """--dry --items 통장: 미처리 0건이어도 통장 화면을 열어 전송완료 줄을 읽게 한다"""
    cards = old_survey(sa)
    if "--dry" in sys.argv and "통장" in sys.argv:
        cards = [c[:4] + (max(c[4], 1),) if c[0] == "통장" else c for c in cards]
    return cards


A.survey = survey
BLANK = os.path.join(os.path.dirname(os.path.abspath(__file__)), f"autoslip_빈코드_{datetime.datetime.now():%Y%m%d_%H%M}.jsonl")
A.is_login, A.open_smarta, A.transfer_dups = is_login, open_smarta, transfer_dups

if __name__ == "__main__":
    if sys.argv[1:] == ["--check"]:
        assert similar("㈜가나다라", "주식회사 가나다라") and not similar("㈜가나다라", "(주)마바사아") and not similar("가나다", "")
        print("점검 통과")
    else:
        A.main()
