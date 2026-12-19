# -*- coding: utf-8 -*-
"""결산준비 공통: 회사 = 환경변수 AX_FIRM(settlement_prep_axtax.py --firm 이 넣음) → 설정\\<상호>.json, 자료\\<상호>\\.
저장 위치 = 설정 outdir(바탕화면 기준 상대 경로, 없으면 바탕화면). 같은 이름이 있으면 덮지 않고 _HHMM(사람이 손본 파일 보호)."""
import os, sys, json, datetime
HERE = os.path.dirname(os.path.abspath(__file__))
FIRM = os.environ.get("AX_FIRM") or sys.exit("AX_FIRM 없음 — settlement_prep_axtax.py --firm 으로 돌리기")
CONF_PATH = os.path.join(HERE, "설정", FIRM + ".json")
if not os.path.exists(CONF_PATH): sys.exit(f"설정 없음: {CONF_PATH}")
CONF = json.load(open(CONF_PATH, encoding="utf-8"))
NAME = CONF.get("name", FIRM)          # 위하고 화면에 보이는 글자(탭 찾기)
FULL = CONF.get("full", NAME)          # 엑셀 제목에 쓰는 이름
DATA = os.path.join(HERE, "자료", FIRM); os.makedirs(DATA, exist_ok=True)
DESK = os.path.join(os.path.expanduser("~"), "Desktop")
OUTDIR = os.path.join(DESK, CONF["outdir"]) if CONF.get("outdir") else DESK
if not os.path.isdir(OUTDIR): OUTDIR = DESK
REC = os.path.join(DATA, "last_out.json")
TODAY = f"{datetime.date.today():%Y%m%d}"

def p(name): return os.path.join(DATA, name)

def load(name): return json.load(open(p(name), encoding="utf-8"))

def save(name, obj): json.dump(obj, open(p(name), "w", encoding="utf-8"), ensure_ascii=False, default=str)

def last():
    return json.load(open(REC, encoding="utf-8")) if os.path.exists(REC) else {}

def out(kind, name):
    path = os.path.join(OUTDIR, name)
    if os.path.exists(path):
        b, e = os.path.splitext(path); path = f"{b}_{datetime.datetime.now():%H%M}{e}"
        if os.path.exists(path): sys.exit(f"[멈춤] {path} 도 있음 — 1분 뒤 다시")
    r = last(); r[kind] = path; json.dump(r, open(REC, "w", encoding="utf-8"), ensure_ascii=False)
    return path

def mine(page):   # 이 회사 SmartA 회계 탭인지
    return "smarta.wehago.com/#/smarta/account" in page.url and NAME in page.locator("body").inner_text()[:3000]
