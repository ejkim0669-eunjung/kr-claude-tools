# -*- coding: utf-8 -*-
"""한미 결산 결과 저장 위치: 바탕화면\\2026년 귀속 결산\\한미에프엔에프(사용자가 옮겨 둔 곳, 2026-12-18), 없으면 바탕화면.
같은 이름이 있으면 덮지 않고 _HHMM 을 붙임(사람이 손본 파일 보호). 마지막으로 쓴 경로는 last_out.json 에 남김."""
import os, json, datetime
HERE = os.path.dirname(os.path.abspath(__file__))
DESK = os.path.join(os.path.expanduser("~"), "Desktop")
OUTDIR = os.path.join(DESK, "2026년 귀속 결산", "한미에프엔에프")
if not os.path.isdir(OUTDIR): OUTDIR = DESK
REC = os.path.join(HERE, "last_out.json")

def last():
    return json.load(open(REC, encoding="utf-8")) if os.path.exists(REC) else {}

def out(kind, name):
    p = os.path.join(OUTDIR, name)
    if os.path.exists(p):
        b, e = os.path.splitext(p); p = f"{b}_{datetime.datetime.now():%H%M}{e}"
        if os.path.exists(p): raise SystemExit(f"[멈춤] {p} 도 있음 — 1분 뒤 다시")
    r = last(); r[kind] = p; json.dump(r, open(REC, "w", encoding="utf-8"), ensure_ascii=False)
    return p
