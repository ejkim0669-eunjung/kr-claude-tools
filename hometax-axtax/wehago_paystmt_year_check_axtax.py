# -*- coding: utf-8 -*-
"""연말정산 및 지급명세서 엑셀 ↔ 위하고 원천 1~12월 통째 대조 — 읽기 단계 (위하고 조회만, 엑셀 안 고침, 2026-12-25).
회사마다 SmartA 를 한 번 열어 1~12월을 한꺼번에 읽고 합계만 debug_explore\\지급명세서재점검\\값\\<시트이름>.json 에 남긴다(사람별 자료는 안 남김).
  근로 = 월별급상여수당지급현황 SWSA0105 귀속기준: 전체 탭(사원별 지급·공제 합) + 사원별 탭(항목별) — 두 탭 합이 다르면 실패.
         과세/비과세 표시는 급여자료입력 SWSA0101 data_3 의 fg_tax (그 달 합도 맞춰 봄)
  사업·기타(이자·배당)·퇴직·일용 = wehago_paystmt_sheet_axtax 의 검증된 부품
사용: python -I wehago_paystmt_year_check_axtax.py --sheets 6 [--part 근로|그외]   (이미 읽은 것은 건너뜀, --redo)
"""
import sys, os, re, json, time, argparse
import openpyxl
from playwright.sync_api import sync_playwright
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wehago_paystmt_sheet_axtax as S

Y = 2026
XLSX = S.XLSX.replace("지급명세서.xlsx", "지급명세서 수정.xlsx")
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_explore", "지급명세서재점검", "값")
f0 = lambda v: round(float(v or 0))
_by_month = S.by_month


def by_month_corp(rows, dk, pk, amt, inc, inh):
    """이자·배당을 받는 쪽이 법인이면 세액이 소득세(am_income)가 아니라 법인세(am_corp) 칸에 있음 → 더해서 읽음 (4번 시트, 2026-12-25)."""
    if inc == "am_income":
        rows = [{**x, inc: (x.get(inc) or 0) + (x.get("am_corp") or 0)} for x in rows]
    return _by_month(rows, dk, pk, amt, inc, inh)


S.by_month = by_month_corp


def wait_for(sa, cond, sec=15):
    end = time.time() + sec
    while time.time() < end:
        if cond():
            return True
        sa.wait_for_timeout(150)
    return False


def click_query(sa):
    sa.get_by_role("button", name="조회", exact=True).locator("visible=true").first.click()


class NextYear(RuntimeError):
    pass


def pay_month(sa, m, nth=0):
    """급여자료입력 m월 귀속 nth 번째 지급일 → (항목 [(이름, fg_tax, 금액)], 지급일 [(날짜, 인원)])."""
    d, days = S.paydays(sa, Y, m)
    if d is None:
        raise RuntimeError(days)
    idx = [i for i, x in enumerate(days) if int(x.get("num") or 0) > 0]
    if not idx:
        raise RuntimeError(f"{m}월 지급일 없음")
    if not str(days[idx[nth % len(idx)]]["dt_pay"]).startswith(str(Y)):   # 고르면 '작업년도 이후' 확인창이 뜸 → 안 고름
        raise NextYear(f"{m}월 지급일이 다음 해")
    i = idx[nth % len(idx)]; dpr = sa.evaluate("devicePixelRatio"); box = d.locator("canvas").first.bounding_box()
    sa.mouse.click(box["x"] + 60, box["y"] + (35 + 35 * (i + 0.5)) / dpr); sa.wait_for_timeout(500)
    d.locator("button.SAOverConfirm", has_text="확인").click(); sa.wait_for_timeout(2000)
    with sa.expect_response(lambda r: "/swsa0101/pay/" in r.url, timeout=20000) as rr:
        click_query(sa)
    j = rr.value.json()
    if {str(x.get("dt_pay")).replace("-", "") for x in j.get("data_1", [])} != {str(days[i]["dt_pay"]).replace("-", "")}:
        raise RuntimeError(f"{m}월 지급일 고르기 실패")
    nm = next((k for k in ("nm_allow", "nm_tax", "nm_code", "nm_pay") if j.get("data_3") and k in j["data_3"][0]), None)
    if not nm:
        raise RuntimeError(f"data_3 항목 이름 키 모름 {list((j.get('data_3') or [{}])[0])}")
    return [(str(x[nm]).strip(), str(x["fg_tax"]).strip(), f0(x["am_tax"])) for x in j["data_3"]], [(str(days[k]["dt_pay"]), int(days[k]["num"])) for k in idx]


def by_month_direct(sa, mon):
    """같은 이름 항목이 과세·비과세 둘 다인 회사 → 달마다 지급일을 모두 열어 fg_tax 로 바로 합. 못 본 달은 None."""
    out = {}
    for m in (m for m in mon if mon[m]["인원"]):
        t, n, i = {"과세": 0, "비과세": 0}, 1, 0
        try:
            while i < n:
                sa.reload(); sa.wait_for_timeout(5000); S.close_popups(sa)
                rows, days = pay_month(sa, m, i); n = len(days); i += 1
                for _, fg, v in rows:
                    t["과세" if fg == "1" else "비과세"] += v
        except NextYear:
            out[m] = None; continue
        if sum(t.values()) != mon[m]["지급"]:
            raise RuntimeError(f"{m}월 급여자료입력 합 ≠ 현황 합")
        out[m] = t
    return out


def read_pay(sa):
    """SWSA0105 화면이 열린 탭 → 월별 근로 합계."""
    det, info, lists = {}, {}, []

    def on(r):
        if "/swsa0105/" not in r.url:
            return
        try:
            j = r.json()
        except Exception:
            return
        if "/detail" in r.url:
            g = j.get("grp1") or []
            mm = re.search(r"\[([^\]]*)\]\s*$", str(g[0].get("nm_name") or "")) if g else None
            if mm:
                det[mm.group(1).strip()] = j
        elif "/info/" in r.url:
            for x in j or []:
                info[str(x["cd_emp"]).strip()] = str(x.get("da_retire") or "")
        else:
            lists.append((r.url, j))
    sa.on("response", on)
    click_query(sa)
    if not wait_for(sa, lambda: any("/total/" in u for u, _ in lists)):
        raise RuntimeError("전체 탭 응답 없음")
    u, tot = next(x for x in lists if "/total/" in x[0])
    if f"dm_fndbegin={Y}01" not in u or f"dm_fndend={Y}12" not in u or "search_type=0" not in u:
        raise RuntimeError("전체 탭 조회 조건이 1~12월·귀속기준 아님")
    tot = [x for x in tot if str(x.get("cd_emp") or "").strip()]
    mon = {m: dict(지급=0, 공제=0, 인원=0) for m in range(1, 13)}
    for x in tot:
        for m in mon:
            j, g = f0(x[f"mon_{m:02d}_ji"]), f0(x[f"mon_{m:02d}_gong"])
            mon[m]["지급"] += j; mon[m]["공제"] += g; mon[m]["인원"] += bool(j or g)
    if not any(v["인원"] for v in mon.values()):
        S.close_alerts(sa)
        return dict(월={}, 사원=len(tot))
    sa.wait_for_timeout(1500)
    sa.locator("button.WSC_LUXButton", has_text="사원별").first.click(); sa.wait_for_timeout(1200)
    lists.clear(); det.clear()
    click_query(sa)
    if not wait_for(sa, lambda: any("code_type=0" in u for u, _ in lists)):
        raise RuntimeError("사원별 탭 목록 응답 없음")
    emps = [str(e["cd_emp"]).strip() for e in next(j for u, j in lists if "code_type=0" in u)]
    if len(set(emps)) != len(emps):
        raise RuntimeError("사원코드 중복")
    sa.wait_for_timeout(1200)
    box = sa.locator("canvas:visible").first.bounding_box(); dpr = sa.evaluate("devicePixelRatio")
    sa.mouse.click(box["x"] + 60, box["y"] + (35 + 17.5) / dpr)
    if not wait_for(sa, lambda: emps[0] in det, 4) and len(emps) > 1:
        sa.keyboard.press("ArrowDown"); wait_for(sa, lambda: emps[1] in det, 8); sa.keyboard.press("ArrowUp")
    if not wait_for(sa, lambda: emps[0] in det, 8):
        raise RuntimeError("첫 사원 응답 없음")
    for e in emps[1:]:
        sa.keyboard.press("ArrowDown")
        if not wait_for(sa, lambda: e in det, 10):
            raise RuntimeError("사원 줄 응답 없음")
        sa.wait_for_timeout(200)
    items = {}      # (이름) → {월: 합}
    settle = {m: dict(인원=0, 소득세=0, 주민세=0, 누계지급=0) for m in range(1, 13)}
    for e in emps:
        g1 = det[e]["grp1"]; per = {}
        for x in g1:
            n = str(x["nm_code"]).strip()
            for m in range(1, 13):
                v = f0(x.get(f"mon_{m}")); per[n, m] = per.get((n, m), 0) + v
                d = items.setdefault(n, {}); d[m] = d.get(m, 0) + v
        rt = re.sub(r"\D", "", info.get(e, ""))
        if rt[:4] == str(Y):        # 올해 퇴사자: 퇴사월·정산세액·누계 지급 (중도퇴사 구역 확인용)
            m = int(rt[4:6]); s = settle[m]; s["인원"] += 1
            row = next((x for x in tot if str(x["cd_emp"]).strip() == e), None)
            s["누계지급"] += f0(row["total_ji"]) if row else 0
            for k in range(1, 13):
                s["소득세"] += per.get(("연말정산소득세", k), 0); s["주민세"] += per.get(("연말정산지방소득세", k), 0)
    # 과세 표시: 급여 있는 마지막 달부터, 값 있는 항목의 표시를 다 알 때까지 (최대 3달)
    names = [str(x["nm_code"]).strip() for x in det[emps[0]]["grp1"]]
    ded_at = names.index("국민연금") if "국민연금" in names else len(names)
    pays = [n for n in dict.fromkeys(names[:ded_at]) if any(items[n].values())]
    for m in mon:
        if sum(items[n].get(m, 0) for n in pays) != mon[m]["지급"]:
            raise RuntimeError(f"{m}월 사원별 항목 합 ≠ 전체 탭 지급 합")
    sa.evaluate("u => { location.href = u }", re.sub(r"/SW[A-Z]{2}\d{4}\?", "/SWSA0101?", sa.url)); sa.wait_for_timeout(4000)
    S.close_popups(sa)
    flag, proof, tried = {"기본급": "과세", "상여": "과세"}, [], 0     # 위하고 고정 항목
    used, late, mixed = {}, set(), set()
    while tried < 4:       # 표시 모르는 항목이 가장 많은 달부터 (없으면 한 달은 두 화면 대조용으로)
        need = [n for n in pays if n not in flag]
        if tried and not need:
            break
        m = max((m for m in mon if mon[m]["인원"] and m not in late), key=lambda m: (sum(bool(items[n].get(m)) for n in need), -used.get(m, 0), m))
        if tried:      # 지급일을 한 번 고르면 목록이 걸러짐 → 화면 새로
            sa.reload(); sa.wait_for_timeout(5000); S.close_popups(sa)
        try:
            rows, days = pay_month(sa, m, used.get(m, 0))
        except NextYear:
            late.add(m); tried += 1; continue
        tried += 1; used[m] = used.get(m, 0) + 1
        for n, fg, v in rows:
            k = "과세" if fg == "1" else "비과세"
            if v or n not in flag:
                if flag.get(n, k) != k and v:
                    mixed.add(n)
                flag[n] = k
        same = len(days) == 1 and sum(v for *_, v in rows) == mon[m]["지급"]
        proof.append(dict(월=m, 지급일=days, 두화면같음=same if len(days) == 1 else "지급일 여러 개"))
    unknown = [n for n in pays if n not in flag]
    direct = by_month_direct(sa, mon) if mixed or unknown else {}
    if direct:
        unknown = [f"{m}월(지급일이 다음 해)" for m, v in direct.items() if v is None]
    res = {}
    for m in mon:
        if not mon[m]["인원"]:
            continue
        g = lambda k: (direct[m] or {}).get(k) if direct else sum(items[n].get(m, 0) for n in pays if flag.get(n) == k)
        res[m] = dict(인원=mon[m]["인원"], 과세=g("과세"), 비과세=g("비과세"), 총지급=mon[m]["지급"],
                      소득세=items.get("소득세", {}).get(m, 0), 주민세=items.get("지방소득세", {}).get(m, 0),
                      비과세항목={} if direct else {n: items[n][m] for n in pays if flag.get(n) == "비과세" and items[n].get(m)})
    공제 = {n: {m: v for m, v in d.items() if v} for n, d in items.items() if n not in pays and any(d.values())}
    return dict(월=res, 공제항목=공제, 사원=len(emps), 증명=proof, 표시모름=unknown, 퇴사={m: v for m, v in settle.items() if v["인원"]})


def daily_year(sa, title):
    """일용 1~12월 (귀속월). 월별 회사는 응답 하나로, 일괄 회사는 달마다."""
    sa, d = S.read_daily(sa, Y, 1, S.DAILY_MODE.get(title))
    if isinstance(d, str):
        return sa, d
    out = {f"{Y}01": d}
    body = S._daily_monthly if sa.daily_mode == "월별" else S._daily_body
    if sa.daily_mode == "월별":     # 응답 하나에 1~12월이 다 있음 — 같은 응답으로 달만 바꿔 읽음
        with sa.expect_response(lambda r: "swsa0120/total_01" in r.url, timeout=25000) as rr:
            click_query(sa)
        j = rr.value.json() or {}
        for x in (j.get("grp1") if isinstance(j, dict) else None) or []:
            if re.fullmatch(r"\d{6}", str(x.get("ym_pay"))):
                k = str(x["ym_rvrs"]); v = dict(인원=f0(x["emp_count"]), 금액=f0(x["total_pay"]), 소득세=f0(x["sum_incomtax"]), 주민세=f0(x["sum_resitax"]))
                if k in out and out[k] != v and k != f"{Y}01":
                    return sa, f"귀속 {k} 줄 여러 개"
                out[k] = v
        return sa, out
    for m in range(2, 13):
        d = S._safe(body, sa, Y, m)
        if isinstance(d, str):
            return sa, f"{m}월: {d}"
        out[f"{Y}{m:02d}"] = d; time.sleep(1.5)
    return sa, out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--sheets", type=int, nargs="*", default=[])
    ap.add_argument("--part", choices=["근로", "그외", "전체"], default="전체")
    ap.add_argument("--redo", action="store_true")
    a = ap.parse_args()
    os.makedirs(OUT, exist_ok=True)
    roster = [(S.norm(r[2]), re.sub(r"\D", "", str(r[3] or ""))) for r in
              openpyxl.load_workbook(S.LIST, data_only=True, read_only=True).active.iter_rows(min_row=2, values_only=True)]
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    with sync_playwright() as p:
        c = p.chromium.connect_over_cdp(S.CDP).contexts[0]
        mains = [x for x in c.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        for k, ws in enumerate(wb.worksheets, 1):
            nm = S.norm(ws.cell(3, 3).value)
            if (a.sheets and k not in a.sheets) or not nm or ws.title in ("양식", "간이지급명세서 명단") or "플레이모도" in ws.title + nm:
                continue
            fn = os.path.join(OUT, ws.title.strip() + ".json")
            old = json.load(open(fn, encoding="utf-8")) if os.path.exists(fn) else {}
            biz, _ = S.biz_of(ws, roster)
            t0 = time.time(); msg = []
            keep = None       # 근로 읽은 탭을 그외에서 이어 씀 (SmartA 한 번만 열기)
            for part in ("근로", "그외"):
                if a.part not in (part, "전체") or (not a.redo and part in old and "오류" not in old[part] and (part == "그외" or "공제항목" in old[part] or not old[part]["월"])):
                    continue
                mains[0].bring_to_front(); sa = None
                try:
                    if part == "근로":
                        sa, why = S.open_screen(c, mains[0], biz, nm, menu="SWSA0105")
                        old[part] = read_pay(sa) if sa else {"오류": why}
                    else:
                        if keep:
                            real, S.open_screen = S.open_screen, lambda *x, **y: (keep, None)
                        try:
                            sa, res = S.read_others(c, mains[0], biz, nm, Y, OUT, f"{k:02d}")
                        finally:
                            if keep:
                                S.open_screen = real
                        if sa:
                            try:
                                sa, res["일용"] = daily_year(sa, ws.title)
                            except Exception as e:
                                res["일용"] = "오류: " + str(e).splitlines()[0][:80]
                        old[part] = res if sa else {"오류": res}
                except Exception as e:
                    old[part] = {"오류": f"{type(e).__name__}: {str(e).splitlines()[0][:120]}"}
                    if sa and not sa.is_closed():
                        sa.screenshot(path=os.path.join(OUT, f"{k:02d}_{part}_오류.png"))
                if part == "그외" and keep and sa is not keep and not keep.is_closed():
                    keep.close()
                if sa and not sa.is_closed():
                    old["카드"] = getattr(sa, "card_name", "") or old.get("카드", "")
                    if part == "근로" and a.part == "전체" and "오류" not in old[part] and (a.redo or "그외" not in old or "오류" in old["그외"]):
                        keep = sa
                    else:
                        sa.close()
                old["읽은때"] = time.strftime("%Y-%m-%d %H:%M")
                json.dump(old, open(fn, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
                x = old[part]
                msg.append(f"{part} " + (x["오류"] if "오류" in x else f"{len(x['월'])}달 사원{x['사원']} 증명{[(q['월'], q['두화면같음']) for q in x.get('증명', [])]} 모름{x.get('표시모름')}"
                           if part == "근로" else "/".join(f"{s}:{v if isinstance(v, str) else len(v)}" for s, v in x.items())))
                time.sleep(2)
            print(f"[시트 {k}] {' | '.join(msg) or '이미 읽음'} ({int(time.time() - t0)}초)", flush=True)


if __name__ == "__main__":
    main()
