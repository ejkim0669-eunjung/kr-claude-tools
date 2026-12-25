# -*- coding: utf-8 -*-
"""위하고 SmartA — 신용카드(매출) 여신 내역: 수집 → 카드사 Code·거래처 Code 걸기 → 품명 '신용카드매출' → 전표전송 (화면지도 섹션 64).
명령: "신용카드 매출 수집 전송" (사용자 2026-12-22: 10월 1일~오늘 수집, 카드사·거래처 코드, 품명 신용카드매출 일괄, 전송, 한미식품 제외)

사용:  python -I wehago_card_sales_axtax.py --from 2026-10-01 --collect          여신 수집(쓰기)만 — wehago_collect yeosin 재사용
       python -I wehago_card_sales_axtax.py --from 2026-10-01                    미리보기(읽기만): 회사별 대상 줄·고칠 칸·확인필요
       python -I wehago_card_sales_axtax.py --from 2026-10-01 --rows 5 --apply   코드·품명 넣고 확정가능 줄 전송 + 재조회 대조
       python -I wehago_card_sales_axtax.py --from 2026-10-01 --rows 72 --fix-sent          이미 보낸 전표 중 거래처코드·적요(품명) 빈 것 미리보기(읽기만)
       python -I wehago_card_sales_axtax.py --from 2026-10-01 --rows 72 --fix-sent --apply  그 전표 삭제 → 카드 화면 '삭제' 줄 코드·품명 채움 → '삭제전표 포함' 재전송 → 대조
       python -I wehago_card_sales_axtax.py --selftest
명단 = 김은정 담당거래처.xlsx(wehago_collect load_targets). 제외 = 한미식품·플레이모도(EXCLUDE). 2025년 줄은 손대지 않는다(올해·--from 이후만).
코드 정하기(짐작 없이 이력만): 카드사 Code = 같은 카드사 이름 줄에 이미 걸린 코드(전표확정 우선) 하나, 거래처 Code = 같은 카드사 확정 줄 최다.
  이력이 없으면 그 줄은 '확인필요'로 남기고 보내지 않는다. 위하고 Esc 키는 쓰지 않는다. 로그인은 사람.
"""
import os, sys, re, time, random, argparse, datetime, collections
import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.stdout.reconfigure(encoding="utf-8")
import wehago_collect_axtax as C
import wehago_autoslip_send_axtax as A
import ilove_slip_axtax as S
import json
from axtax_common import DESKTOP

EXCLUDE = ["한미식품", "플레이모도"]  # 사용자 2026-12-22(한미식품) · 전 작업 제외 2026-12-21(플레이모도클럽·정자점)
REMARK = "신용카드매출"
A.EDIT_FIELD.update({"cd_ctrade": "cd_ctrade", "cd_trade": "cd_trade"})
A.HEADER.setdefault("cd_ctrade", "카드사")

ROWS = """()=>{const g=Grids.getActiveGrid(); if(!g) return null; const r=[];
  for(let i=0;i<g.getItemCount();i++){const v=g.getValues(i); const t=k=>String(v[k]==null?'':v[k]).trim();
    r.push({key:v.da_sbook+'-'+v.sq_sbook, da:t('da_sbook'), st:t('ty_jungstat'), ct:t('cd_ctrade'), ctn:t('nm_ctrade'),
      tr:t('cd_trade'), trn:t('nm_trade'), remark:t('nm_remark'), cha:t('cd_acctit_cha'), dae:t('cd_acctit_dae'), total:Number(v.mn_total)||0})}
  return r}"""


class Fail(Exception):
    pass


def targets(rows):
    return [t for t in C.load_targets(rows) if not any(x in t[1].replace(" ", "") for x in EXCLUDE)]


def cname(s):
    return re.sub(r"\s|\(주\)|㈜|주식회사|카드$", "", s or "")


def plan(rows, since):
    """→ (대상 줄, 고칠 칸 [(key, col, val)], 확인필요 {key: 사유}). since='YYYYMMDD'(올해 안).
    카드사 Code: 줄에 있으면 그대로 → 같은 카드사 이름 줄의 코드(전표확정 우선)가 하나면 그것
      → 회사 전표확정 줄 카드사 Code 가 하나뿐이면(공통 '신용카드매출' 거래처, 19번) 그것 → 없으면 확인필요.
    거래처 Code = 카드사 Code (40·72·85번 전표확정 이력이 전부 그렇게 걸려 있음, 2026-12-22 확인)."""
    year = since[:4]
    todo = [r for r in rows if r["st"] in ("1", "5") and r["da"] >= since and r["da"][:4] == year]  # 4=중복전표는 사람(보내면 매출 두 번)
    done = [r for r in rows if r["st"] == "2"]
    ct_of = {}
    for nm in {cname(r["ctn"]) for r in rows}:
        same = [r for r in rows if cname(r["ctn"]) == nm and r["ct"]]
        base = [r for r in same if r["st"] == "2"] or same
        cts = {r["ct"] for r in base}
        if len(cts) == 1:
            ct_of[nm] = cts.pop()
    common = {r["ct"] for r in done if r["ct"]}
    common = common.pop() if len(common) == 1 else None
    edits, check = [], {}
    for r in todo:
        want = r["ct"] or ct_of.get(cname(r["ctn"])) or common
        if not want:
            check[r["key"]] = "카드사 코드 이력 없음"
        else:
            if want != r["ct"]:
                edits.append((r["key"], "cd_ctrade", want))
            if want != r["tr"]:
                edits.append((r["key"], "cd_trade", want))
        if r["remark"] != REMARK:
            edits.append((r["key"], "nm_remark", REMARK))
    return todo, edits, check


def open_sales(ctx, sa):
    """자동전표 현황 → '신용카드' 링크(괄호 없는 것) → SAAC0105 새 탭(끝나면 닫을 것)."""
    home = [c for c in A.survey(sa) if c[:2] == ("신용카드", "매출")]
    link = sa.locator("a.data_svc_card:visible", has_text=re.compile(r"^\s*신용카드(?!\s*\()"))
    if link.count() != 1:
        raise Fail(f"신용카드 매출 링크 {link.count()}개")
    with ctx.expect_page(timeout=20000) as np:
        link.click()
    sc = np.value
    sc.wait_for_load_state("domcontentloaded"); sc.wait_for_timeout(5000)
    if "SAAC0105" not in sc.url:
        sc.close(); raise Fail("새 탭이 신용카드 화면이 아님")
    return sc, (home[0][4] if home else "?")


def prepare(sc, mmdd):
    ok = sc.locator("button#confirm:visible")
    if ok.count():
        ok.first.click(); sc.wait_for_timeout(800)
    slot = lambda t: sc.locator("div.bx_slice", has=sc.locator("strong.inquiry_tit", has_text=re.compile(f"^{t}$"))).first
    g = slot("자료").locator(".fake_inputbox").first
    if not g.inner_text().strip().startswith("1."):
        g.click(); sc.wait_for_timeout(400); sc.keyboard.type("1"); sc.keyboard.press("Enter"); sc.wait_for_timeout(1500)
    A.cc_prepare(sc, "매출", mmdd)  # 구분 1.매출·시작 0101(안 되면 mmdd)·전표상태 4가지·조회
    if not slot("자료").locator(".fake_inputbox").first.inner_text().strip().startswith("1."):
        raise Fail("자료 칸이 1.여신금융 이 아님")
    if not slot("구분").locator(".fake_inputbox").first.inner_text().strip().startswith("1."):
        raise Fail("구분 칸이 1.매출 이 아님")


def read(sc):
    sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
    r = sc.evaluate(ROWS)
    if r is None:
        raise Fail("그리드를 못 잡음")
    return r


def close_done(sc):
    """일괄변경 완료 창('…건 데이터가 일괄변경 되었습니다')을 기다렸다 '확인' (ilove_card 와 같은 방법 — A.bulk_set 은 늦게 뜨는 이 창 탓에 30초 멈춤, 72번 2026-12-22)."""
    for _ in range(30):
        d = sc.locator("div:visible", has_text="일괄변경 되었습니다").filter(
            has=sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$"))).last
        if d.count():
            txt = d.inner_text()
            d.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).last.click(); sc.wait_for_timeout(1500)
            return txt.replace("\n", " ")
        sc.wait_for_timeout(1000)
    return ""


def bulk(sc, col, val, keys, models=()):
    """본보기 줄(대상 줄 중 값 맞는 줄 models — 전표확정 줄을 고르면 '제외하고 일괄변경?' 창이 뜸, 72번 — 없으면 한 줄 먼저 넣음) 칸 → 체크 → #AllChange → '전체일괄변경' 창(항목·건수·거래처 코드 확인) → 완료 창. 안 맞는 줄 수."""
    f = A.EDIT_FIELD[col]
    rest = list(keys)
    model = next(iter(models), None)
    if not model:
        A.bank_cell(sc, rest[0], col, val, grid="GRID_TOP")
        if sc.evaluate(A.ROW_VAL, [rest[0], f]) != val:
            raise Fail(f"본보기 줄 {col} 넣기 실패")
        model = rest.pop(0)
    rest = [k for k in rest if k != model]
    if not rest:
        return 0
    if sc.evaluate(A.CHECK_KEYS, rest + [model]) != len(rest) + 1:
        raise Fail("일괄변경 체크 줄 수 다름")
    A.click_cell(sc, model, col, "GRID_TOP")
    sc.locator("button#AllChange:visible").click()
    dlg = sc.locator("div:visible", has_text="전체일괄변경").filter(has=sc.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$"))).last
    dlg.wait_for(timeout=10000)
    txt = dlg.inner_text()
    m = re.search(r"([\d,]+)\s*건", txt)
    cnt = int(m.group(1).replace(",", "")) if m else -1
    ok = A.HEADER[col] in txt and 0 < cnt <= len(rest)
    if col in ("cd_trade", "cd_ctrade"):  # 창은 코드를 앞 0 줄여 보여 줌 → 숫자로 비교
        ok = ok and any(int(x) == int(val) for x in re.findall(r"\b(\d{3,10})\b", txt))
    elif col == "nm_remark":
        ok = ok and val in txt
    if not ok:
        sc.locator("button:visible", has_text=re.compile(r"^\s*취소\s*$")).last.click()
        raise Fail(f"일괄변경 창이 예상과 다름 — 취소: {A.mask(txt)}")
    dlg.locator("button:visible", has_text=re.compile(r"^\s*확인\s*$")).last.click()
    done = close_done(sc)
    sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
    sc.evaluate("()=>Grids.getActiveGrid().checkAll(false)")
    left = sum(1 for k in rest if sc.evaluate(A.ROW_VAL, [k, f]) != val)
    print(f"    일괄 {col} {val}: 창 {cnt}건, 완료창 {'있음' if done else '없음'}, 안 맞음 {left}", flush=True)
    return left


def apply_edits(sc, edits, todo=()):
    groups = collections.defaultdict(list)
    for key, col, val in edits:
        groups[(col, val)].append(key)
    one, bad = [], 0
    for (col, val), keys in sorted(groups.items(), key=lambda g: ["cd_ctrade", "cd_trade", "nm_remark"].index(g[0][0])):
        if len(keys) >= A.BULK_MIN:
            try:
                field = {"cd_ctrade": "ct", "cd_trade": "tr", "nm_remark": "remark"}[col]
                bad += bulk(sc, col, val, keys, [r["key"] for r in todo if r[field] == val and r["st"] != "2"])
                continue
            except Exception as e:
                print(f"    일괄변경 안 됨({col}) → 안 맞는 줄만 한 칸씩: {str(e).splitlines()[0][:80]}", flush=True)
                close_done(sc) if sc.locator("div:visible", has_text="일괄변경 되었습니다").count() else None
                sc.locator("#GRID_TOP").click(position={"x": 300, "y": 50}); sc.wait_for_timeout(400)
                sc.evaluate("()=>Grids.getActiveGrid().checkAll(false)")
                keys = [k for k in keys if sc.evaluate(A.ROW_VAL, [k, A.EDIT_FIELD[col]]) != val]
        one += [(k, col, val) for k in keys]
    for n, (key, col, val) in enumerate(one, 1):
        if n % 20 == 0:
            print(f"    한 칸씩 {n}/{len(one)}", flush=True)
        A.bank_cell(sc, key, col, val, grid="GRID_TOP")
    return bad


def send(sc, keys):
    """확정가능 줄을 SEND_BATCH 줄씩 전송. 보낸 뒤 '중복전표'(4)로 바뀐 줄은 위하고가 같은 날·같은 금액 짝을 찾은 것(72번 2줄) — 보내지 않고 사람 확인. → (보냄, 중복으로 바뀜)."""
    sent, dup = 0, 0
    while keys:
        part = keys[:A.SEND_BATCH]
        if sc.evaluate(A.CHECK_KEYS, part) != len(part):
            raise Fail("체크 줄 수가 다름 — 멈춤")
        res = A.send_checked(sc, fix_ok=False)
        sent += len(part)
        sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sc.wait_for_timeout(4000)
        now = read(sc)
        dup += sum(1 for r in now if r["key"] in set(part) and r["st"] == "4")
        still = [r["key"] for r in now if r["key"] in set(part) and r["st"] not in ("2", "4")]
        if still:
            raise Fail(f"보낸 줄 {len(still)}개가 전표확정이 아님 — 멈춤")
        keys = keys[len(part):]
    return sent, dup


def run_one(ctx, main, idx, name, biz, since, apply, report):
    sa = A.open_smarta(ctx, main, biz, name)
    try:
        sc, home_n = open_sales(ctx, sa)
        if home_n == 0:  # 현황 미처리 0건이면 화면 조회 생략(2026-12-22 전체 미리보기: 0건 80곳 모두 대상 0줄) — 시간 단축
            sc.close()
            return "현황 매출 0건 — 대상 없음"
        try:
            prepare(sc, since[4:])
            rows = read(sc)
            todo, edits, check = plan(rows, since)
            ok_keys = [r["key"] for r in todo if r["key"] not in check]
            msg = f"(현황 매출 {home_n}건, 화면 {len(rows)}줄) 대상 {len(todo)}줄(확인필요 {len(check)}), 고칠 칸 {len(edits)}"
            for attempt in range(2 if apply else 0):  # 칸 하나가 가끔 안 들어감(본보기 줄 넣기 실패) → 다시 읽어 한 번 더(2026-12-22 19·73·85번)
                if attempt:
                    todo2, edits, check = plan(rows, since)
                    todo2 = [r for r in todo2 if r["key"] in {t["key"] for t in todo}]
                    if not todo2:
                        break
                    ok_keys = [r["key"] for r in todo2 if r["key"] not in check]
                    msg += " / 다시"
                if not todo:
                    break
                mine = [e for e in edits if e[0] not in check or e[1] == "nm_remark"]
                bad = apply_edits(sc, mine, todo2 if attempt else todo)
                after = {r["key"]: r for r in read(sc)}
                wrong = [k for k, c, v in mine if (after.get(k) or {}).get({"cd_ctrade": "ct", "cd_trade": "tr", "nm_remark": "remark"}[c], "").lstrip("0") != v.lstrip("0")]
                msg += f", 일괄 안 맞음 {bad}, 넣은 뒤 다른 칸 {len(wrong)}"
                go = [k for k in ok_keys if k not in {w for w in wrong} and (after.get(k) or {}).get("st") == "1"]
                if wrong:
                    msg += " (다른 줄은 안 보냄)"
                if go:
                    n, dup = send(sc, go)
                    msg += f", 전송 {n}줄" + (f"(그중 중복전표로 바뀜 {dup} — 사람 확인)" if dup else "")
                rows = read(sc)
            fin = {r["key"]: r for r in rows}
            mine_keys = {r["key"] for r in todo}
            sent = [r for r in rows if r["key"] in mine_keys and r["st"] == "2"]
            good = [r for r in sent if r["ct"] and r["tr"] == r["ct"] and r["remark"] == REMARK]
            msg += f" / 재검사: 이번 대상 {len(todo)}줄 중 전표확정 {len(sent)}(코드·품명 맞음 {len(good)}), 중복전표 {sum(1 for r in rows if r['key'] in mine_keys and r['st'] == '4')}"
            for r in todo:
                a = fin.get(r["key"], r)
                report.append([idx, name, r["da"], r["ctn"], r["ct"], a["ct"], r["trn"], r["tr"], a["tr"], r["remark"], a["remark"], r["total"],
                               {"1": "확정가능", "2": "전표확정", "5": "미추천"}.get(a["st"], a["st"]), check.get(r["key"], "")])
            return msg
        except Exception:
            sc.screenshot(path=os.path.join(os.environ.get("TEMP", A.CDP), "card_sales_err.png"))  # 실패 순간 화면(이 PC 임시 폴더)
            raise
        finally:
            sc.close()
    finally:
        sa.close()


# ── 이미 보낸 전표 고치기(--fix-sent, 사용자 2026-12-22 "적요와 거래처코드 안 걸린 것도 반영", 10월부터·9월까지 손대지 않음) ──
# 전표확정 줄은 카드 화면에서 못 고침 → 매입매출전표(SABK0103) 유형 17 전표 삭제 → 카드 화면 그 줄이 '삭제'(6) →
#  코드·품명 채움 → 전송 창 '삭제전표를 포함하여 전송' 켜고 전송 → 새 전표 금액이 지운 것과 같은지 대조 (19번 12/7 1줄로 확인, 2026-12-22).
BACKUP = os.path.join(os.path.dirname(os.path.abspath(__file__)), "백업", "카드매출재전송", time.strftime("%Y%m%d"))
DLG = ".WSC_LUXConfirm:visible, .WSC_LUXDialog:visible, .WSC_LUXDraggableDialog:visible"
SAME = ("da_date", "ty_mth", "ty_mth2", "mn_sum", "mn_vat", "mn_mnam", "ty_bungae", "no_cash")
FIX_FLOOR = "20261001"  # 사용자: 9월까지는 건드리지 마


def need_fix(r, since):
    """카드매출(유형 17) 전표 중 거래처코드나 품명이 빈 것."""
    return r.get("ty_mth2") == 17 and str(r.get("da_date")) >= since and (
        not str(r.get("cd_trade") or "").strip() or not str(r.get("nm_good") or "").strip())


def skey(r):
    return (str(r.get("da_date")), int(r.get("no_acct") or 0))


def open_sabk(sa):
    m = re.search(r"[A-Z]{4}\d{4}", sa.evaluate("()=>location.hash"))
    if m:
        sa.evaluate(f"()=>{{location.hash=location.hash.replace('{m.group(0)}','SABK0103')}}")
    else:
        sa.locator("a#menu_2").first.click(); sa.wait_for_timeout(1000)
        sa.locator("a#SABK0103").filter(visible=True).first.click()
    sa.wait_for_timeout(7000)
    if "SABK0103" not in sa.url:
        raise Fail("매입매출전표입력으로 못 옮김")
    S.cancel_cfg(sa)
    if sa.locator(".fake_inputbox:visible").filter(has=sa.locator(".fakeinput", has_text=re.compile(r"^\d{4}\.\d"))).count() < 2:
        sa.get_by_text("기간", exact=True).first.click(); sa.wait_for_timeout(1500)


def sabk_month(sa, m):
    rows, _ = S.query(sa, m); sa.wait_for_timeout(1500)
    return rows, sa.evaluate("() => Grids.getActiveGrid().getDataProvider().getJsonRows(0, -1)")


def wait_dlg(sa, sec=8):
    for _ in range(sec * 2):
        t = sa.locator(DLG).all_inner_texts()
        if t:
            return t
        sa.wait_for_timeout(500)
    return []


def delete_month(sa, m, keys):
    """그 달 조회 → keys 전표 줄만 체크 → F5 → '현재 체크된 데이터가 N건…삭제' 확인 → 완료 확인 → 재조회: keys 없어지고 다른 줄 그대로."""
    rows, G = sabk_month(sa, m)
    idx = [i for i, g in enumerate(G) if skey(g) in keys]
    if len(idx) != len(keys):
        raise Fail(f"{m}월 지울 전표 그리드 {len(idx)}줄 ≠ {len(keys)}")
    gid = lambda g: (skey(g), g.get("sq_sbguid"))
    others = collections.Counter(gid(g) for g in G if skey(g) not in keys)
    sa.evaluate("(ix) => { const g = Grids.getActiveGrid(); g.checkAll(false); ix.forEach(i => g.checkRow(i, true)); g.setCurrent({dataRow: ix[0]}); g.setFocus(); }", idx)
    sa.wait_for_timeout(800)
    if sorted(sa.evaluate("() => Grids.getActiveGrid().getCheckedRows()")) != idx:
        raise Fail("체크 줄이 지울 전표와 다름")
    sa.keyboard.press("F5")
    t = wait_dlg(sa)
    if len(t) != 1 or f"현재 체크된 데이터가 {len(idx)}건" not in t[0] or "삭제" not in t[0]:
        if t:
            sa.locator(DLG).get_by_role("button", name="취소").first.click(); sa.wait_for_timeout(1000)
            if sa.locator(DLG).count(): sa.locator(DLG).get_by_role("button", name="확인").first.click()
        raise Fail(f"삭제 확인창이 예상과 다름: {[x[:60] for x in t]}")
    sa.locator(DLG).get_by_role("button", name="확인 (Tab)").click()
    t2 = wait_dlg(sa, 30)
    if not (len(t2) == 1 and "삭제가 완료" in t2[0]):
        raise Fail(f"삭제 완료창이 예상과 다름: {[x[:60] for x in t2]}")
    sa.locator(DLG).get_by_role("button", name="확인").first.click(); sa.wait_for_timeout(1000)
    rows, G = sabk_month(sa, m)
    if any(skey(g) in keys and g.get("ty_mth2") == 17 and not str(g.get("cd_trade") or "").strip() for g in G) or \
            collections.Counter(gid(g) for g in G if skey(g) not in keys) != others:
        raise Fail(f"{m}월 삭제 뒤 대조 다름 — 멈춤")


def send_deleted(sc, keys):
    """'삭제' 줄 전송: 첫 창 '삭제전표를 포함하여 전송' 칸을 켠 뒤 A.send_checked 흐름 그대로."""
    orig = A.click_dialog
    def cd(sc2, text_re, must=None, secs=8):
        box = sc2.locator(DLG).filter(has_text="삭제전표를 포함하여 전송")
        if box.count():
            cb = box.locator("input[type=checkbox]")
            if cb.count() != 1:
                raise Fail("'삭제전표 포함' 칸을 못 찾음")
            if not cb.is_checked():
                box.get_by_text("삭제전표를 포함하여 전송").click(); sc2.wait_for_timeout(400)
            if not cb.is_checked():
                raise Fail("'삭제전표 포함' 칸이 안 켜짐")
        return orig(sc2, text_re, must, secs)
    A.click_dialog = cd
    try:
        return send(sc, keys)
    finally:
        A.click_dialog = orig


def fix_sent(ctx, main, idx, name, biz, since, apply, report):
    since = max(since, FIX_FLOOR)
    os.makedirs(BACKUP, exist_ok=True)
    keyf = os.path.join(BACKUP, f"{idx}_카드삭제줄.json")  # 지운 뒤 멈췄을 때 다시 돌리면 이어서 보냄
    ours = set(json.load(open(keyf, encoding="utf-8"))) if os.path.exists(keyf) else set()
    A.CC_STATES = set(A.CC_STATES) | {"삭제"}
    sa = A.open_smarta(ctx, main, biz, name)
    try:
        sc, home_n = open_sales(ctx, sa)
        try:
            prepare(sc, since[4:])
            before = read(sc)
            pre6 = {r["key"] for r in before if r["st"] == "6"} - ours
            card = [r for r in before if r["st"] == "2" and since <= r["da"] and (not r["tr"] or not r["remark"])]
            open_sabk(sa)
            S.YEAR = int(since[:4])
            tg, manual = collections.defaultdict(list), []
            for m in range(int(since[4:6]), datetime.date.today().month + 1):
                for r in sabk_month(sa, m)[0]:
                    if need_fix(r, since):
                        (manual if r.get("dt_modify") else tg[m]).append(r)
            allt = [r for v in tg.values() for r in v]
            pair = collections.Counter((r["da"], int(r["total"])) for r in card) == collections.Counter((str(r["da_date"]), int(r["mn_sum"])) for r in allt + manual)
            msg = (f"고칠 전표 {len(allt)}장(거래처코드 채움 {sum(1 for r in allt if not str(r.get('cd_trade') or '').strip())}, "
                   f"적요 채움 {sum(1 for r in allt if not str(r.get('nm_good') or '').strip())}), 손댄 흔적(수정일 있음·안 고침) {len(manual)}, "
                   f"카드 화면 짝 {'맞음' if pair else '★다름'}" + (f", 앞에서 지우고 못 보낸 줄 {len(ours)}" if ours else ""))
            for r in manual:
                report.append([idx, name, str(r["da_date"]), "", "", "", r.get("nm_trade"), r.get("cd_trade"), "", r.get("nm_good"), "", r.get("mn_sum"), "전표확정", "수정일 있음 — 사람 확인"])
            if not apply or (not allt and not ours):
                return msg
            if not pair or manual:
                return msg + " — 짝이 다르거나 손댄 전표가 있어 멈춤(사람 확인)"
            for r in allt:
                json.dump(r, open(os.path.join(BACKUP, f"{idx}_{r['da_date']}_{r['no_acct']}.json"), "w", encoding="utf-8"), ensure_ascii=False)
            for m, rs in sorted(tg.items()):
                delete_month(sa, m, {skey(r) for r in rs})
            sc.locator("button:visible", has_text=re.compile(r"^\s*조회\s*$")).first.click(); sc.wait_for_timeout(5000)
            rows = read(sc)
            new6 = [r for r in rows if r["st"] == "6" and r["da"] >= since and r["key"] not in pre6]
            json.dump(sorted({r["key"] for r in new6} | ours), open(keyf, "w", encoding="utf-8"))
            if collections.Counter((r["da"], int(r["total"])) for r in new6 if r["key"] not in ours) != collections.Counter((str(r["da_date"]), int(r["mn_sum"])) for r in allt):
                raise Fail("지운 전표와 카드 화면 '삭제' 줄 짝이 다름 — 보내지 않고 멈춤(백업 json 있음)")
            keys = {r["key"] for r in new6}
            rows2 = [dict(r, st="1") if r["key"] in keys else r for r in rows]
            todo, edits, check = plan(rows2, since)
            todo = [r for r in todo if r["key"] in keys]; edits = [e for e in edits if e[0] in keys]
            if check.keys() & keys:
                raise Fail(f"코드 못 정한 줄 {len(check.keys() & keys)} — 멈춤")
            for _ in range(2):
                apply_edits(sc, edits, todo)
                after = {r["key"]: r for r in read(sc)}
                edits = [(k, c, v) for k, c, v in edits if (after.get(k) or {}).get({"cd_ctrade": "ct", "cd_trade": "tr", "nm_remark": "remark"}[c], "").lstrip("0") != v.lstrip("0")]
                if not edits:
                    break
            if edits:
                raise Fail(f"칸 {len(edits)}개가 안 들어감 — 보내지 않고 멈춤")
            n, dup = send_deleted(sc, sorted(keys))
            msg += f" / 삭제 {len(allt)}장 → 재전송 {n}줄" + (f"(중복전표로 바뀜 {dup} — 사람 확인)" if dup else "")
            fin = {r["key"]: r for r in read(sc)}
            good = [k for k in keys if fin[k]["st"] == "2" and fin[k]["ct"] and fin[k]["tr"] == fin[k]["ct"] and fin[k]["remark"] == REMARK]
            left, same = 0, collections.Counter()
            want = collections.Counter(tuple(r.get(k) for k in SAME) for r in allt)
            for m in sorted(tg):
                for r in sabk_month(sa, m)[0]:
                    left += need_fix(r, since) and not r.get("dt_modify")
                    if r.get("ty_mth2") == 17 and str(r.get("cd_trade") or "").strip() and r.get("nm_good") == REMARK:
                        same[tuple(r.get(k) for k in SAME)] += 1
            miss = sum((want - same).values())
            msg += f" / 재검사: 카드 화면 전표확정·코드·품명 맞음 {len(good)}/{len(keys)}, 매입매출전표 빈 칸 남음 {left}, 지운 전표와 금액 같은 새 전표 없음 {miss}"
            if len(good) == len(keys) and not left and not miss:
                os.remove(keyf)
            for k in sorted(keys):
                a = fin[k]
                report.append([idx, name, a["da"], a["ctn"], "", a["ct"], a["trn"], "", a["tr"], "", a["remark"], a["total"],
                               {"2": "전표확정", "4": "중복전표", "6": "삭제"}.get(a["st"], a["st"]), "재전송"])
            return msg
        except Exception:
            sc.screenshot(path=os.path.join(os.environ.get("TEMP", "."), "card_sales_err.png"))
            raise
        finally:
            sc.close()
    finally:
        sa.close()


def save(report, apply):
    wb = openpyxl.Workbook(); w = wb.active; w.title = "줄별"
    w.append(["명단", "상호", "승인일", "카드사", "카드사Code(전)", "카드사Code(후)", "거래처", "거래처Code(전)", "거래처Code(후)", "품명(전)", "품명(후)", "합계", "전표상태", "확인필요"])
    for r in report:
        w.append(r)
    dst = os.path.join(DESKTOP, f"신용카드매출_{'전송결과' if apply else '미리보기'}_{time.strftime('%Y%m%d_%H%M')}.xlsx")
    wb.save(dst)
    n = sum(1 for _ in openpyxl.load_workbook(dst, read_only=True).active.iter_rows(min_row=2))
    print(f"[저장] {dst} ({n}줄{'' if n == len(report) else ' ★줄 수 다름'})")


def selftest():
    R = lambda **k: dict(dict(key="k", da="20261005", st="1", ct="", ctn="신한카드", tr="", trn="", remark="", total=1), **k)
    rows = [R(key="a", st="2", ct="99601", tr="00100", da="20260105"), R(key="b"), R(key="c", ctn="삼성카드"), R(key="d", da="20250105", st="1")]
    todo, ed, ck = plan(rows, "20261001")
    assert [r["key"] for r in todo] == ["b", "c"]
    assert ("b", "cd_ctrade", "99601") in ed and ("b", "cd_trade", "99601") in ed and ("b", "nm_remark", REMARK) in ed
    assert ("c", "cd_ctrade", "99601") in ed and not ck  # 회사 확정 카드사 코드가 하나뿐 → 공통 코드
    rows.append(R(key="e", st="2", ct="99602", ctn="국민카드"))
    todo, ed, ck = plan(rows, "20261001")
    assert "c" in ck and "b" not in ck
    assert cname("(주)신한 카드") == "신한"
    assert need_fix({"ty_mth2": 17, "da_date": 20261102, "cd_trade": "", "nm_good": "x"}, "20261001")
    assert not need_fix({"ty_mth2": 17, "da_date": 20260930, "cd_trade": "", "nm_good": ""}, "20261001")
    assert not need_fix({"ty_mth2": 17, "da_date": 20261102, "cd_trade": "1", "nm_good": "진료수입"}, "20261001")
    assert not any("한미식품" in n or "플레이모도" in n for _, n, _ in targets(set()))
    print("selftest 통과")


def main():
    t0 = time.time()
    ap = argparse.ArgumentParser()
    ap.add_argument("--from", dest="start", help="YYYY-MM-DD (올해)")
    ap.add_argument("--rows", type=int, nargs="*", default=[])
    ap.add_argument("--collect", action="store_true", help="여신 수집만(쓰기)")
    ap.add_argument("--apply", action="store_true", help="코드·품명 넣고 전송(쓰기)")
    ap.add_argument("--fix-sent", action="store_true", help="이미 보낸 전표 중 거래처코드·적요 빈 것(10월부터) — 삭제 후 재전송")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args()
    if a.selftest:
        return selftest()
    if not a.start:
        raise SystemExit("--from YYYY-MM-DD 를 정하세요")
    start = datetime.date.fromisoformat(a.start)
    if start.year != datetime.date.today().year:
        raise SystemExit("올해 날짜만(지난해 자료는 건드리지 않음)")
    tg = targets(set(a.rows))
    print(f"대상 {len(tg)}곳 / {start}~오늘 / " + ("여신 수집" if a.collect else ("보낸 전표 고치기 " if a.fix_sent else "") + ("실제" if a.apply else "미리보기")))
    from playwright.sync_api import sync_playwright
    report, stat = [], collections.Counter()
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(A.CDP).contexts[0]
        mains = [x for x in ctx.pages if x.url.startswith("https://www.wehago.com/#/main")]
        if len(mains) != 1:
            raise SystemExit(f"위하고 메인 탭 {len(mains)}개 — 하나만 열어 두세요")
        for k, (idx, name, biz) in enumerate(tg):
            if k:
                time.sleep(random.uniform(2, 5))
            try:
                if a.collect:
                    msg = C.run_one(ctx, mains[0], biz, start, datetime.date.today(), False, False, name, None, True)
                elif a.fix_sent:
                    msg = fix_sent(ctx, mains[0], idx, name, biz, start.strftime("%Y%m%d"), a.apply, report)
                else:
                    msg = run_one(ctx, mains[0], idx, name, biz, start.strftime("%Y%m%d"), a.apply, report)
                stat["끝"] += 1
            except SystemExit:
                raise
            except (Fail, A.Fail, C.Fail) as e:
                msg = f"건너뜀: {e}"; stat["건너뜀"] += 1
            except Exception as e:
                lines = str(e).splitlines()
                msg = f"오류: {lines[0][:120]} " + next((x.strip()[:160] for x in lines if "waiting for" in x), ""); stat["오류"] += 1
                for x in ctx.pages:  # 남은 SmartA 탭 닫기
                    if "smarta.wehago.com" in x.url and x is not mains[0]:
                        try: x.close()
                        except Exception: pass
            print(f"[명단 {idx}번] {msg}", flush=True)
    if report:
        save(report, a.apply)
    print(f"[시간] {int(time.time() - t0)}초 / {dict(stat)}")


if __name__ == "__main__":
    main()
