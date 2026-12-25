"""연말정산 조사 공용: 머리 연도 바꾸기·SmartA 홈."""
import re

def hr_year(sa, y):
    """머리 연도 버튼을 y 로(SmartA 홈에서만 눌림). 목록에 y 가 없으면 None. 반환 = 바꾸기 전 연도 글자."""
    yb = sa.locator("button.ls_roundselect_btn:visible").first
    old = yb.inner_text().strip()
    if old == str(y): return old
    yb.click(); sa.wait_for_timeout(1500)
    li = sa.locator("li:visible").filter(has_text=re.compile(rf"^\s*{y}\s*$"))
    if not li.count():
        yb.click(force=True); sa.wait_for_timeout(800); return None
    li.first.click(); sa.wait_for_timeout(5000)
    for b in sa.locator("button[class*=commonDialog][class*=__close]:visible").all(): b.click()
    if yb.inner_text().strip() != str(y): raise RuntimeError(f"머리 연도를 {y} 로 못 바꿈")
    return old

def home(sa):
    """SmartA 홈('A' 로고) — 화면 안에선 연도 버튼이 막힘."""
    sa.mouse.click(29, 97); sa.wait_for_timeout(4000)
