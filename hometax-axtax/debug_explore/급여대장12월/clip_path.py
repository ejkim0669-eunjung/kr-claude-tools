"""명단 번호 + 종류(대장|명세) → 저장 경로를 클립보드에 넣고 경로 출력. 저장 뒤 check 로 PDF 재검사."""
import sys, os, subprocess
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_notice_axtax as wn
from wehago_autoslip_send_axtax import norm
B = r"C:\Users\admin\Desktop\사회보험_2026년12월"; S = r"C:\Users\admin\Desktop\12월분 급여명세서"
idx, kind = int(sys.argv[1]), sys.argv[2]
_, name, _ = wn.load_targets({idx})[0]
h = [d for d in os.listdir(B) if os.path.isdir(os.path.join(B, d)) and norm(d) == norm(name)]
assert len(h) == 1
f = h[0]
path = os.path.join(B, f, f"{f}_12월분 급여대장.pdf") if kind == "대장" else os.path.join(S, f"{f}_12월분 급여명세서.pdf")
if len(sys.argv) > 3 and sys.argv[3] == "check":
    import pdfplumber
    with pdfplumber.open(path) as pdf:
        t = "".join((pg.extract_text() or "") for pg in pdf.pages).replace(" ", "")
        title = "급여대장" if kind == "대장" else "급여명세서"
        print(idx, kind, "쪽", len(pdf.pages), "제목", f"2026년12월분{title}" in t, "상호", norm(name)[:3] in norm(t), "크기", [ (round(p.width), round(p.height)) for p in pdf.pages][:1],
              "x끝", max(round(w["x1"]) for p in pdf.pages for w in p.extract_words()))
else:
    subprocess.run(["powershell", "-NoProfile", "-Command", "Set-Clipboard -Value $env:P"], env={**os.environ, "P": path}, check=True)
    got = subprocess.run(["powershell", "-NoProfile", "-Command", "[Console]::OutputEncoding=[Text.Encoding]::UTF8; Get-Clipboard"], capture_output=True, text=True, encoding="utf-8").stdout.strip()
    assert got == path, f"클립보드 다름: {got}"   # 2026-12-21 클립보드가 안 바뀌어 다른 회사 경로가 붙은 적 있음
    print("clip ok")
