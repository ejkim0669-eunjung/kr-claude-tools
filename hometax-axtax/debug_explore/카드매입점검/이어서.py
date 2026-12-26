# ★쓰기: fix57.py 를 차례로(시험 1줄 → 나머지). 다른 자동화가 6초 비면 시작, '모두 맞음' 이 아니면 거기서 멈춤 (2026-12-25)
import os,sys,time,subprocess
sys.stdout.reconfigure(encoding="utf-8"); H=os.path.dirname(os.path.abspath(__file__))
STEPS=["68 --to 58 --max 1","6 --to 57 --max 1","17","68 --to 58","6 --to 57","68 --to 3","18","70"]
def busy():
    o=subprocess.run(["powershell","-NoProfile","-Command","Get-CimInstance Win32_Process -Filter \"Name like 'python%'\" | ForEach-Object { \"$($_.ProcessId) $($_.CommandLine)\" }"],capture_output=True,text=True,errors="replace")
    if o.returncode: raise SystemExit("실행 중인 작업 확인 못 함")
    return [l for l in o.stdout.splitlines() if ".py" in l and "server.py" not in l and not l.startswith(f"{os.getpid()} ")]
def quiet():
    q=None
    while q is None or time.time()-q<6:
        q=None if busy() else (q or time.time()); time.sleep(2)
for st in STEPS[int(sys.argv[1]) if len(sys.argv)>1 else 0:]:
    for n in range(8):
        quiet(); t=time.time()
        o=subprocess.run([sys.executable,"-I","-u",H+"/fix57.py",*st.split(),"--apply"],capture_output=True,text=True,encoding="utf-8",errors="replace"); x=o.stdout+o.stderr
        open(f"{H}/재검/fix_{st.replace(' ','_')}.log","a",encoding="utf-8").write(x)
        early="백업 저장" not in x and any(w in x for w in("다른 자동화가 도는 중","창 엇갈림","열린 회사가 다름","검색 결과에"))   # 아무것도 안 바꾼 겹침만 다시
        if not early: break
    print(f"== {st} ({time.time()-t:.0f}초)",*[l[:260] for l in x.splitlines() if l.startswith(("건너뛴","재전송","★","멈춘")) or "고칠 줄" in l[:12] or " 고칠 줄 " in l],sep="\n",flush=True)
    if "★결과 모두 맞음" not in x: raise SystemExit("맞음이 아님 — 여기서 멈춤")
print("모두 끝")
