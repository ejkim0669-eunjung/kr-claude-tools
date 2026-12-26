# 한국대학봉사회 예스코 5줄 = 245 (사용자가 고름 2026-12-25). 다른 위하고 작업이 끝날 때까지 최대 40분 기다린 뒤 한 번만 넣음
cd /c/hometax-axtax
busy() { powershell -NoProfile -c "Get-CimInstance Win32_Process -Filter \"name like 'python%'\" | % CommandLine" | grep "\.py" | grep -v "server.py"; }
for i in $(seq 1 160); do o=$(busy); [ -z "$o" ] && sleep 5 && o=$(busy); [ -z "$o" ] && break; sleep 15; done
[ -n "$o" ] && { echo "40분 넘게 다른 작업 중 — 안 넣음"; echo "$o" | cut -c1-150; exit 1; }
date +%H:%M
P=""; for k in 20260202:2 20260303:2 20260326:4 20260331:1 20260524:3; do P="$P,2:$k:245"; done
python -I wehago_trade_code_from_axtax.py --rows 2 --from 20260101 --put "${P#,}" --apply
cat "$(ls -t debug_explore/채권채무코드/전체빈줄/결과_002_* | head -1)"
