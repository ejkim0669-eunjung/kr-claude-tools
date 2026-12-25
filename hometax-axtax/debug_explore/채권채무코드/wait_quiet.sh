# 다른 위하고 자동화가 60초 내내 없을 때까지 대기
n=0; while [ $n -lt 4 ]; do if powershell -NoProfile -c "Get-CimInstance Win32_Process -Filter \"name like 'python%'\" | % CommandLine" | grep -E "wehago_|verify.py|제출제외" >/dev/null; then n=0; else n=$((n+1)); fi; sleep 15; done; echo 조용; date
