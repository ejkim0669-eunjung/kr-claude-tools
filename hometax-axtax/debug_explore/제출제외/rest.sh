cd /c/hometax-axtax; D=debug_explore/제출제외
busy() { powershell -NoProfile -Command "Get-CimInstance Win32_Process -Filter \"name='python.exe'\" | ForEach-Object CommandLine" | grep -E "wehago_|dohwa_|ilove_" | grep -qv except3; }
free() { for i in $(seq 180); do busy || return 0; sleep 10; done; echo "다른 작업이 30분 넘게 안 끝남"; exit 1; }
for n in 32 5 15 17 71; do for k in 1 2 3; do free; python -I -u wehago_except3_axtax.py --card --rows $n --apply > $D/카드$n.log 2>&1; grep -qE "재조회|풀린 줄 0" $D/카드$n.log && break; sleep 5; done; echo "== $n"; grep -E "풀린 줄|재조회|멈춤|중단|Fail|Error" $D/카드$n.log | cut -c1-300; done
free; python -I $D/state.py 85 2>&1 | tail -2 | cut -c1-900
free; python -I $D/verify.py 32 2>&1 | grep -E "계획|바뀜|되읽기|Error|Fail|중단" | cut -c1-300
