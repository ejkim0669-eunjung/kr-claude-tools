cd /c/hometax-axtax; D=debug_explore/제출제외
# 잠금 없이 위하고를 여는 쓰기 작업만 기다린다 (profit_up 은 잠금을 같이 씀)
writers() { powershell -NoProfile -Command "Get-CimInstance Win32_Process -Filter \"name='python.exe'\" | ForEach-Object CommandLine" | grep -vE "except3|profit_up" | grep -E "wehago_.*--apply|dohwa_.*--apply|ilove_.*--apply"; }
free() { for i in $(seq 720); do writers >/dev/null || return 0; sleep 10; done; echo "다른 쓰기 작업이 2시간 넘게 안 끝남"; exit 1; }
for n in 5 17 71; do for k in 1 2 3; do free; python -I -u wehago_except3_axtax.py --card --rows $n --apply > $D/카드$n.log 2>&1; grep -qE "재조회|풀린 줄 0" $D/카드$n.log && break; sleep 5; done; grep -E "풀린 줄|재조회|멈춤|중단|Fail|Error" $D/카드$n.log | cut -c1-300; done
free; python -I $D/state.py 85,33 2>&1 | grep -vE "^[0-9]+ '" | tail -4 | cut -c1-900
free; python -I $D/verify.py 32 2>&1 | grep -E "계획|바뀜|되읽기|Error|Fail|중단" | cut -c1-300
