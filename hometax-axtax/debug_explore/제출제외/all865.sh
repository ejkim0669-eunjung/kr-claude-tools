cd /c/hometax-axtax; D=debug_explore/제출제외; S="C:/Users/admin/Desktop/명세서제출제외_2026_미리보기_20261224.xlsx"
# 잠금 없이 위하고를 여는 다른 쓰기 작업이 있으면 기다림
writers() { powershell -NoProfile -Command "Get-CimInstance Win32_Process -Filter \"name='python.exe'\" | ForEach-Object CommandLine" | grep -vE "except3|profit_up" | grep -E "(wehago|dohwa|ilove|arisem)_.*--apply"; }
free() { for i in $(seq 720); do writers >/dev/null || return 0; sleep 10; done; echo "다른 쓰기 작업이 2시간 넘게 안 끝남"; exit 1; }
lane() { for n in $1; do
  for k in 1 2 3; do free; python -I -u wehago_except3_axtax.py --apply --rows $n --sheet "$S" > $D/넣기${n}_$k.log 2>&1; grep -q "코드 되읽기" $D/넣기${n}_$k.log && break; sleep 8; done
  echo "== $n (시도 $k)"; grep -hE "승인|재조회|되읽기|멈춤|중단|Fail|Error" $D/넣기${n}_*.log | cut -c1-260
  if grep -hE "재조회" $D/넣기${n}_*.log | grep -qvE "3 아닌 줄 0 · 딴 줄 표시 바뀜 0"; then echo "대조 다름 — 이 갈래 멈춤"; return; fi
done; }
lane "60 34 15 3 85" > $D/갈래A.log 2>&1 & 
lane "2 17 86 70 74 29 47 71 16 5 6" > $D/갈래B.log 2>&1 &
wait; cat $D/갈래A.log $D/갈래B.log
