# 다른 세션의 쓰기(--apply) 작업이 없는 순간을 기다려 check3 → biz2 실행 (최대 약 1시간 반)
for i in $(seq 1 1200); do
  n=$(powershell -NoProfile -Command "@(Get-CimInstance Win32_Process -Filter \"Name like 'python%'\" | Where-Object { \$_.CommandLine -match '--apply' }).Count")
  if [ "$n" = "0" ]; then echo "빔 $(date +%T)"; eval "$1"; echo "끝 $?"; exit; fi; sleep 3
done; echo "끝 못 기다림(남은 쓰기 $n)"
