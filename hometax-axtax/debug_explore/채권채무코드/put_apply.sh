# 위하고가 60초 비면 put_20261225.txt 줄 넣기 → 그 회사들 일반전표 새로 읽어 대조. 끝내 안 비면 아무것도 안 함.
cd /c/hometax-axtax; D=debug_explore/채권채무코드
busy(){ powershell -NoProfile -c "Get-CimInstance Win32_Process -Filter \"name like 'python%'\" | % CommandLine" | grep "\.py" | grep -vE "server\.py|scan\.py"; }
n=0; for i in $(seq 1 450); do if busy >/dev/null; then n=0; else n=$((n+1)); fi; [ $n -ge 4 ] && break; sleep 15; done
[ $n -ge 4 ] || { echo "끝내 비지 않음 — 안 넣음"; exit 3; }
python -I -c "import time;time.sleep(60) # hold.py"   # scan.py 가 비켜 줄 시간
if busy; then echo "그사이 다른 작업 시작 — 안 넣음"; exit 3; fi
python -I -u wehago_trade_code_from_axtax.py --rows 5,17,18,71,85 --put "$(cat $D/put_20261225.txt)" --apply > $D/put_log.txt 2>&1; echo "넣기 종료 $?"
touch -d yesterday $D/전체빈줄/gl_{005,017,018,071,085}.json
python -I -u wehago_trade_code_from_axtax.py --rows 5,17,18,71,85 --fresh > $D/put_fresh.txt 2>&1
tail -25 $D/put_log.txt; cat $D/put_fresh.txt; date
