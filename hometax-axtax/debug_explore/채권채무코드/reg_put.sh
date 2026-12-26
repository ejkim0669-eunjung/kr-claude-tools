# bash reg_put.sh 번호 "거래처이름=날짜:전표,…" […]  위하고가 60초 비면 새 거래처 등록·넣기 → 거래처등록·일반전표 새로 읽기 → 전체 엑셀. 끝내 안 비면 아무것도 안 함. ★승인 뒤에만
cd /c/hometax-axtax; D=debug_explore/채권채무코드
busy(){ powershell -NoProfile -c "Get-CimInstance Win32_Process -Filter \"name like 'python%'\" | % CommandLine" | grep "\.py" | grep -vE "server\.py|scan\.py"; }
n=0; for i in $(seq 1 450); do if busy >/dev/null; then n=0; else n=$((n+1)); fi; [ $n -ge 4 ] && break; sleep 15; done
[ $n -ge 4 ] || { echo "끝내 비지 않음 — 안 넣음"; exit 3; }
python -I -c "import time;time.sleep(60) # hold.py"
if busy; then echo "그사이 다른 작업 시작 — 안 넣음"; exit 3; fi
no=$1; tag=$(printf %03d $no); date; python -I -u $D/reg_put.py "$@" --apply; rc=$?; echo "넣기 종료 $rc"; [ $rc = 0 ] || exit $rc
python -I -u $D/trade_master.py $no | tail -2 | cut -c1-200
touch -d yesterday $D/전체빈줄/gl_$tag.json
python -I -u wehago_trade_code_from_axtax.py --rows $no --fresh
python -I wehago_trade_code_from_axtax.py --skip "17:20261222:1" | tail -1; date   # 한 회사만 돌린 엑셀을 전체로 되돌림
