# 읽기만: 비면 → 거래처등록 → 일반전표 다시 읽기
cd /c/hometax-axtax; R=1,2,4,5,6,11,14,15,17,18,30,33,34,39,40,47,59,71,72,74,85,86,87; L=debug_explore/채권채무코드/trade_master_log.txt; OK=0
for i in $(seq 1 480); do
 if python -I -u debug_explore/채권채무코드/trade_master.py $R > $L 2>&1; then OK=1; break; fi
 grep -q "나중에" $L || { tail -5 $L; exit 1; }; sleep 15; done
[ $OK = 1 ] || { echo "끝내 비지 않음 — 아무것도 안 읽음"; exit 3; }   # 겹쳐 돌리지 않음
grep -cE "^줄 [0-9]" $L
python -I -u wehago_trade_code_from_axtax.py --fresh --rows $R --skip 71:20261201:3,71:20261201:4,71:20261205:3,17:20261222:1 > debug_explore/채권채무코드/fresh_log2.txt 2>&1
grep -E "실패|로그인" debug_explore/채권채무코드/fresh_log2.txt; tail -2 debug_explore/채권채무코드/fresh_log2.txt
