# 회사들을 차례로, 끊기면 40초 쉬고 다시(최대 4번). 이미 들어간 줄은 스크립트가 건너뜀. 첫 인자 = 이 이름의 회사 로그가 끝날 때까지 기다릴 앞 작업(없으면 -)
cd /c/hometax-axtax
while pgrep -f "entcode_lane.sh $1" >/dev/null 2>&1; do sleep 5; done; shift
for a in "$@"; do r=${a%-*}; s=""; [ "$a" != "$r" ] && s="--sub ${a#*-}"
for z in 1 2 3 4; do
python -I wehago_entcode_axtax.py --apply --rows $r $s --solo 02 --sheet "C:/Users/admin/Desktop/접대비_적요코드_2026_미리보기_20261225.xlsx" > debug_explore/제출제외/적요_$a.log 2>&1
if grep -q "재조회" debug_explore/제출제외/적요_$a.log; then break; fi; sleep 40; done
echo "== $a ($z)"; grep -v "retrying\|waiting\|scroll" debug_explore/제출제외/적요_$a.log | tail -3 | cut -c1-300; done
