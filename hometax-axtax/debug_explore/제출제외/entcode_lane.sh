# 회사들을 차례로 (쓰기 — 승인된 엑셀 줄만)
cd /c/hometax-axtax
for a in "$@"; do r=${a%-*}; s=""; [ "$a" != "$r" ] && s="--sub ${a#*-}"
python -I wehago_entcode_axtax.py --apply --rows $r $s --solo 02 --sheet "C:/Users/admin/Desktop/접대비_적요코드_2026_미리보기_20261225.xlsx" > debug_explore/제출제외/적요_$a.log 2>&1
echo "== $a"; tail -4 debug_explore/제출제외/적요_$a.log; done
