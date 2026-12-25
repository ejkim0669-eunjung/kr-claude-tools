cd /c/hometax-axtax; D=debug_explore/제출제외; T="/c/Users/admin/AppData/Local/Temp/claude/9538279322f0a5ff/36a96c47-e141-4695-aaf8-14c8bea38925/tasks"
eval "$(sed -n '/^writers()/p;/^free()/p' $D/all865.sh)"
for i in $(seq 1800); do [ -s "$T/b0q59kn10.output" ] && break; sleep 10; done
[ -s "$T/b0q59kn10.output" ] || { echo "앞 작업이 5시간 안에 안 끝남 — 접대비 안 걺"; exit 1; }
one() { for k in 1 2 3; do free; python -I -u wehago_except3_axtax.py --card --ent --rows $1 --apply > $D/접대비$1_$k.log 2>&1; grep -qE "재조회|풀린 줄 0|올해 기수가 아님" $D/접대비$1_$k.log && break; sleep 8; done
  echo "== $1 (시도 $k)"; grep -hE "풀린 줄|재조회|멈춤|중단|Fail|Error" $D/접대비$1_*.log | cut -c1-330
  ! grep -hE "재조회" $D/접대비$1_*.log | grep -qvE "안 걸린 줄 0 · 딴 줄 바뀜 0"; }
one 30 || { echo "시험 회사 대조 다름 — 전부 멈춤"; exit 1; }
grep -qE "카드 칸 없는 줄 0" $D/접대비30_*.log || { echo "시험 회사가 안 걸림(칸 없음 등) — 전부 멈춤"; exit 1; }
lane() { for n in $1; do one $n || { echo "대조 다름 — 이 갈래 멈춤"; return; }; done; }
lane "2 72 31 18 85 70 5 38 74 87" > $D/접대비A.log 2>&1 &
lane "33 86 29 16 75 90 34 44 40 69 32 11 17 71 4" > $D/접대비B.log 2>&1 &
wait; cat $D/접대비A.log $D/접대비B.log
