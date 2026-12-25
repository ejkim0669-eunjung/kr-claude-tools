cd /c/hometax-axtax; D=debug_explore/제출제외; O="/c/Users/admin/AppData/Local/Temp/claude/9538279322f0a5ff/36a96c47-e141-4695-aaf8-14c8bea38925/tasks/bql4wox66.output"
for i in $(seq 1440); do [ -s "$O" ] && break; sleep 10; done
[ -s "$O" ] || { echo "앞 작업이 4시간 안에 안 끝남 — 72번 안 넣음"; exit 1; }
sed 's/^lane "60.*$/lane "72"/; /^lane "2 17/d; /^wait;/d' $D/all865.sh > $D/run72.sh; bash $D/run72.sh
