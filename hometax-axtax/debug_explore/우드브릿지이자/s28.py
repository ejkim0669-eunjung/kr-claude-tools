print(sa.evaluate("""()=>{const out=[];
for(const th of document.querySelectorAll('th, .tit, label, dt')){
  const t=(th.innerText||'').trim(); if(!['법인명(대표자명)','사업자등록번호','법인번호'].includes(t)) continue;
  const row=th.closest('tr')||th.parentElement; const ins=[...row.querySelectorAll('input')].map(i=>[i.type,i.className,i.value,i.maxLength,i.offsetWidth>0]);
  out.push([th.tagName,t,ins]);}
return out;}"""))
