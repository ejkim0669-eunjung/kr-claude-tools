print(sa.evaluate("""()=>{
 const out=[];
 for(const e of document.querySelectorAll('*')){
   if(e.children.length===0 && (e.textContent||'').includes('내국인주민등록번호')){
     let p=e; const chain=[];
     for(let i=0;i<5&&p;i++){chain.push(p.tagName+'.'+(p.className||'').toString().slice(0,60));p=p.parentElement;}
     out.push(chain.join(' < '));
     out.push((e.parentElement.parentElement.outerHTML||'').slice(0,1500));
   }}
 return out;}"""))
