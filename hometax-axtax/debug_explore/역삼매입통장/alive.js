// 위하고 탭이 응답하는지(읽기만). 풀리면 끝, 아니면 100초 뒤 끝
const one=t=>new Promise(r=>{const w=new WebSocket(t.webSocketDebuggerUrl);const T=setTimeout(()=>{try{w.close()}catch(e){};r(false)},4000);
w.onopen=()=>w.send(JSON.stringify({id:2,method:"Runtime.evaluate",params:{expression:"1"}}));w.onmessage=()=>{clearTimeout(T);w.close();r(true)};w.onerror=()=>{clearTimeout(T);r(false)}});
(async()=>{const t0=Date.now();while(Date.now()-t0<95000){const L=(await(await fetch("http://127.0.0.1:9333/json")).json()).filter(t=>t.type=="page"&&/wehago/.test(t.url));
const a=await Promise.all(L.map(one));console.log(Math.round((Date.now()-t0)/1000)+"초",a.filter(Boolean).length+"/"+a.length);if(a.length&&a.every(Boolean))return;await new Promise(r=>setTimeout(r,8000))}})()
