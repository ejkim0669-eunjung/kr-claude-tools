# 읽기: Grids 안의 모든 그리드 칸 이름 (업로드 창 그리드 찾기)
import sys
sys.path.insert(0, r"C:\hometax-axtax"); sys.stdout.reconfigure(encoding="utf-8")
import wehago_research_salary_axtax as W
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    c = p.chromium.connect_over_cdp(W.CDP).contexts[0]
    sa = [pg for pg in c.pages if "SABK0102" in pg.url and "11246038" in pg.url][0]
    print(sa.evaluate("""() => { const r={keys:Object.keys(Grids)}; const seen=[];
      const tryg=(k,g)=>{ try{ if(g&&g.getColumns){ seen.push([k, g.getColumns().map(c=>((c.header&&c.header.text)||c.name)+(c.visible===false?'(숨김)':''))]); } }catch(e){} };
      for (const k of Object.keys(Grids)) { const v=Grids[k]; if (typeof v==='object' && v) { tryg(k,v); for (const kk of Object.keys(v)) tryg(k+'.'+kk, v[kk]); } }
      r.seen=seen; return JSON.stringify(r); }"""))
