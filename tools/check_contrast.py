#!/usr/bin/env python3
"""量每一頁文字和底色的對比（深色、淺色），不夠清楚就列出來。每次改版面或顏色後跑一次。
用法：先在專案資料夾開 python3 -m http.server 8765，再執行 python3 tools/check_contrast.py
標準：一般文字 4.5:1，大字 3:1。用範例資料，不會碰到正式資料。有問題時結束碼是 1。
只要元素的字色寫死（例如照紙本的黑字），底色也要一起寫死，不能沿用主題的底色。"""
import asyncio, sys
from playwright.async_api import async_playwright
URL = 'http://localhost:8765/?demo'
JS = r"""()=>{const P=c=>{const m=c.match(/[\d.]+/g).map(Number);if(c.startsWith('color('))for(let i=0;i<3;i++)m[i]*=255;return m.length<4?[...m,1]:m},mix=(f,b)=>f.slice(0,3).map((v,i)=>v*f[3]+b[i]*(1-f[3])),L=c=>{const a=c.map(v=>{v/=255;return v<=.03928?v/12.92:((v+.055)/1.055)**2.4});return .2126*a[0]+.7152*a[1]+.0722*a[2]};
const bg=e=>{const st=[];for(let x=e;x;x=x.parentElement){const s=getComputedStyle(x);const c=P(s.backgroundColor);if(c[3]>0)st.push(c);if(c[3]===1)break}let b=[255,255,255];for(const c of st.reverse())b=mix(c,b);return b};
const root=document.querySelector('dialog[open]')||document.body,o={};
for(const e of root.querySelectorAll('*')){if(!(e instanceof HTMLElement))continue;const t=[...e.childNodes].filter(n=>n.nodeType===3&&n.textContent.trim()).map(n=>n.textContent.trim()).join(' ');const isIn=/INPUT|SELECT|TEXTAREA/.test(e.tagName);if(!t&&!(isIn&&e.value))continue;if(e.tagName==='I'||e.closest('[hidden]')||e.tagName==='OPTION'||e.tagName==='SCRIPT'||e.tagName==='STYLE')continue;const r=e.getBoundingClientRect();if(!r.width||!r.height)continue;const s=getComputedStyle(e);if(s.visibility==='hidden')continue;let op=1;for(let x=e;x;x=x.parentElement)op*=+getComputedStyle(x).opacity;if(e.closest('[aria-disabled=true],:disabled'))continue;
const b=bg(e),f=P(s.color);f[3]*=op;const c=mix(f,b),a=L(c),d=L(b),q=(Math.max(a,d)+.05)/(Math.min(a,d)+.05),big=parseFloat(s.fontSize)>=24||(parseFloat(s.fontSize)>=18.6&&+s.fontWeight>=700);if(q<(big?3:4.5)){const k=e.tagName.toLowerCase()+'.'+(e.className||'')+' '+q.toFixed(1);(o[k]=o[k]||[]).push((t||e.value).slice(0,18))}}
return Object.entries(o).map(([k,v])=>k+' ×'+v.length+' '+v.slice(0,3).join('｜'))}"""
PAGES = 'home inv fee report vou cash staff trash set help'.split()
DIALOGS = [('report', '#manEdit'), ('report', '#printYear'), ('report', '#govReport'), ('report', '#addIncome'), ('fee', '#addKid'), ('fee', '#printRcptAll'), ('fee', '#printSign'), ('fee', '#fpStart')]
CLOSE = "document.querySelectorAll('dialog[open]').forEach(d => d.close())"


async def main():
    bad = 0
    async with async_playwright() as pw:
        b = await pw.chromium.launch()
        for scheme in ('dark', 'light'):
            p = await b.new_page(viewport={'width': 390, 'height': 844}, color_scheme=scheme)
            await p.goto(URL); await p.wait_for_selector('#view section'); await p.wait_for_timeout(400); await p.evaluate(CLOSE)

            async def chk(name):
                nonlocal bad
                await p.wait_for_timeout(150)
                for x in await p.evaluate(JS):
                    bad += 1; print(f'{scheme} {name}：{x}')
            # 自訂經費來源（例如開辦費）的表也要量到
            await p.evaluate("""() => { const a = __app.store, id = Object.keys(a.state.months).find(k => a.state.months[k].manual), d = a.state.months[id]; if (d) a.set('months', id, { manual: { rows: [...d.manual.rows, { k: 'cus', l: '開辦費', a: 1 }, { k: 'cusIn', l: '開辦費', a: 2 }], at: 1 } }) }""")
            for v in PAGES:
                await p.evaluate('v => __app.go(v)', v); await p.evaluate("document.querySelectorAll('details').forEach(d => d.open = true)"); await chk(v)
            for v, sel in DIALOGS:
                await p.evaluate('v => __app.go(v)', v)
                if not await p.query_selector(sel): continue
                await p.click(sel); await p.wait_for_timeout(250); await chk(sel); await p.evaluate(CLOSE)
            await p.close()
        await b.close()
    print('對比不足', bad, '處'); sys.exit(1 if bad else 0)

asyncio.run(main())
