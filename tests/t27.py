import json
from playwright.sync_api import sync_playwright
items=json.load(open('/home/claude/items_fr_pdfjs.json'))
with sync_playwright() as p:
    b=p.chromium.launch();pg=b.new_page(viewport={'width':1400,'height':1000});errs=[];pg.on('pageerror',lambda e:errs.append(str(e)))
    pg.goto('file:///home/claude/pkg/app/index.html')
    pg.evaluate("""(items)=>{const P=parseProj(items.map(linesOf));P.itens.find(i=>/CERCA/.test(i.nome)).q=0.7;P.itens.find(i=>/CERCA/.test(i.nome)).total=6121.5;const c={id:uid(),nome:'X',cpf:'1',cidade:'C',tel:'',projeto:'',banco:'',valor:0,receber:0,status:'Pendente',missing:[],docs:[],info:{}};db.clients.unshift(c);applyProj(c,P);c.docs.push(...modelosProj(c).map(m=>mk('Orcamento',c,m)),mk('Recibo',c));sel=c.id}""",items)
    for i,t in enumerate(pg.evaluate("cur().docs.map(d=>d.title)")):
        pg.evaluate(f"ed=cur().docs[{i}].id;render()");print(t,'|',pg.inner_text('#sum'))
        if 'Cerca' in t: print(pg.inner_text('#pv tbody'),pg.inner_text('#pv .omo'))
    pg.evaluate("ed=cur().docs.find(d=>d.tp==='Recibo').id;render()")
    print('cerca recibos',pg.evaluate("cur().docs.find(d=>d.tp==='Recibo').d.items.filter(x=>x.m==='km'&&x.on).reduce((a,x)=>a+tot(x,D()),0)"))
    print(errs)
