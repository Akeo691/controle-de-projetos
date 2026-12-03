import json
from playwright.sync_api import sync_playwright
items=json.load(open('/home/claude/items_fr_pdfjs.json'))
with sync_playwright() as p:
    b=p.chromium.launch();pg=b.new_page(viewport={'width':1400,'height':900});errs=[];pg.on('pageerror',lambda e:errs.append(str(e)))
    pg.goto('file:///home/claude/pkg/app/index.html')
    pg.evaluate("""(items)=>{const P=parseProj(items.map(linesOf));P.arquivo='x.pdf';const c={id:uid(),nome:'',cpf:'',cidade:'',tel:'',projeto:'',banco:'',valor:0,receber:0,status:'Pendente',missing:[],docs:[],info:{}};db.clients.unshift(c);applyProj(c,P);c.docs.push(mk('Laudo',c),mk('Parecer',c),mk('Orcamento',c));c.decl={};
      const d=JSON.parse(JSON.stringify(c));d.id=uid();d.nome='MARIA DA SILVA';d.status='Andamento';db.clients.push(d);sel=c.id;render()}""",items)
    print('docs',pg.evaluate("cur().docs.map(d=>d.tp)"))
    pg.screenshot(path='/tmp/dx/ui_light.png')
    # navegação
    pg.evaluate("tab='docs';render();tab='decl';render();sel=db.clients[1].id;tab='dados';render()")
    print('nav',pg.evaluate("[NAV.i,NAV.h.length]"))
    pg.mouse.click(5,5)
    pg.evaluate("document.dispatchEvent(new MouseEvent('mouseup',{button:3,bubbles:true}))")
    pg.evaluate("window.dispatchEvent(new MouseEvent('mouseup',{button:3}))");pg.wait_for_timeout(400)
    print('apos voltar',pg.evaluate("[NAV.i,sel===db.clients[1].id,tab]"))
    pg.wait_for_timeout(400);pg.evaluate("window.dispatchEvent(new MouseEvent('mouseup',{button:4}))")
    print('apos avancar',pg.evaluate("[NAV.i,sel===db.clients[1].id,tab]"))
    # status
    pg.select_option('select.stsel','Receber');print('status',pg.evaluate("cur().status"))
    pg.select_option('#list .item select.st >> nth=0','Concluido');print(pg.evaluate("db.clients.map(c=>c.status)"))
    pg.click('#thb');pg.wait_for_timeout(200);print(pg.evaluate("document.documentElement.dataset.theme"))
    pg.screenshot(path='/tmp/dx/ui_dark.png');print(errs)
