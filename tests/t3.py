import json
from playwright.sync_api import sync_playwright
items=json.load(open('/home/claude/items.json'))
MOCK="""
window.__calls=[];window.__key=false;
window.api={backup:async()=>true,restore:async()=>null,
 aiStatus:async()=>window.__key,aiSetKey:async k=>{window.__key=!!k;return true},
 aiAsk:async o=>{window.__calls.push(o);return {text:'TEXTO IA ['+o.user.split('\\n')[1]+']'}}};
"""
with sync_playwright() as p:
    b=p.chromium.launch();pg=b.new_page(viewport={'width':1300,'height':1000})
    errs=[];pg.on('pageerror',lambda e:errs.append(str(e)));pg.on('dialog',lambda d:d.accept())
    pg.add_init_script(MOCK)
    pg.goto('file:///home/claude/pkg/app/index.html')
    pg.evaluate("""(items)=>{const P=parseProj(items.map(linesOf));P.arquivo='PROJETO.pdf';const c={id:uid(),nome:'',cpf:'',cidade:'',tel:'',projeto:'',banco:'',valor:0,receber:0,status:'Pendente',missing:[],docs:[],info:{}};db.clients.unshift(c);applyProj(c,P);c.docs.push(mk('Laudo',c),mk('Parecer',c));sel=c.id;tab='docs';render();ed=cur().docs[1].id;render()}""",items)
    # sem chave: clicar IA abre o modal
    pg.click("text=✨ IA >> nth=0") if False else None
    pg.locator("#form button:has-text('✨ IA')").first.click()
    pg.wait_for_timeout(300)
    print('modal aberto:',pg.evaluate("$('aim').style.display"),'| status:',pg.inner_text('#aist'))
    pg.fill('#aikey','gsk_teste123');pg.click("#aim button:has-text('Salvar')");pg.wait_for_timeout(300)
    print('status apos salvar:',pg.inner_text('#aist'))
    pg.click("#aim button:has-text('Fechar')")
    # pedido + gerar um bloco
    pg.fill("#form input[placeholder^='Pedido']","mais direto");pg.wait_for_timeout(100)
    pg.locator("#form button:has-text('✨ IA')").nth(1).click();pg.wait_for_timeout(500)
    c=pg.evaluate("window.__calls")
    print('chamadas:',len(c),'| modelo:',c[0]['model']);u=c[0]['user']
    print('tem CPF/RG no contexto?',any(x in u for x in ['516.602','516602375','9121951','CEP 49820']))
    print('pedido no prompt:', 'mais direto' in u, '| tem nome:', 'LELIA' in u)
    print('sup agora:',pg.evaluate("cur().docs[1].d.sup"))
    print('botao desfazer:',pg.locator("#form button:has-text('Desfazer')").count())
    pg.locator("#form button:has-text('Desfazer')").first.click();pg.wait_for_timeout(200)
    print('apos desfazer comeca com:',pg.evaluate("cur().docs[1].d.sup")[:60])
    # todos
    pg.click("#form button:has-text('Melhorar todos')");pg.wait_for_timeout(1500)
    print('total chamadas:',len(pg.evaluate("window.__calls")),'|',pg.evaluate("['obj','sup','ins','ati','com','inv'].map(k=>cur().docs[1].d[k].slice(0,18))"))
    pg.screenshot(path='/tmp/ia_parecer.png',full_page=False)
    # laudo
    pg.evaluate("ed=cur().docs[0].id;render()")
    pg.locator("#form button:has-text('✨ IA')").nth(2).click();pg.wait_for_timeout(400)
    print('laudo rec:',pg.evaluate("cur().docs[0].d.rec")[:60], '| ctx tem linhas:', 'linhas' in pg.evaluate("window.__calls").pop()['user'])
    print('erros JS:',errs);b.close()
