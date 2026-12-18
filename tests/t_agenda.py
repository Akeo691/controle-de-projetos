# Teste da Agenda de prazos (1.2.16): 2 clientes de exemplo + 1 cliente antigo sem agenda.
# Roda com:  python3 tests/t_agenda.py   (precisa de playwright + chromium)
import json, os, re, sys
from playwright.sync_api import sync_playwright
RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SHOTS = os.environ.get('SHOTS', '/tmp/shots_agenda'); os.makedirs(SHOTS, exist_ok=True)
def parc(n, d, ass, outros):
    return {'n': n, 'date': d, 'total': round(ass + outros, 2), 'bnb': [n], 'items': {'Matrizes': outros, 'Assessoria técnica': ass}}
def proj(datas, ass):
    ps = [parc(i + 1, d, ass[i], 8000.0 * (i + 1)) for i, d in enumerate(datas)]
    return {'nome': 'X', 'ass': [], 'parcelas': ps, 'assTotal': sum(ass), 'itens': [{'nome': 'Matrizes', 'ass': False, 'total': 1}, {'nome': 'Assessoria técnica', 'ass': True, 'total': sum(ass)}], 'avisos': []}
base = {'missing': [], 'docs': [], 'info': {}, 'tel': '', 'projeto': 'Bovinocultura', 'banco': 'BNB', 'cidade': 'Canindé/SE', 'valor': 50000}
A = dict(base, id='cliA', nome='MARIA EXEMPLO DA SILVA', cpf='111.222.333-44', status='Receber', receber=3000,
         proj=proj(['10/06/2026', '20/12/2026', '27/12/2026', '15/03/2027', '15/09/2027', '15/03/2028'], [500, 500, 500, 500, 500, 500]))
B = dict(base, id='cliB', nome='JOAO EXEMPLO DOS SANTOS', cpf='555.666.777-88', status='Andamento', receber=1500,
         proj=proj(['31/08/2026', '31/01/2027', '31/08/2027', '28/02/2028', '31/08/2028', '28/02/2029'], [250, 250, 250, 250, 250, 250]))
L = dict(base, id='cliL', nome='CLIENTE ANTIGO SEM AGENDA', cpf='999.888.777-66', status='Concluido', receber=800, extra='manter')
seed = {'clients': [A, B, L]}
MOCK = """window.__av=[];window.api={backup:async()=>true,restore:async()=>null,aiStatus:async()=>false,projGet:async()=>({}),
 agendaAvisos:async l=>{window.__av.push(l);return l.length},onAgendaAbrir:f=>{window.__abrir=f},onUpdate:()=>{},onNav:()=>{},version:async()=>'1.2.16'};
if(!localStorage.getItem('cp_db')) localStorage.setItem('cp_db', %s);""" % json.dumps(json.dumps(seed))
ok = True
def chk(nome, cond, info=''):
    global ok
    print(('✔ ' if cond else '✘ ') + nome + (' → ' + str(info) if info != '' else ''))
    ok = ok and bool(cond)
with sync_playwright() as p:
    b = p.chromium.launch(args=['--lang=pt-BR'], **({'executable_path': os.environ['CHROMIUM']} if os.environ.get('CHROMIUM') else {})); ctx = b.new_context(viewport={'width': 1360, 'height': 900}, locale='pt-BR', timezone_id='America/Maceio')
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda d: d.accept())
    pg.clock.install(time='2026-12-18T10:00:00')
    pg.add_init_script(MOCK)
    pg.goto('file://' + RAIZ + '/app/index.html'); pg.wait_for_timeout(300)
    ev = lambda s: pg.evaluate(s)
    chk('hoje no relógio de teste', ev('today()') == '2026-12-18', ev('today()'))
    ag = ev("db.clients.find(c=>c.id==='cliA').agenda.map(r=>r.k+'='+(r.auto||'-'))")
    print('  A:', ag)
    chk('A: 6 parcelas do projeto + 6 da assessoria', len(ag) == 12)
    chk('A: 1ª assessoria = 1ª parcela do projeto (10/06/2026)', 'ass-1=2026-06-10' in ag)
    chk('A: assessoria de 6 em 6 meses', all(x in ag for x in ['ass-2=2026-12-10', 'ass-3=2027-06-10', 'ass-6=2028-12-10']))
    agb = ev("db.clients.find(c=>c.id==='cliB').agenda.filter(r=>r.tipo==='ass').map(r=>r.auto)")
    chk('B: fim de mês (31/08 + 6 meses = 28/02; +18 = 28/02/2028 → 29/02)', agb[:3] == ['2026-08-31', '2027-02-28', '2027-08-31'] and agb[3] == '2028-02-29', agb)
    # cliente antigo: só ganha o campo agenda
    l2 = ev("db.clients.find(c=>c.id==='cliL')"); ag_l = l2.pop('agenda')
    ref = json.loads(json.dumps(L)); ref['info'] = {}; ref['missing'] = []
    chk('antigo: dados iguais, só ganhou agenda vazia', l2 == ref and ag_l == [], '')
    # badge e selo
    pg.screenshot(path=SHOTS + '/01_home_claro.png')
    selo = pg.inner_text('.agselo'); print('  selo:', selo.replace('\n', ' | '))
    cont = ev('agContagem()'); print('  contagem:', {k: cont[k] if k != 'prox' else (cont[k] and cont[k]['d']) for k in cont})
    chk('selo: 2 prazos esta semana (20/12 de A) e atrasados', cont['semana'] >= 1 and cont['atr'] >= 1, cont['semana'])
    chk('cabeçalho mostra o selo', pg.locator('#agbd i').count() >= 1)
    # avisos
    pg.clock.run_for(7000); pg.wait_for_timeout(100)
    av = ev('window.__av'); chk('aviso ao abrir o programa (6 s depois)', len(av) == 1, len(av))
    lista = av[0]; print('  avisos:', json.dumps(lista, ensure_ascii=False)[:600])
    chk('aviso por cliente, A e B, sem o cliente Concluído', {x['id'] for x in lista} == {'cliA', 'cliB'}, [x['id'] for x in lista])
    chk('nenhum CPF nos avisos', '111.222' not in json.dumps(lista))
    pg.clock.run_for(3600000); pg.wait_for_timeout(100)
    chk('repete a cada hora', len(ev('window.__av')) == 2)
    # tela de prazos
    pg.click('#agb'); pg.wait_for_timeout(150)
    chk('abre Próximos prazos', pg.locator('text=Próximos prazos').count() >= 1)
    n_todos = pg.locator('.agr').count(); print('  linhas (todos em aberto):', n_todos)
    pg.screenshot(path=SHOTS + '/02_agenda_claro.png')
    for f in ['semana', 'mes', 'atrasados']:
        pg.click(f"#det .stats .pill:nth-child({['todos','semana','mes','atrasados'].index(f)+1})"); pg.wait_for_timeout(100)
        n = pg.locator('.agr').count(); ds = ev("[...document.querySelectorAll('.agr .agch')].map(e=>e.textContent)")
        print('  filtro', f, n, ds[:4])
        if f == 'atrasados': chk('atrasados: só vencidos', n >= 1 and all('venceu' in d for d in ds))
        if f == 'semana': chk('esta semana: A tem parcela em 20/12 (em 2 dias) e nada vencido', all('venceu' not in d for d in ds) and any('2 dias' in d for d in ds))
    pg.screenshot(path=SHOTS + '/03_agenda_atrasados.png')
    # voltar/avançar do mouse mantém
    ev("agf='todos';render()")
    pg.click('.agr >> nth=0'); pg.wait_for_timeout(150)
    chk('clique na linha abre o cliente (aba Prazos)', ev('sel') in ('cliA', 'cliB') and ev('tab') == 'prazos' and ev('agv') == False)
    chk('aba Prazos mostra a data por extenso (dd/mm/aaaa), sem ambiguidade', 'qua, 10/06/2026' in pg.inner_text('#det') or 'seg, 31/08/2026' in pg.inner_text('#det'))
    pg.screenshot(path=SHOTS + '/04_prazos_cliente.png')
    pg.click('#nvb'); pg.wait_for_timeout(150)
    chk('botão ◀ volta para a agenda', ev('agv') == True and ev('sel') is None)
    # editar data à mão (cliente A, 2ª parcela da assessoria) e sobreviver a recalculo/reimportação
    ev("abrirCli('cliA','prazos')")
    pg.fill("input[aria-label='Data de Assessoria — 2ª parcela semestral']", '2027-01-15'); pg.wait_for_timeout(120)
    r = ev("db.clients[0].agenda.find(r=>r.k==='ass-2')")
    chk('data editada à mão fica em "data" e a automática é mantida', r['data'] == '2027-01-15' and r['auto'] == '2026-12-10', r)
    ev("applyProj(db.clients[0],JSON.parse(JSON.stringify(db.clients[0].proj)));agendaSync(db.clients[0])")
    chk('reimportar o projeto mantém a data editada', ev("db.clients[0].agenda.find(r=>r.k==='ass-2').data") == '2027-01-15')
    pg.click("button:has-text('↺ automática')"); pg.wait_for_timeout(100)
    chk('↺ volta para a automática', ev("db.clients[0].agenda.find(r=>r.k==='ass-2').data") is None)
    # recebida: sai dos avisos e muda o a receber
    print('  A antes:', ev("db.clients[0].id+' '+db.clients[0].receber+' '+JSON.stringify(db.clients[0].agenda.filter(r=>r.recebido))"))
    antes = ev("agReceber(db.clients[0])")
    av0 = len([x for x in ev('agAvisos()') if x['id'] == 'cliA'])
    ev("agMarca('cliA','ass-1',true)"); ev("agMarca('cliA','proj-1',true)")
    depois = ev("agReceber(db.clients[0])")
    chk('recebida: total a receber da assessoria diminui (3000 → 2500)', (antes, depois) == (3000, 2500), (antes, depois))
    t = [x for x in ev('agAvisos()') if x['id'] == 'cliA'][0]['corpo']
    chk('recebida: sai dos avisos', 'Assessoria — 1ª' not in t and 'Parcela 1 do projeto' not in t, t.replace('\n', ' / '))
    chk('status continua A receber enquanto falta parcela', ev("db.clients[0].status") == 'Receber')
    for i in range(2, 7): ev(f"agMarca('cliA','ass-{i}',true)")
    chk('todas as da assessoria recebidas → Concluído (após confirmar)', ev("db.clients[0].status") == 'Concluido' and ev("agReceber(db.clients[0])") == 0)
    ev("agMarca('cliA','ass-3',false)")
    chk('desmarcar uma → volta para A receber', ev("db.clients[0].status") == 'Receber')
    ev("agMarca('cliA','ass-3',true)")
    # prazo manual
    ev("abrirCli('cliB','prazos')"); pg.fill('#agmx', 'Visita técnica'); pg.fill('#agmd', '2026-12-21'); pg.fill('#agmv', '150,00'); pg.click("button:has-text('+ Adicionar')"); pg.wait_for_timeout(100)
    chk('prazo manual criado', ev("db.clients[1].agenda.some(r=>r.tipo==='man'&&r.desc==='Visita técnica'&&r.data==='2026-12-21'&&r.valor===150)"))
    # persistência
    pg.reload(); pg.wait_for_timeout(300)
    chk('após reabrir: edições e recebidos continuam', ev("db.clients[0].agenda.filter(r=>r.recebido).length") >= 7 and ev("db.clients[1].agenda.some(r=>r.tipo==='man')"))
    # .ics
    ics = ev('agIcsTexto()'); open(SHOTS + '/teste.ics', 'w', newline='').write(ics)
    ls = ics.split('\r\n')
    chk('ics: CRLF, começa/termina certo', ics.startswith('BEGIN:VCALENDAR\r\n') and ics.endswith('END:VCALENDAR\r\n') and '\n' not in ics.replace('\r\n', ''))
    chk('ics: linhas ≤ 75 bytes', all(len(l.encode()) <= 75 for l in ls), max(len(l.encode()) for l in ls))
    nev = ics.count('BEGIN:VEVENT'); chk('ics: eventos = prazos em aberto com data', nev == ev("agTodos().filter(x=>agAtivo(x)&&!x.r.recebido&&x.d).length") and nev > 0, nev)
    chk('ics: sem CPF/endereço, sem cliente concluído', not re.search(r'\d{3}\.\d{3}\.\d{3}', ics) and 'ANTIGO' not in ics)
    m = re.search(r'DTSTART;VALUE=DATE:(\d{8})\r\nDTEND;VALUE=DATE:(\d{8})', ics); chk('ics: DTEND = dia seguinte', all((__import__('datetime').datetime.strptime(a, '%Y%m%d') + __import__('datetime').timedelta(days=1)).strftime('%Y%m%d') == c for a, c in re.findall(r'DTSTART;VALUE=DATE:(\d{8})\r\nDTEND;VALUE=DATE:(\d{8})', ics)), m.groups() if m else None)
    chk('ics: UIDs únicos', len(set(re.findall(r'UID:(.*)', ics))) == nev)
    print('  amostra:\n   ' + '\n   '.join(ls[8:20]))
    # configurações
    ev("localStorage.setItem('cp_agenda',JSON.stringify({on:false,dias:3}))"); n0 = len(ev('window.__av')); pg.clock.run_for(3600000); pg.wait_for_timeout(100)
    chk('avisos desligados nas configurações: não dispara', len(ev('window.__av')) == n0)
    ev("localStorage.setItem('cp_agenda',JSON.stringify({on:true,dias:1}))"); pg.clock.run_for(3600000); pg.wait_for_timeout(100)
    last = ev('window.__av')[-1]; print('  com 1 dia:', [x['titulo'] for x in last])
    chk('antecedência de 1 dia respeitada (sem prazos em 3+ dias)', '20/12' not in json.dumps(last) and len(ev('window.__av')) == n0 + 1)
    ev("cfgOpen('ag')"); pg.wait_for_timeout(120); pg.screenshot(path=SHOTS + '/05_config.png')
    pg.fill('#agdias', '14'); pg.press('#agdias', 'Tab'); chk('config salva dias', ev("JSON.parse(localStorage.getItem('cp_agenda')).dias") == 14 and ev("agCfg().on") == True)
    pg.click('#agm button:has-text("aviso de teste")'); pg.wait_for_timeout(100); chk('botão de teste manda aviso', 'teste' in json.dumps(ev('window.__av')[-1]).lower())
    ev("cfgClose()")
    # clique no aviso do Windows (simulado): main manda agenda:abrir
    ev("window.__abrir({id:'cliB'})"); chk('toast → abrir cliente', ev('sel') == 'cliB' and ev('tab') == 'prazos')
    ev("window.__abrir({agenda:true})"); chk('toast → abrir agenda', ev('agv') == True and ev('sel') is None)
    # visual: 4 estilos x claro/escuro
    for st in ['cristal', 'consultec', 'obsidian', 'papel']:
        for th in ['light', 'dark']:
            ev(f"document.documentElement.dataset.theme='{th}';setStyle('{st}');agGo(true)"); pg.wait_for_timeout(80)
            pg.screenshot(path=f'{SHOTS}/v_{st}_{th}.png')
    ev("document.documentElement.dataset.theme='light';setStyle('cristal');sel=null;agv=false;render()"); pg.screenshot(path=SHOTS + '/06_home_selo.png')
    chk('erros JS: []', not errs, errs)
    b.close()
print('\nRESULTADO:', 'TUDO OK' if ok else 'HÁ FALHAS'); sys.exit(0 if ok else 1)
