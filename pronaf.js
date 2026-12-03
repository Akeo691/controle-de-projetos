// Aba "Planilha BNB": liga a tela app/pronaf.html ao Windows.
// O preenchimento usa o Preencher_PRONAF.vbs que fica na pasta da planilha do BNB.
const path = require('path'), fs = require('fs');
const { spawn } = require('child_process');
const { pathToFileURL } = require('url');

const PASTA_PADRAO = 'C:\\Suporte Tecnico a Projetos\\Planilha PRONAF-A2';
const VBS = 'Preencher_PRONAF.vbs';
const TELA = path.join(__dirname, 'app', 'pronaf.html');

// Kit da Planilha BNB que vai dentro do instalador (recursos/pronaf): os scripts do preenchimento e as bases.
// Ao abrir o programa, põe na pasta da planilha do BNB o que faltar:
// - scripts (Preencher_PRONAF.vbs, Importar_Base.ps1, MODELO): copia se faltar ou se o do programa for diferente
//   (o antigo fica como <nome>.antes-<versão>.bak na mesma pasta);
// - BASES: copia só se faltar (nunca troca as bases do usuário).
const KIT_SCRIPTS = ['Preencher_PRONAF.vbs', 'Importar_Base.ps1', 'MODELO_dados_cliente.txt'];
function instalarKit(app) {
  const r = { copiados: [], erros: [] };
  try {
    const kit = app.isPackaged ? path.join(process.resourcesPath, 'pronaf') : path.join(__dirname, 'recursos', 'pronaf');
    if (!fs.existsSync(kit)) return r;
    fs.mkdirSync(path.join(PASTA_PADRAO, 'BASES'), { recursive: true });
    const igual = (a, b) => { try { return fs.readFileSync(a).equals(fs.readFileSync(b)); } catch (e) { return false; } };
    for (const n of KIT_SCRIPTS) {
      const de = path.join(kit, n), para = path.join(PASTA_PADRAO, n);
      if (!fs.existsSync(de) || igual(de, para)) continue;
      try {
        if (fs.existsSync(para)) fs.copyFileSync(para, para + '.antes-' + app.getVersion() + '.bak');
        fs.copyFileSync(de, para); r.copiados.push(n);
      } catch (e) { r.erros.push(n + ': ' + e.message); }
    }
    const kb = path.join(kit, 'BASES');
    for (const n of fs.existsSync(kb) ? fs.readdirSync(kb) : []) {
      const para = path.join(PASTA_PADRAO, 'BASES', n);
      if (fs.existsSync(para)) continue;
      try { fs.copyFileSync(path.join(kb, n), para); r.copiados.push('BASES\\' + n); } catch (e) { r.erros.push(n + ': ' + e.message); }
    }
  } catch (e) { r.erros.push(e.message); }
  return r;
}

function iniciar({ app, ipcMain, dialog, BrowserWindow, readKey, writeKey, lerProj }) {
  try { const k = instalarKit(app); if (k.copiados.length || k.erros.length) console.log('kit Planilha BNB:', JSON.stringify(k)); } catch (e) {}
  const arqCfg = () => path.join(app.getPath('userData'), 'pronaf.json');
  const valida = (p) => !!p && fs.existsSync(path.join(p, VBS));
  const nomeSeguro = (n) => path.basename(String(n || 'PRONAF_CLIENTE.txt')).replace(/[^\w.\-]/g, '_');
  let rodando = false;

  function pastaProg() {
    let p = '';
    try { p = JSON.parse(fs.readFileSync(arqCfg(), 'utf8')).pasta || ''; } catch (e) {}
    if (valida(p)) return p;
    return valida(PASTA_PADRAO) ? PASTA_PADRAO : '';
  }

  // só a tela PRONAF (webview) pode usar estas funções
  function canal(nome, fn) {
    ipcMain.handle('pronaf:' + nome, async (e, o) => {
      if (e.sender.getType() !== 'webview') return { err: 'Acesso não permitido.' };
      const janela = BrowserWindow.fromWebContents(e.sender.hostWebContents) || undefined;
      try { return await fn(o || {}, janela); } catch (x) { return { err: String((x && x.message) || x) }; }
    });
  }

  // abre o Preencher_PRONAF.vbs; nunca dois ao mesmo tempo, porque ele digita na janela do Excel
  function executar(modo, janela, antes) {
    if (rodando) return { err: 'O preenchimento já está em andamento. Termine ou feche a janela "Preencher PRONAF" primeiro.' };
    const pasta = pastaProg();
    if (!pasta) return { err: 'Não achei o ' + VBS + '. Escolha a pasta da planilha em Configurações.' };
    if (antes) antes(pasta);
    rodando = true;
    return new Promise((ok) => {
      const wscript = path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'wscript.exe');
      const p = spawn(wscript, [path.join(pasta, VBS), modo], { cwd: pasta, detached: true, stdio: 'ignore' });
      p.once('error', (x) => { rodando = false; ok({ err: 'Não consegui abrir o preenchimento: ' + x.message }); });
      p.once('exit', () => { rodando = false; });
      p.once('spawn', () => {
        p.unref();
        if (janela) janela.minimize(); // deixa à vista o Excel e as perguntas do preenchimento
        ok({ ok: true });
      });
    });
  }

  canal('getKey', () => readKey('groq') || '');
  canal('setKey', ({ chave }) => /^gsk_/.test(String(chave || '')) && writeKey(chave, 'groq'));
  // uso da chave na leitura dos documentos (para a barra em ⚙ Configurações)
  canal('uso', ({ modelo, h, tok, status, msg }) => { const hh = {}; if (h && typeof h === 'object') for (const k of Object.keys(h)) if (/^(x-ratelimit-|retry-after)/.test(k)) hh[k] = String(h[k]).slice(0, 40); require('./ai').registraUso(app.getPath('userData'), { modelo, tipo: 'leitura', h: hh, tok, status: Number(status) || 0, msg: String(msg || '').slice(0, 400) }); return true; });
  canal('projetista', () => (lerProj ? lerProj() : {}));
  canal('pasta', () => pastaProg());
  canal('escolherPasta', async (o, janela) => {
    const r = await dialog.showOpenDialog(janela, { title: 'Escolha a pasta Planilha PRONAF-A2', defaultPath: pastaProg() || 'C:\\', properties: ['openDirectory'] });
    if (r.canceled || !r.filePaths[0]) return { ok: false };
    if (!valida(r.filePaths[0])) return { err: 'Essa pasta não tem o ' + VBS + '. Escolha a pasta Planilha PRONAF-A2.' };
    fs.writeFileSync(arqCfg(), JSON.stringify({ pasta: r.filePaths[0] }));
    return { ok: true, pasta: r.filePaths[0] };
  });
  canal('abrirCliente', async (o, janela) => {
    const r = await dialog.showOpenDialog(janela, { title: 'Escolha a pasta do cliente', properties: ['openDirectory'] });
    if (r.canceled || !r.filePaths[0]) return { ok: false };
    const dir = r.filePaths[0];
    const arquivos = fs.readdirSync(dir, { withFileTypes: true })
      .filter((d) => d.isFile() && /\.(pdf|jpe?g|png)$/i.test(d.name))
      .map((d) => ({ nome: d.name, dados: fs.readFileSync(path.join(dir, d.name)) }));
    return { ok: true, dir, nome: path.basename(dir), arquivos };
  });
  canal('salvarFicha', ({ dir, nome, texto }) => {
    if (!dir || !path.isAbsolute(dir) || !fs.existsSync(dir)) return { err: 'A pasta do cliente não foi encontrada.' };
    const f = path.join(dir, nomeSeguro(nome).replace(/(\.txt)?$/i, '.txt'));
    fs.writeFileSync(f, String(texto), 'utf8');
    return { ok: true, path: f };
  });
  canal('salvarComo', async ({ dir, nome, texto }, janela) => {
    const r = await dialog.showSaveDialog(janela, { defaultPath: path.join(dir || app.getPath('documents'), nomeSeguro(nome)), filters: [{ name: 'Ficha PRONAF', extensions: ['txt'] }] });
    if (r.canceled || !r.filePath) return { ok: false };
    fs.writeFileSync(r.filePath, String(texto), 'utf8');
    return { ok: true, path: r.filePath };
  });
  canal('preencher', ({ texto }, janela) => executar('pronaf:preencher', janela, (pasta) => {
    const fila = path.join(pasta, 'fila');
    fs.mkdirSync(fila, { recursive: true });
    fs.writeFileSync(path.join(fila, 'ficha_atual.txt'), String(texto), 'utf8');
  }));
  canal('pastagem', (o, janela) => executar('pronaf:pastagem', janela));
}

// a janela principal só pode embutir a tela PRONAF, e essa tela não pode ir para outro endereço
function proteger(w) {
  const permitido = pathToFileURL(TELA).href.toLowerCase();
  w.webContents.on('will-attach-webview', (e, prefs, params) => {
    let src = '';
    try { src = new URL(params.src, pathToFileURL(TELA)).href.toLowerCase(); } catch (x) {}
    if (src !== permitido) return e.preventDefault();
    prefs.preload = path.join(__dirname, 'pronaf-preload.js');
    prefs.nodeIntegration = false;
    prefs.contextIsolation = true;
    prefs.sandbox = true;
  });
  w.webContents.on('did-attach-webview', (e, wc) => {
    wc.on('will-navigate', (ev, url) => { if (String(url).toLowerCase() !== permitido) ev.preventDefault(); });
    wc.setWindowOpenHandler(() => ({ action: 'deny' }));
  });
}

module.exports = { iniciar, proteger };
