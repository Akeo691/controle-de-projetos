const { app, BrowserWindow, ipcMain, safeStorage, dialog } = require('electron');
const path = require('path'), fs = require('fs');
const { askClaude, askGroq, GROQ, registraUso, lerUso, pingGroq } = require('./ai');
const pronaf = require('./pronaf');
const planilha = require('./planilha');
app.commandLine.appendSwitch('lang', 'pt-BR');  // datas dos campos de data em dia/mês/ano, mesmo num Windows em inglês
let win = null;
const pasta = () => path.join(app.getPath('documents'), 'ControleProjetos');
const keyFile = (pv) => path.join(app.getPath('userData'), pv === 'groq' ? 'ai-key-groq.bin' : 'ai-key.bin');
function criar() {
  const w = new BrowserWindow({ width: 1400, height: 900, title: 'Controle de Projetos', autoHideMenuBar: true, icon: require('path').join(__dirname,'app','icon.png'),
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, webviewTag: true } });
  win = w;
  pronaf.proteger(w);
  w.loadFile(path.join(__dirname, 'app', 'index.html'));
  w.on('app-command', (e, cmd) => { if (cmd === 'browser-backward') w.webContents.send('nav', -1); else if (cmd === 'browser-forward') w.webContents.send('nav', 1); });
}
if (process.platform === 'win32') app.setAppUserModelId('br.projetos.controle');  // necessário para as notificações do Windows
app.whenReady().then(() => { criar(); iniciarUpdate(); });
// Agenda de prazos: o index.html calcula os prazos e manda a lista; aqui sai o aviso do Windows (toast).
// Clicar no aviso (ou no botão "Abrir cliente") traz o programa para a frente e abre o cliente (ou a agenda).
const avisosVivos = [];  // guarda os avisos: se o Windows os "esquecer", o clique se perde
const xmlEsc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (m) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' }[m]));
function abrirNoApp(id, agenda) {
  if (!win || win.isDestroyed()) return;
  if (win.isMinimized()) win.restore(); win.show(); win.focus();
  try { win.webContents.send('agenda:abrir', agenda ? { agenda: true } : { id }); } catch (e) {}
}
function avisoPrazo(o) {
  const { Notification } = require('electron'); if (!Notification.isSupported()) return;
  const id = typeof o.id === 'string' && /^[\w-]{1,64}$/.test(o.id) ? o.id : null, agenda = !id;
  const titulo = String(o.titulo || 'Prazo').slice(0, 120), corpo = String(o.corpo || '').slice(0, 400);
  const icon = path.join(__dirname, 'app', 'icon.png');
  const abre = () => abrirNoApp(id, agenda);
  const guarda = (n) => { avisosVivos.push(n); if (avisosVivos.length > 30) avisosVivos.shift(); n.on('click', abre); n.show(); };
  const simples = () => guarda(new Notification({ title: titulo, body: corpo + (id ? '\nClique para abrir o cliente.' : ''), icon }));
  if (process.platform !== 'win32') return simples();
  // Windows: toast com o botão "Abrir cliente" (toastXml). Se o Windows recusar o XML, cai para o aviso simples.
  const linhas = corpo.split('\n').slice(0, 4).map((l) => '<text>' + xmlEsc(l) + '</text>').join('');
  const xml = '<toast activationType="foreground" launch="abrir"><visual><binding template="ToastGeneric"><text>' + xmlEsc(titulo) + '</text>' + linhas + '</binding></visual>' +
    '<actions><action content="' + (id ? 'Abrir cliente' : 'Abrir agenda') + '" arguments="abrir" activationType="foreground"/></actions></toast>';
  try {
    const n = new Notification({ toastXml: xml });
    n.on('failed', () => { try { simples(); } catch (e) {} });
    guarda(n);
  } catch (e) { simples(); }
}
ipcMain.handle('agenda:avisos', (e, lista) => {
  if (!Array.isArray(lista)) return 0;
  let n = 0; for (const o of lista.slice(0, 6)) { if (!o || typeof o !== 'object') continue; try { avisoPrazo(o); n++; } catch (x) {} }
  return n;
});
// atualização automática (GitHub Releases): avisa dentro do programa quando há versão nova
let updater = null;
function avisar(o) { try { if (win && !win.isDestroyed()) win.webContents.send('update', o); } catch (e) {} }
// Quando acha versão nova: notificação do Windows + pergunta "Baixar agora / Depois" (uma vez por versão nesta sessão).
// Baixada: pergunta "Instalar agora / Depois"; com "Depois" ela instala sozinha ao fechar o programa.
let upd = { v: null, perguntou: {}, baixando: false, pronta: null };
function notificar(titulo, corpo) {
  try { const { Notification } = require('electron'); if (!Notification.isSupported()) return;
    const n = new Notification({ title: titulo, body: corpo, icon: path.join(__dirname, 'app', 'icon.png') });
    n.on('click', () => { if (win && !win.isDestroyed()) { if (win.isMinimized()) win.restore(); win.show(); win.focus(); } });
    n.show(); } catch (e) {}
}
function baixarUpdate() { if (!updater || upd.baixando || upd.pronta) return; upd.baixando = true; avisar({ st: 'baixando', v: upd.v, p: 0 });
  updater.downloadUpdate().catch(() => { upd.baixando = false; avisar({ st: 'erro', v: upd.v }); }); }
function instalarUpdate() { if (updater && upd.pronta) { setImmediate(() => updater.quitAndInstall(true, true)); } }
// a pergunta é uma janela do próprio programa (mesmo tema), desenhada pelo index.html (updAsk)
function perguntar(tipo, v) {
  if (!win || win.isDestroyed()) return;
  avisar({ st: tipo, v, pergunta: true, atual: app.getVersion() });
  if (win.isMinimized()) win.flashFrame(true);
}
function iniciarUpdate() {
  if (!app.isPackaged) return;
  try {
    updater = require('electron-updater').autoUpdater;
    updater.autoDownload = false;
    updater.autoInstallOnAppQuit = true;
    updater.on('update-available', (i) => {
      upd.v = i.version; avisar({ st: upd.pronta ? 'pronta' : upd.baixando ? 'baixando' : 'nova', v: i.version });
      if (upd.pronta || upd.baixando || upd.perguntou[i.version]) return;
      upd.perguntou[i.version] = true;
      notificar('Atualização disponível', 'Versão ' + i.version + ' do Controle de Projetos. Clique para abrir o programa.');
      perguntar('nova', i.version);
    });
    updater.on('download-progress', (p) => avisar({ st: 'baixando', v: upd.v, p: Math.round(p.percent || 0) }));
    updater.on('update-downloaded', (i) => {
      upd.baixando = false; upd.pronta = i.version; avisar({ st: 'pronta', v: i.version });
      notificar('Atualização pronta', 'Versão ' + i.version + ' baixada. Instale agora ou ela entra quando você fechar o programa.');
      perguntar('pronta', i.version);
    });
    updater.on('error', () => { if (upd.baixando) { upd.baixando = false; avisar({ st: 'erro', v: upd.v }); } });
    setTimeout(() => updater.checkForUpdates().catch(() => {}), 5000);
    setInterval(() => updater.checkForUpdates().catch(() => {}), 2 * 60 * 60 * 1000);
  } catch (e) {}
}
ipcMain.handle('update:download', () => { baixarUpdate(); return true; });
ipcMain.handle('update:install', () => { if (upd.pronta) instalarUpdate(); else baixarUpdate(); return true; });
ipcMain.handle('update:version', () => app.getVersion());
ipcMain.handle('app:pastaBackup', async () => { try { fs.mkdirSync(pasta(), { recursive: true }); const e = await require('electron').shell.openPath(pasta()); return e ? { err: e } : { ok: true }; } catch (e) { return { err: e.message }; } });
// abre no navegador só os sites das chaves de IA (lista fixa, nada vindo da página)
const SITES = { groq: 'https://console.groq.com/keys', claude: 'https://platform.claude.com/' };
ipcMain.handle('app:abrirSite', async (e, k) => { const u = Object.prototype.hasOwnProperty.call(SITES, k) ? SITES[k] : null; if (!u) return false; await require('electron').shell.openExternal(u); return true; });
ipcMain.handle('update:check', async () => { if (!updater) return { st: 'dev' }; try { const r = await updater.checkForUpdates(); return { st: r && r.updateInfo && r.updateInfo.version !== app.getVersion() ? 'nova' : 'atual', v: r && r.updateInfo && r.updateInfo.version }; } catch (e) { return { st: 'erro' }; } });
app.on('window-all-closed', () => app.quit());
// backup automático em Documentos\ControleProjetos (pode ser sincronizado com o Google Drive)
ipcMain.handle('backup', (e, json) => { fs.mkdirSync(pasta(), { recursive: true }); fs.writeFileSync(path.join(pasta(), 'backup-automatico.json'), json); return true; });
ipcMain.handle('restore', () => { try { return fs.readFileSync(path.join(pasta(), 'backup-automatico.json'), 'utf8'); } catch (e) { return null; } });
// chave da IA: guardada só neste computador, criptografada pelo Windows
function readKey(pv) {
  try {
    const b = fs.readFileSync(keyFile(pv));
    if (b.slice(0, 5).toString() === 'PLAIN') return b.slice(5).toString('utf8');
    return safeStorage.decryptString(b);
  } catch (e) { return null; }
}
ipcMain.handle('ai:status', (e, pv) => !!readKey(pv));
ipcMain.handle('ai:getKey', (e, pv) => readKey(pv) || '');
function writeKey(k, pv) {
  k = String(k || '').trim();
  try {
    if (!k) { try { fs.unlinkSync(keyFile(pv)); } catch (x) {} return true; }
    fs.mkdirSync(path.dirname(keyFile(pv)), { recursive: true });
    if (safeStorage.isEncryptionAvailable()) fs.writeFileSync(keyFile(pv), safeStorage.encryptString(k));
    else fs.writeFileSync(keyFile(pv), Buffer.concat([Buffer.from('PLAIN'), Buffer.from(k)]));
    return true;
  } catch (x) { return false; }
}
ipcMain.handle('ai:setKey', (e, k, pv) => writeKey(k, pv));
// dados do projetista (elaborador): pedidos na instalação (tela do instalador) ou em ⚙ Configurações → 👤 Projetista.
// Ficam só neste computador (userData\projetista.json); nunca vão no instalador.
const projArq = () => path.join(app.getPath('userData'), 'projetista.json');
function lerProj() {
  let p = {};
  try { p = JSON.parse(fs.readFileSync(projArq(), 'utf8')) || {}; } catch (e) {}
  // o instalador grava projetista-instalador.txt (UTF-16: linha 1 = nome, linha 2 = CPF): passa para o projetista.json
  const ins = path.join(app.getPath('userData'), 'projetista-instalador.txt');
  try {
    if (fs.existsSync(ins)) {
      const l = fs.readFileSync(ins).toString('utf16le').replace(/^\uFEFF/, '').split(/\r?\n/).map((s) => s.trim());
      if (l[0] && !p.nome) { p.nome = l[0].slice(0, 120); p.cpf = (l[1] || '').slice(0, 20); fs.writeFileSync(projArq(), JSON.stringify(p)); }
      fs.unlinkSync(ins);
    }
  } catch (e) {}
  return p;
}
ipcMain.handle('proj:get', () => lerProj());
ipcMain.handle('proj:set', (e, p) => {
  const o = {}; for (const k of ['nome', 'cpf', 'end', 'registro', 'email']) o[k] = String((p && p[k]) || '').trim().slice(0, 200);
  fs.mkdirSync(app.getPath('userData'), { recursive: true }); fs.writeFileSync(projArq(), JSON.stringify(o)); return o;
});
// aba Planilha BNB (PRONAF)
pronaf.iniciar({ app, ipcMain, dialog, BrowserWindow, readKey, writeKey, lerProj });
// "Ler da Planilha BNB": dados do projeto direto da planilha aberta no Excel
planilha.iniciar({ ipcMain, dialog, BrowserWindow, app });
ipcMain.handle('ai:ask', (e, o) => {
  o = o || {};
  if (String(o.model || '').startsWith('groq:')) return askGroq(readKey('groq'), { ...o, model: o.model.slice(5) }, undefined, (u) => registraUso(app.getPath('userData'), u));
  return askClaude(readKey(), o);
});
// barra de uso da chave do Groq (aba ⚙ Configurações → 🔑 Chave da IA)
ipcMain.handle('ai:uso', () => lerUso(app.getPath('userData')));
ipcMain.handle('ai:usoAtualiza', async (e, txt) => {
  const k = readKey('groq'); if (!k) return { err: 'Nenhuma chave do Groq salva.' };
  const dir = app.getPath('userData'), d = lerUso(dir);
  const vis = Object.keys(d).filter((m) => d[m].tipo === 'leitura').sort((a, b) => (d[b].quando || 0) - (d[a].quando || 0))[0] || 'meta-llama/llama-4-scout-17b-16e-instruct';
  const texto = GROQ.includes(String(txt || '')) ? String(txt) : GROQ[0];
  await pingGroq(k, texto, 'texto', dir); await pingGroq(k, vis, 'leitura', dir);
  return lerUso(dir);
});

// ---- PDF das declarações e do contrato ----
async function htmlToPdf(html) {
  const os = require('os');
  const f = path.join(os.tmpdir(), 'cp-' + Date.now() + '-' + Math.random().toString(36).slice(2) + '.html');
  fs.writeFileSync(f, html, 'utf8');
  const w = new BrowserWindow({ show: false, webPreferences: { sandbox: true } });
  try {
    await w.loadFile(f);
    return await w.webContents.printToPDF({ pageSize: 'A4', printBackground: true, preferCSSPageSize: true });
  } finally { w.destroy(); try { fs.unlinkSync(f); } catch (e) {} }
}
ipcMain.handle('pdf:save', async (e, o) => {
  try {
    const win = BrowserWindow.fromWebContents(e.sender);
    const r = await dialog.showSaveDialog(win, { defaultPath: path.join(app.getPath('documents'), o.name), filters: [{ name: 'PDF', extensions: ['pdf'] }] });
    if (r.canceled || !r.filePath) return { ok: false };
    fs.writeFileSync(r.filePath, await htmlToPdf(o.html));
    return { ok: true, path: r.filePath };
  } catch (err) { return { err: String(err && err.message || err) }; }
});
ipcMain.handle('pdf:saveAll', async (e, o) => {
  try {
    const win = BrowserWindow.fromWebContents(e.sender);
    const r = await dialog.showOpenDialog(win, { title: 'Escolha a pasta para salvar os PDFs', defaultPath: app.getPath('documents'), properties: ['openDirectory', 'createDirectory'] });
    if (r.canceled || !r.filePaths[0]) return { ok: false };
    for (const d of o.docs) fs.writeFileSync(path.join(r.filePaths[0], d.name), await htmlToPdf(d.html));
    return { ok: true, n: o.docs.length, dir: r.filePaths[0] };
  } catch (err) { return { err: String(err && err.message || err) }; }
});
