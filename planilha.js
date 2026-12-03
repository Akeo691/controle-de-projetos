// Planilha PRONAF-A2 aberta no Excel:
//  - "planilha:ler": lê os dados do projeto (só leitura) com o planilha.vbs
//  - "planilha:pdf": gera o PROJETO.pdf com os relatórios da própria planilha (planilha-pdf.ps1) e junta num arquivo só
const path = require('path'), fs = require('fs'), os = require('os');
const { execFile } = require('child_process');
const sys32 = (x) => path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', x);

function rodar(exe, args, timeout) {
  return new Promise((ok) => execFile(exe, args, { timeout, windowsHide: true, maxBuffer: 1 << 22 }, (err, so, se) => ok({ err, so: String(so || ''), se: String(se || '') })));
}

function iniciar({ ipcMain, dialog, BrowserWindow, app }) {
  let rodando = false;
  const trava = async (e, f) => {
    if (e.sender.getType() !== 'window') return { err: 'Acesso não permitido.' };
    if (rodando) return { err: 'Já estou trabalhando com a planilha. Aguarde.' };
    rodando = true;
    const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'cp-planilha-'));
    try { return await f(tmp); } catch (x) { return { err: String((x && x.message) || x) }; }
    finally { rodando = false; try { fs.rmSync(tmp, { recursive: true, force: true }); } catch (_) {} }
  };

  ipcMain.handle('planilha:ler', (e) => trava(e, async (tmp) => {
    // o .vbs pode estar dentro do pacote do programa: copia para uma pasta comum antes de rodar
    const vbs = path.join(tmp, 'ler.vbs'), out = path.join(tmp, 'dados.json');
    fs.writeFileSync(vbs, fs.readFileSync(path.join(__dirname, 'planilha.vbs')));
    const args = ['//nologo', '//E:vbscript', vbs, out];
    if (process.env.CP_PLANILHA_TESTE) args.push(process.env.CP_PLANILHA_TESTE); // só nos testes: lê uma cópia
    const r = await rodar(sys32('cscript.exe'), args, 120000);
    if (!fs.existsSync(out)) return { err: (r.se || r.so || (r.err && r.err.message) || '').trim() || 'O leitor da planilha não respondeu.' };
    const j = JSON.parse(fs.readFileSync(out, 'utf8').replace(/^\uFEFF/, ''));
    if (j.err) return { err: j.err };
    return { ok: true, dados: j };
  }));

  ipcMain.handle('planilha:pdf', (e, o) => trava(e, async (tmp) => {
    o = o || {};
    const ps1 = path.join(tmp, 'pdf.ps1'), saida = path.join(tmp, 'rel');
    fs.mkdirSync(saida);
    // com BOM, para o PowerShell 5 ler os acentos
    fs.writeFileSync(ps1, '\uFEFF' + fs.readFileSync(path.join(__dirname, 'planilha-pdf.ps1'), 'utf8').replace(/^\uFEFF/, ''), 'utf8');
    const args = ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', ps1, '-Saida', saida];
    if (process.env.CP_PLANILHA_TESTE) args.push('-Arquivo', process.env.CP_PLANILHA_TESTE); // só nos testes: usa uma cópia
    // barra de progresso: o script grava progresso.json a cada etapa
    const fprog = path.join(saida, 'progresso.json'), t0 = Date.now();
    let ultimo = '';
    const manda = (p) => { try { if (!e.sender.isDestroyed()) e.sender.send('planilha:progresso', p); } catch (_) {} };
    manda({ feito: 0, total: 14, texto: 'Começando', seg: 0 });
    const vigia = setInterval(() => {
      let p = null;
      try { const s = fs.readFileSync(fprog, 'utf8').replace(/^﻿/, ''); if (s !== ultimo) { ultimo = s; } p = JSON.parse(ultimo); } catch (_) {}
      manda(Object.assign({ feito: 0, total: 14, texto: 'Começando' }, p || {}, { seg: Math.round((Date.now() - t0) / 1000) }));
    }, 700);
    let r;
    try { r = await rodar(sys32('WindowsPowerShell\\v1.0\\powershell.exe'), args, 10 * 60 * 1000); }
    finally { clearInterval(vigia); }
    // se travou, fecha os Excel escondidos que o script abriu (nunca o Excel do usuário)
    const fres = path.join(saida, 'resultado.json');
    if (!fs.existsSync(fres)) {
      for (const fpid of [path.join(saida, 'excel.pid'), path.join(saida, 'crono', 'excel.pid')]) {
        try { const pid = parseInt(fs.readFileSync(fpid, 'utf8'), 10); if (pid > 0) process.kill(pid); } catch (_) {}
      }
    }
    if (!fs.existsSync(fres)) return { err: 'A planilha demorou demais para gerar os relatórios. ' + (r.se || '').trim().slice(0, 300) };
    const res = JSON.parse(fs.readFileSync(fres, 'utf8').replace(/^\uFEFF/, ''));
    if (!res.ok) return { err: res.err || 'Não consegui gerar os relatórios.' };
    // junta os relatórios num PDF só, na ordem
    const { PDFDocument } = require('pdf-lib');
    const doc = await PDFDocument.create();
    for (const f of [].concat(res.arquivos || [])) {
      const src = await PDFDocument.load(fs.readFileSync(f));
      (await doc.copyPages(src, src.getPageIndices())).forEach((p) => doc.addPage(p));
    }
    const bytes = await doc.save();
    // salva: pergunta onde, começando na pasta da planilha (normalmente a do cliente)
    let destino = o.destino || '';
    if (!destino) {
      const ini = res.pastaPlanilha && fs.existsSync(res.pastaPlanilha) ? res.pastaPlanilha : app.getPath('documents');
      const w = BrowserWindow.fromWebContents(e.sender);
      // avisa que chegou a hora de salvar: troca o aviso na tela, traz o programa para a frente e mostra notificação do Windows
      try { e.sender.send('planilha:pronto', { paginas: doc.getPageCount() }); } catch (_) {}
      try { if (w) { if (w.isMinimized()) w.restore(); w.show(); w.focus(); w.flashFrame(true); } } catch (_) {}
      try {
        const { Notification } = require('electron');
        if (Notification.isSupported()) new Notification({ title: 'PROJETO.pdf pronto', body: 'Escolha a pasta do cliente na janela "Salvar" do Controle de Projetos.' }).show();
      } catch (_) {}
      const d = await dialog.showSaveDialog(w, { title: 'Salvar o PROJETO.pdf na pasta do cliente', defaultPath: path.join(ini, 'PROJETO.pdf'), filters: [{ name: 'PDF', extensions: ['pdf'] }] });
      try { if (w) w.flashFrame(false); } catch (_) {}
      if (d.canceled || !d.filePath) return { ok: false, cancelado: true };
      destino = d.filePath;
    }
    fs.writeFileSync(destino, Buffer.from(bytes));
    // AVALIAÇÃO DE BENS.pdf: só as páginas 1 e 2 (o relatório da planilha tem dezenas de páginas em branco), na mesma pasta
    let aval = null;
    const avisos = [].concat(res.avisos || []);
    const fa = [].concat(res.avaliacao || []);
    if (fa.length) {
      try {
        // página 1 (avaliação) + página 2 (declaração e assinaturas no topo); nunca mais que 2 páginas
        const av = await PDFDocument.create();
        for (const f of fa) {
          if (av.getPageCount() >= 2) break;
          const src = await PDFDocument.load(fs.readFileSync(f));
          const idx = src.getPageIndices().slice(0, 2 - av.getPageCount());
          (await av.copyPages(src, idx)).forEach((p) => av.addPage(p));
        }
        aval = path.join(path.dirname(destino), 'AVALIAÇÃO DE BENS.pdf');
        fs.writeFileSync(aval, Buffer.from(await av.save()));
      } catch (x) { aval = null; avisos.push('Não consegui salvar a AVALIAÇÃO DE BENS.pdf: ' + ((x && x.message) || x)); }
    } else avisos.push('A planilha não gerou o relatório da Avaliação de Bens.');
    // projeto exportado (Menu > Exportar da planilha, arquivo .PRONAF_A2): também na mesma pasta
    let exportado = null;
    if (res.exportado && fs.existsSync(res.exportado)) {
      try { exportado = path.join(path.dirname(destino), path.basename(res.exportado)); fs.copyFileSync(res.exportado, exportado); }
      catch (x) { exportado = null; avisos.push('Não consegui salvar o projeto exportado (.PRONAF_A2): ' + ((x && x.message) || x)); }
    }
    return { ok: true, path: destino, paginas: doc.getPageCount(), aval, exportado, relatorios: res.relatorios || [], avisos };
  }));
}

module.exports = { iniciar };
