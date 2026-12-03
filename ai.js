// Chamada à API do Claude (roda no processo principal do Electron, sem CORS)
const MODELS = ['claude-sonnet-5-5', 'claude-haiku-5-5', 'claude-opus-5-5'];
async function askClaude(key, { system, user, model, images, maxTokens }, base) {
  if (!key) return { error: 'Chave da IA não configurada. Abra ⚙ Configurações → 🔑 Chave da IA e cole a chave.' };
  try {
    const r = await fetch((base || 'https://api.anthropic.com') + '/v1/messages', {
      method: 'POST',
      headers: { 'content-type': 'application/json', 'x-api-key': key, 'anthropic-version': '2023-06-01' },
      body: JSON.stringify({
        model: MODELS.includes(model) ? model : MODELS[0],
        max_tokens: Math.min(Number(maxTokens) || 2500, 8000),
        system: String(system || ''),
        messages: [{ role: 'user', content: (Array.isArray(images) && images.length) ? [...images.map(b => ({ type: 'image', source: { type: 'base64', media_type: 'image/jpeg', data: String(b) } })), { type: 'text', text: String(user || '') }] : String(user || '') }]
      })
    });
    const j = await r.json().catch(() => ({}));
    if (!r.ok) {
      const m = (j.error && j.error.message) || '';
      if (r.status === 401) return { error: 'Chave inválida. Confira em ⚙ Configurações → 🔑 Chave da IA.' };
      if (r.status === 429) return { error: 'Limite de uso atingido. Aguarde um pouco e tente de novo.' };
      if (/credit balance/i.test(m)) return { error: 'Sem créditos na conta da API. Adicione créditos em platform.claude.com.' };
      return { error: m || 'Erro ' + r.status };
    }
    const t = (j.content || []).filter(b => b.type === 'text').map(b => b.text).join('').trim();
    return t ? { text: t } : { error: 'A IA não devolveu texto. Tente de novo.' };
  } catch (e) {
    return { error: 'Sem conexão com a internet ou servidor indisponível.' };
  }
}
// Groq (gratuito, API compatível com OpenAI) — só texto
const GROQ = ['llama-3.3-70b-versatile', 'openai/gpt-oss-120b', 'llama-3.1-8b-instant'];
async function askGroq(key, { system, user, model, maxTokens }, base, uso) {
  if (!key) return { error: 'Chave do Groq não configurada. Abra ⚙ Configurações → 🔑 Chave da IA e cole a chave.' };
  try {
    const mdl = GROQ.includes(model) ? model : GROQ[0];
    const r = await fetch((base || 'https://api.groq.com') + '/openai/v1/chat/completions', {
      method: 'POST',
      headers: { 'content-type': 'application/json', authorization: 'Bearer ' + key },
      body: JSON.stringify({
        model: mdl,
        max_tokens: Math.min(Number(maxTokens) || 2500, 6000),
        temperature: 0.3,
        messages: [{ role: 'system', content: String(system || '') }, { role: 'user', content: String(user || '') }]
      })
    });
    const j = await r.json().catch(() => ({}));
    if (uso) uso({ modelo: mdl, tipo: 'texto', h: r.headers, tok: j.usage && j.usage.total_tokens, status: r.status, msg: j.error && j.error.message });
    if (!r.ok) {
      const m = (j.error && j.error.message) || '';
      if (r.status === 401) return { error: 'Chave do Groq inválida. Confira em ⚙ Configurações → 🔑 Chave da IA.' };
      if (r.status === 429) return { error: 'Limite gratuito do Groq atingido (por minuto ou por dia). Aguarde um pouco e tente de novo.' };
      return { error: m || 'Erro ' + r.status };
    }
    const t = ((j.choices && j.choices[0] && j.choices[0].message && j.choices[0].message.content) || '').trim();
    return t ? { text: t } : { error: 'A IA não devolveu texto. Tente de novo.' };
  } catch (e) {
    return { error: 'Sem conexão com a internet ou servidor indisponível.' };
  }
}
// ---- uso da chave do Groq ----
// Em cada resposta o Groq diz quanto ainda sobra (cabeçalhos x-ratelimit-*): pedidos por DIA e tokens por MINUTO.
// O limite de tokens por DIA só aparece na mensagem de erro 429 ("tokens per day (TPD): Limit X, Used Y ... try again in 6m12s").
// Guardado em userData\groq-uso.json, só neste computador; nunca guarda a chave.
const fsU = require('fs'), pathU = require('path');
function segundos(t) {
  let s = 0, ok = false, m; const re = /([\d.]+)\s*(ms|h|m|s)/g; t = String(t || '');
  while ((m = re.exec(t))) { ok = true; const v = parseFloat(m[1]); s += m[2] === 'h' ? v * 3600 : m[2] === 'm' ? v * 60 : m[2] === 'ms' ? v / 1000 : v; }
  if (!ok && /^\s*[\d.]+\s*$/.test(t)) return parseFloat(t);
  return ok ? s : null;
}
const usoArq = (dir) => pathU.join(dir, 'groq-uso.json');
function lerUso(dir) { try { const d = JSON.parse(fsU.readFileSync(usoArq(dir), 'utf8')); return d && typeof d === 'object' ? d : {}; } catch (e) { return {}; } }
function registraUso(dir, { modelo, tipo, h, tok, status, msg } = {}) {
  try {
    modelo = String(modelo || '').slice(0, 100); if (!modelo) return;
    const g = (n) => { if (!h) return null; const v = typeof h.get === 'function' ? h.get(n) : h[n]; return v == null || v === '' ? null : String(v); };
    const num = (n) => { const v = g(n); return v == null || isNaN(Number(v)) ? null : Number(v); };
    const d = lerUso(dir), a = d[modelo] || {}, agora = Date.now(), dia = new Date().toLocaleDateString('sv');
    if (tipo === 'texto' || tipo === 'leitura') a.tipo = tipo;
    if (a.dia !== dia) { a.dia = dia; a.ped = 0; a.tok = 0; }
    if (status !== 429) { a.ped = (a.ped || 0) + 1; a.tok = (a.tok || 0) + (Number(tok) || 0); }
    if (num('x-ratelimit-limit-requests') != null) {
      a.lr = num('x-ratelimit-limit-requests'); a.rr = num('x-ratelimit-remaining-requests'); a.resetR = segundos(g('x-ratelimit-reset-requests'));
      a.lt = num('x-ratelimit-limit-tokens'); a.rt = num('x-ratelimit-remaining-tokens'); a.resetT = segundos(g('x-ratelimit-reset-tokens'));
      a.quando = agora;
    }
    if (status === 429) {
      a.erro = agora; const s = String(msg || '');
      const tpd = s.match(/per day \(TPD\): Limit (\d+), Used (\d+)/i); if (tpd) { a.tpdL = +tpd[1]; a.tpdU = +tpd[2]; a.tpdQ = agora; }
      const em = s.match(/try again in ([\dhms.]+)/i); a.espera = em ? segundos(em[1]) : segundos(g('retry-after'));
      a.porDia = /per day/i.test(s) || (a.espera || 0) > 120;
    } else if (status && status < 400) { a.erro = 0; }
    d[modelo] = a; fsU.mkdirSync(dir, { recursive: true }); fsU.writeFileSync(usoArq(dir), JSON.stringify(d));
  } catch (e) {}
}
// pedido mínimo (1 token) só para o Groq devolver quanto sobra
async function pingGroq(key, modelo, tipo, dir) {
  try {
    const r = await fetch('https://api.groq.com/openai/v1/chat/completions', { method: 'POST', headers: { 'content-type': 'application/json', authorization: 'Bearer ' + key },
      body: JSON.stringify({ model: modelo, max_tokens: 1, temperature: 0, messages: [{ role: 'user', content: 'OK' }] }) });
    const j = await r.json().catch(() => ({}));
    registraUso(dir, { modelo, tipo, h: r.headers, tok: j.usage && j.usage.total_tokens, status: r.status, msg: j.error && j.error.message });
    return r.status;
  } catch (e) { return 0; }
}
module.exports = { askClaude, askGroq, MODELS, GROQ, registraUso, lerUso, pingGroq };
