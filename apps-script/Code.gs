/**
 * Gerência de Planejamento – API do painel (SEMED Manaus)
 * Cole este arquivo em Extensões > Apps Script da planilha
 * "Gerência de Planejamento – Base do Painel" e implante como App da Web:
 *   Executar como: Eu | Quem pode acessar: Qualquer pessoa
 * A planilha só é lida/gravada por este script; a página nunca vê a planilha.
 */
const NIVEIS = { visualizador: 1, contribuidor: 2, gestor: 3, admin: 4 };
const FIN_MIN = 3;            // gestor e admin veem valores e a aba Custo Eng.
const TOKEN_HORAS = 8;
const MAP = [['id','id'],['setor','setor'],['origem','origem'],['tipo','tipo'],['contrato','ct'],['empresa','emp'],['objeto','obj'],['siged','siged'],['link','link'],['responsavel','resp'],['valor','val'],['departamento','dep'],['situacao','sit'],['estado','est'],['abertura','ab'],['chegada','cheg'],['periodo','per'],['pagamento','pd'],['acc','acc'],['gestao','gest'],['prazo','prazo'],['externa','ext'],['orgao','orgao'],['obs','obs'],['siged_data','sg.d'],['siged_motivo','sg.mot'],['siged_area','sg.area'],['siged_link_corrigido','sg.linkCorrigido'],['plan_departamento','plan.dep'],['plan_situacao','plan.sit'],['plan_abertura','plan.ab'],['incluido_por','por'],['incluido_em','em'],['atualizado_por','atu_por'],['atualizado_em','atu_em'],['fora_custo','fora']];
const EDITAVEIS = ['fora','tipo','ct','emp','obj','siged','link','resp','val','dep','sit','ab','prazo','ext','orgao','obs','per'];

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function aba_(n) { return ss_().getSheetByName(n); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function hash_(salt, senha) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + senha, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function iso_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'America/Manaus', 'yyyy-MM-dd');
  return v;
}
function agora_() { return Utilities.formatDate(new Date(), 'America/Manaus', "yyyy-MM-dd'T'HH:mm"); }

function doGet() { return out_({ ok: true, api: 'Gerência de Planejamento', versao: 1 }); }

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (x) { return out_({ erro: 'Requisição inválida.' }); }
  try {
    if (req.acao === 'login') return out_(login_(req));
    const u = sessao_(req.token);
    if (!u) return out_({ erro: 'Sessão expirada. Entre novamente.', sessao: false });
    switch (req.acao) {
      case 'dados': return out_(dados_(u));
      case 'trocarSenha': return out_(trocarSenha_(u, req));
      case 'salvar': return out_(exige_(u, 2) || salvar_(u, req.proc || {}, req.id));
      case 'excluir': return out_(exige_(u, 2) || excluir_(u, req.id));
      case 'historico': return out_(historico_(u, req.id));
      case 'usuarios': return out_(exige_(u, 4) || usuarios_());
      case 'salvarUsuario': return out_(exige_(u, 4) || salvarUsuario_(u, req.usuario || {}));
      case 'siged': return out_(exige_(u, 2) || siged_(u, req.itens || []));
      case 'ia': return out_(ia_(u, req.prompt));
      case 'sair': CacheService.getScriptCache().remove('tk_' + req.token); return out_({ ok: true });
      default: return out_({ erro: 'Ação desconhecida.' });
    }
  } catch (x) {
    return out_({ erro: 'Erro no servidor: ' + (x && x.message || x) });
  }
}

function garanteColuna_(sh, nome) {
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  if (h.indexOf(nome) < 0) { if (sh.getMaxColumns() <= h.length) sh.insertColumnAfter(h.length); sh.getRange(1, h.length + 1).setValue(nome); }
}
function exige_(u, n) { return u.n >= n ? null : { erro: 'Seu nível de acesso não permite esta ação.' }; }

/* ---------- usuários e sessão ---------- */
function linhasUsuarios_() {
  const sh = aba_('Usuarios'), v = sh.getDataRange().getValues(), h = v[0];
  return v.slice(1).map((r, i) => { const o = { _row: i + 2 }; h.forEach((c, j) => o[c] = r[j]); return o; })
    .filter(o => o.email);
}
function publico_(o) {
  const nivel = String(o.nivel || 'visualizador').toLowerCase();
  const set = String(o.setores || 'gp').split(',').map(s => s.trim()).filter(Boolean);
  const abas = String(o.abas || '').split(',').map(s => s.trim()).filter(Boolean);
  return { email: String(o.email).toLowerCase(), nome: o.nome || o.email, nivel, n: NIVEIS[nivel] || 1, setores: set, abas, trocar: o.trocar_senha === 'SIM' };
}
function login_(req) {
  const email = String(req.email || '').trim().toLowerCase(), senha = String(req.senha || '');
  const c = CacheService.getScriptCache(), kt = 'tent_' + email, t = +(c.get(kt) || 0);
  if (t >= 6) return { erro: 'Muitas tentativas. Aguarde 10 minutos.' };
  const us = linhasUsuarios_();
  let o = us.find(x => String(x.email).toLowerCase() === email);
  if (!o && email.indexOf('@') < 0) { const m = us.filter(x => String(x.email).toLowerCase().split('@')[0] === email); if (m.length === 1) o = m[0]; }
  if (!o || o.ativo !== 'SIM' || hash_(o.salt, senha) !== o.senha_hash) {
    c.put(kt, String(t + 1), 600);
    return { erro: 'E-mail ou senha incorretos.' };
  }
  c.remove(kt);
  const token = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
  const u = publico_(o);
  c.put('tk_' + token, JSON.stringify({ email: u.email }), TOKEN_HORAS * 3600);
  log_(u, 'entrou', '', '');
  return { token, usuario: u };
}
function sessao_(token) {
  if (!token) return null;
  const s = CacheService.getScriptCache().get('tk_' + token);
  if (!s) return null;
  const email = JSON.parse(s).email;
  const o = linhasUsuarios_().find(x => String(x.email).toLowerCase() === email);
  if (!o || o.ativo !== 'SIM') return null;
  return publico_(o);
}
function trocarSenha_(u, req) {
  const nova = String(req.nova || '');
  if (nova.length < 8) return { erro: 'A nova senha precisa ter ao menos 8 caracteres.' };
  const o = linhasUsuarios_().find(x => String(x.email).toLowerCase() === u.email);
  if (hash_(o.salt, String(req.atual || '')) !== o.senha_hash) return { erro: 'Senha atual incorreta.' };
  const sh = aba_('Usuarios'), h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const salt = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  sh.getRange(o._row, h.indexOf('salt') + 1).setValue(salt);
  sh.getRange(o._row, h.indexOf('senha_hash') + 1).setValue(hash_(salt, nova));
  sh.getRange(o._row, h.indexOf('trocar_senha') + 1).setValue('');
  log_(u, 'trocou a senha', '', '');
  return { ok: true };
}
function usuarios_() {
  return { usuarios: linhasUsuarios_().map(o => ({ ...publico_(o), ativo: o.ativo === 'SIM' })) };
}
function salvarUsuario_(u, d) {
  const email = String(d.email || '').trim().toLowerCase();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { erro: 'E-mail inválido.' };
  if (!NIVEIS[d.nivel]) return { erro: 'Nível inválido.' };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = aba_('Usuarios'); garanteColuna_(sh, 'abas');
    const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const o = linhasUsuarios_().find(x => String(x.email).toLowerCase() === email);
    let senhaTemp = '';
    const row = o ? o._row : sh.getLastRow() + 1;
    const cur = o || { email, salt: '', senha_hash: '', trocar_senha: 'SIM' };
    const novo = { email, nome: d.nome || cur.nome || email, nivel: d.nivel, setores: (d.setores || ['gp']).join(','), abas: (d.abas || []).join(','), ativo: d.ativo === false ? '' : 'SIM', salt: cur.salt, senha_hash: cur.senha_hash, trocar_senha: cur.trocar_senha };
    if (!o || d.redefinir) {
      senhaTemp = 'GP-' + Utilities.getUuid().slice(0, 6).toUpperCase();
      novo.salt = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
      novo.senha_hash = hash_(novo.salt, senhaTemp);
      novo.trocar_senha = 'SIM';
    }
    if (o && email === u.email && (novo.nivel !== 'admin' || novo.ativo !== 'SIM')) return { erro: 'Você não pode tirar o seu próprio acesso de administrador.' };
    sh.getRange(row, 1, 1, h.length).setValues([h.map(c => novo[c] !== undefined ? novo[c] : '')]);
    log_(u, o ? 'alterou usuário' : 'criou usuário', '', email + ' (' + d.nivel + ')');
    return { ok: true, senhaTemp };
  } finally { lock.releaseLock(); }
}

/* ---------- dados ---------- */
function setVal_(o, k, v) {
  if (k.indexOf('.') > 0) { const [a, b] = k.split('.'); if (v !== '' && v !== null) (o[a] = o[a] || {})[b] = v; }
  else if (v !== '' && v !== null) o[k] = v;
}
function lerProcessos_() {
  const sh = aba_('Processos'), v = sh.getDataRange().getValues(), h = v[0];
  const idx = MAP.map(([c]) => h.indexOf(c));
  return v.slice(1).filter(r => r[idx[0]] !== '').map((r, i) => {
    const o = { _row: i + 2 };
    MAP.forEach(([c, k], j) => { if (idx[j] < 0) return; let x = iso_(r[idx[j]]); if (k === 'ext' || k === 'fora') x = x === 'SIM' || x === true; if (k === 'linkCorrigido' || k === 'sg.linkCorrigido') x = x === true || x === 'TRUE' || x === 'SIM' ? true : ''; setVal_(o, k, x); });
    o.id = String(o.id); return o;
  });
}
function config_() {
  const v = aba_('Config').getDataRange().getValues(), c = {};
  v.slice(1).forEach(r => c[r[0]] = r[1]); return c;
}
function dados_(u) {
  const fin = u.n >= FIN_MIN, cfg = config_();
  const ps = lerProcessos_().filter(p => u.n >= 4 || u.setores.indexOf(p.setor || 'gp') >= 0).map(p => {
    delete p._row; if (!fin) delete p.val; return p;
  });
  const contratos = {};
  aba_('Contratos').getDataRange().getValues().slice(1).forEach(r => { if (r[0]) try { contratos[r[0]] = JSON.parse(r[1]); } catch (x) { } });
  const areas = {};
  aba_('Areas').getDataRange().getValues().slice(1).forEach(r => { if (r[0]) areas[r[0]] = r[1]; });
  let sync = null; try { sync = cfg.sync_json ? JSON.parse(cfg.sync_json) : null; } catch (x) { }
  return { gerado: iso_(cfg.gerado) || '', sync, contratos, areas, processos: ps, fin, ia: !!cfg.anthropic_api_key, usuario: u, setores: u.n >= 4 ? ['gp', 'gvt', 'aj'] : u.setores };
}
function salvar_(u, d, id) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = aba_('Processos'); garanteColuna_(sh, 'fora_custo');
    const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const ps = lerProcessos_();
    let p = id ? ps.find(x => x.id === String(id)) : null;
    if (id && !p) return { erro: 'Processo não encontrado (pode ter sido excluído).' };
    if (p && u.n < 4 && u.setores.indexOf(p.setor || 'gp') < 0) return { erro: 'Processo de outro setor.' };
    if (!p && d.siged && ps.some(x => x.siged === d.siged)) return { erro: 'Esse nº SIGED já existe: use Editar na lista de processos.' };
    const antes = p ? JSON.parse(JSON.stringify(p)) : {};
    if (!p) {
      const setor = d.setor && (u.n >= 4 || u.setores.indexOf(d.setor) >= 0) ? d.setor : (u.setores[0] || 'gp');
      const maxId = ps.reduce((m, x) => Math.max(m, +x.id || 0), 0);
      p = { id: String(maxId + 1), setor, origem: 'novo', cheg: Utilities.formatDate(new Date(), 'America/Manaus', 'yyyy-MM-dd'), por: u.nome, em: agora_(), _row: sh.getLastRow() + 1 };
    }
    EDITAVEIS.forEach(k => {
      if (!(k in d)) return;
      if (k === 'val' && u.n < FIN_MIN) return;      // sem permissão de valores: mantém o que existe
      if (k === 'fora' && u.n < FIN_MIN) return;
      let v = d[k]; if (k === 'ext' || k === 'fora') v = !!v; if (k === 'val') v = +v || 0; if (typeof v === 'string') v = v.trim();
      p[k] = v;
    });
    p.atu_por = u.nome; p.atu_em = agora_();
    const row = MAP.map(([c, k]) => {
      let v = k.indexOf('.') > 0 ? ((p[k.split('.')[0]] || {})[k.split('.')[1]]) : p[k];
      if (k === 'ext' || k === 'fora') v = v ? 'SIM' : ''; if (v === undefined || v === null) v = ''; return v;
    });
    const linha = h.map(c => { const j = MAP.findIndex(m => m[0] === c); return j < 0 ? '' : row[j]; });
    const rg = sh.getRange(p._row, 1, 1, h.length);
    rg.setNumberFormat('@'); const jv = h.indexOf('valor'); if (jv >= 0) sh.getRange(p._row, jv + 1).setNumberFormat('#,##0.00');
    rg.setValues([linha]);
    const n_ = x => (x === false || x === undefined || x === null) ? '' : String(x);
    const mud = EDITAVEIS.filter(k => n_(antes[k]) !== n_(p[k]) && !(k === 'val' && u.n < FIN_MIN))
      .map(k => k + ': ' + (k === 'val' ? '(valor)' : (antes[k] || '—')) + ' → ' + (k === 'val' ? '(valor)' : (p[k] || '—')));
    log_(u, id ? 'editou' : 'incluiu', p.id, mud.join(' | ').slice(0, 2000));
    return { ok: true, id: p.id };
  } finally { lock.releaseLock(); }
}
function excluir_(u, id) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const p = lerProcessos_().find(x => x.id === String(id));
    if (!p) return { erro: 'Processo não encontrado.' };
    if (p.origem !== 'novo' && u.n < 4) return { erro: 'Só processos incluídos pela equipe podem ser excluídos (ou por um administrador).' };
    aba_('Processos').deleteRow(p._row);
    log_(u, 'excluiu', p.id, (p.tipo || '') + ' · ' + (p.siged || p.obj || ''));
    return { ok: true };
  } finally { lock.releaseLock(); }
}
function historico_(u, id) {
  const v = aba_('Log').getDataRange().getValues().slice(1).filter(r => String(r[3]) === String(id));
  return { log: v.slice(-30).reverse().map(r => ({ quando: r[0] instanceof Date ? Utilities.formatDate(r[0], 'America/Manaus', 'yyyy-MM-dd HH:mm') : String(r[0]), usuario: r[1], acao: r[2], detalhe: String(r[4]) })) };
}
function log_(u, acao, id, det) {
  try { aba_('Log').appendRow([agora_(), u.nome || u.email, acao, id, det]); } catch (x) { }
}

/* ---------- atualização pelo SIGED (enviada pelo painel, lida com o login de quem atualizou) ---------- */
function siged_(u, itens) {
  if (!Array.isArray(itens) || !itens.length) return { erro: 'Nenhum resultado recebido do SIGED.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = aba_('Processos'), rg = sh.getDataRange(), v = rg.getValues(), h = v[0];
    const col = n => h.indexOf(n);
    const C = { id: col('id'), setor: col('setor'), tipo: col('tipo'), ct: col('contrato'), siged: col('siged'), link: col('link'), dep: col('departamento'), sit: col('situacao'), ab: col('abertura'), gest: col('gestao'), d: col('siged_data'), mot: col('siged_motivo'), area: col('siged_area'), lc: col('siged_link_corrigido'), ap: col('atualizado_por'), ae: col('atualizado_em') };
    const linha = {}; v.forEach((r, i) => { if (i) linha[String(r[C.id])] = i; });
    const quando = agora_(), mud = [], logs = [], err = []; let n = 0, links = 0, erros = 0;
    const s_ = x => String(iso_(x) === undefined ? '' : iso_(x));
    itens.forEach(it => {
      const i = linha[String(it.id)]; if (i === undefined) return;
      const r = v[i];
      if (u.n < 4 && u.setores.indexOf(r[C.setor] || 'gp') < 0) return;
      if (it.erro) { erros++; err.push({ id: String(r[C.id]), siged: s_(r[C.siged]), tipo: s_(r[C.tipo]), ct: s_(r[C.ct]), erro: String(it.erro).slice(0, 80) }); return; }
      n++;
      const ch = [];
      if (it.dep && s_(r[C.dep]) !== it.dep) { ch.push(['dep', s_(r[C.dep]), it.dep]); r[C.dep] = it.dep; }
      if (it.sit && s_(r[C.sit]) !== it.sit) { ch.push(['sit', s_(r[C.sit]), it.sit]); r[C.sit] = it.sit; }
      if (it.ab) r[C.ab] = it.ab;
      if (it.gest && C.gest >= 0) r[C.gest] = it.gest;
      if (C.d >= 0) r[C.d] = it.d || '';
      if (C.mot >= 0) r[C.mot] = it.mot || '';
      if (C.area >= 0) r[C.area] = it.area || 'processo';
      if (it.cod) { const novo = 'https://protocolo.manaus.am.gov.br/proton/protocolo/impressao.asp?cod_protocolo=' + it.cod + '&area=' + (it.area || 'processo'); if (s_(r[C.link]) !== novo) { r[C.link] = novo; if (C.lc >= 0) r[C.lc] = 'SIM'; links++; } }
      if (ch.length) {
        r[C.ap] = u.nome + ' (SIGED)'; r[C.ae] = quando;
        mud.push({ id: String(r[C.id]), siged: s_(r[C.siged]), tipo: s_(r[C.tipo]), ct: s_(r[C.ct]), ch });
        logs.push([quando, u.nome, 'atualizou pelo SIGED', String(r[C.id]), ch.map(c => (c[0] === 'dep' ? 'local' : 'situação') + ': ' + (c[1] || '—') + ' → ' + c[2]).join(' | ')]);
      }
    });
    const out = v.map(r => r.map(x => x instanceof Date ? iso_(x) : x));
    rg.setNumberFormat('@'); if (col('valor') >= 0) sh.getRange(1, col('valor') + 1, v.length, 1).setNumberFormat('#,##0.00');
    rg.setValues(out);
    const lg = aba_('Log');
    logs.push([quando, u.nome, 'atualização geral pelo SIGED', '', n + ' consultados, ' + mud.length + ' mudaram, ' + links + ' links, ' + erros + ' não encontrados']);
    lg.getRange(lg.getLastRow() + 1, 1, logs.length, 5).setNumberFormat('@').setValues(logs);
    const cfg = aba_('Config'), cv = cfg.getDataRange().getValues();
    const k = cv.findIndex(r => r[0] === 'sync_json');
    const sync = JSON.stringify({ em: quando, n, mud, err, por: u.nome });
    if (k >= 0) cfg.getRange(k + 1, 2).setNumberFormat('@').setValue(sync); else cfg.appendRow(['sync_json', sync]);
    return { ok: true, n, mud: mud.length, links, erros };
  } finally { lock.releaseLock(); }
}

/* ---------- IA (opcional: só funciona se a chave estiver na aba Config) ---------- */
function ia_(u, prompt) {
  const key = config_().anthropic_api_key;
  if (!key) return { erro: 'A IA não está configurada.' };
  if (!prompt || prompt.length > 60000) return { erro: 'Pedido inválido.' };
  const r = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: config_().anthropic_model || 'claude-sonnet-5-5', max_tokens: 2000, messages: [{ role: 'user', content: prompt }] })
  });
  const j = JSON.parse(r.getContentText());
  if (r.getResponseCode() !== 200) return { erro: (j.error && j.error.message) || 'Falha na IA.' };
  log_(u, 'gerou texto com IA', '', '');
  return { texto: j.content.map(c => c.text || '').join('') };
}

/* ---------- rode uma vez pelo editor: formata a planilha ---------- */
function configurarPlanilha() {
  const sh = aba_('Processos');
  sh.getRange(2, 1, sh.getMaxRows() - 1, sh.getMaxColumns()).setNumberFormat('@');
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0], jv = h.indexOf('valor');
  if (jv >= 0) sh.getRange(2, jv + 1, sh.getMaxRows() - 1, 1).setNumberFormat('#,##0.00');
  ['Processos', 'Contratos', 'Areas', 'Config', 'Usuarios', 'Log'].forEach(n => {
    const a = aba_(n); a.setFrozenRows(1); a.getRange(1, 1, 1, a.getLastColumn()).setFontWeight('bold').setBackground('#0a4a3f').setFontColor('#ffffff');
  });
  const p = aba_('Usuarios').protect().setDescription('Usuários do painel'); p.removeEditors(p.getEditors()); p.addEditor(Session.getEffectiveUser());
}
