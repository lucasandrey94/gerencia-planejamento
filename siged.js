/* Gerência de Planejamento – leitura do SIGED (roda dentro da aba do SIGED, com o login da própria pessoa).
   Não altera nada no SIGED: só abre as páginas de impressão dos processos e devolve o resultado ao painel. */
(() => {
  const PAINEL = 'https://lucasandrey94.github.io';
  const BASE = '/proton/protocolo/impressao.asp';
  if (location.hostname !== 'protocolo.manaus.am.gov.br') { alert('Use este favorito com a página do SIGED aberta.'); return; }
  if (window.__gpSiged) { window.__gpSiged.focus(); return; }

  const box = document.createElement('div');
  box.style.cssText = 'position:fixed;right:16px;bottom:16px;z-index:2147483647;width:340px;background:#fff;color:#10201c;border:2px solid #0a7a66;border-radius:12px;padding:14px 16px;font:14px/1.45 Arial,sans-serif;box-shadow:0 10px 40px #0005';
  box.innerHTML = '<b style="color:#00463c;font-size:15px">Atualizar painel pelo SIGED</b><div id="gpMsg" style="margin:8px 0">Conectando ao painel…</div><div style="height:10px;background:#e3e8e6;border-radius:6px;overflow:hidden"><i id="gpBar" style="display:block;height:100%;width:0;background:#0a7a66;transition:width .2s"></i></div><div style="margin-top:10px;text-align:right"><button id="gpX" style="font:600 13px Arial;border:1px solid #0a7a66;color:#0a7a66;background:#fff;border-radius:7px;padding:5px 12px;cursor:pointer">Fechar</button></div>';
  document.body.appendChild(box);
  window.__gpSiged = { focus: () => box.scrollIntoView() };
  const msg = t => box.querySelector('#gpMsg').textContent = t;
  const bar = f => box.querySelector('#gpBar').style.width = Math.round(f * 100) + '%';
  let parar = false;
  box.querySelector('#gpX').onclick = () => { parar = true; box.remove(); delete window.__gpSiged; };

  const op = window.opener;
  if (!op) { msg('Abra o SIGED pelo botão "Atualizar SIGED" do painel e clique neste favorito na aba que ele abrir.'); return; }

  const enviar = o => op.postMessage({ gp: 1, ...o }, PAINEL);
  const txt = el => (el ? el.textContent : '').replace(/\s+/g, ' ').trim();
  const iso = s => { const m = /(\d{2})\/(\d{2})\/(\d{4})/.exec(s || ''); return m ? `${m[3]}-${m[2]}-${m[1]}` : ''; };
  const limpa = s => (s && s !== '-' ? s : '');
  async function pagina(url, opts) {
    const r = await fetch(url, { credentials: 'include', ...opts });
    return new TextDecoder('windows-1252').decode(await r.arrayBuffer());
  }
  function campos(html) {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    const rows = [...doc.querySelectorAll('tr')].filter(tr => !tr.querySelector('tr')).map(tr => [...tr.children].map(txt));
    const m = {};
    rows.forEach((c, i) => {
      if (c.length && c.every(x => !x || /:$/.test(x)) && c.some(x => x) && rows[i + 1]) {
        c.forEach((k, j) => { if (k && !(k in m)) m[k] = rows[i + 1][j] || ''; });
      }
    });
    return m;
  }
  async function consulta(it) {
    let html = '', area = 'processo', cod = '';
    const mc = /cod_protocolo=(\d+)/.exec(it.link || ''), ma = /area=(processo|documento)/.exec(it.link || '');
    let porNumero = false;
    if (mc) { cod = mc[1]; area = ma ? ma[1] : 'processo'; html = await pagina(`${BASE}?cod_protocolo=${cod}&area=${area}`); }
    if (mc && !html.includes('DEPARTAMENTO ATUAL') && /type=["']?password/i.test(html)) throw new Error('login');
    if ((!mc || !html.includes('DEPARTAMENTO ATUAL')) && /^\d{4}\.\d+\.\d+\.\d+\.\d+$/.test(it.siged || '')) {
      porNumero = true;
      const n = it.siged.split('.');
      for (area of ['processo', 'documento']) {
        const fd = new URLSearchParams({ txt_numero_ano: n[0], txt_numero_fixo: n[1], txt_numero_orgao: n[2], txt_numero_tipo: n[3], txt_numero_sequencial: n[4] });
        html = await pagina(`${BASE}?area=${area}&cod_impressao=&txt_funcao=`, { method: 'POST', body: fd });
        if (html.includes('DEPARTAMENTO ATUAL')) { const c = /cod_protocolo=(\d+)/.exec(html); cod = c ? c[1] : ''; break; }
      }
    } else if (!mc) return { id: it.id, erro: 'sem número SIGED válido nem link' };
    if (!html.includes('DEPARTAMENTO ATUAL')) {
      if (/type=["']?password/i.test(html)) throw new Error('login');
      return { id: it.id, erro: porNumero ? 'nº não encontrado no SIGED' : 'link não abre e nº SIGED inválido' };
    }
    const m = campos(html);
    return {
      id: it.id, area, cod: porNumero ? cod : '',
      dep: limpa(m['DEPARTAMENTO ATUAL:']), sit: limpa(m['SITUAÇÃO (MOTIVO DA TRAMITAÇÃO):']),
      ab: iso(m['DATA DE ABERTURA:']), gest: limpa(m['DEPARTAMENTO GESTOR:']),
      d: iso(m['DATA DO SOBRESTAMENTO:'] || m['DATA DO ARQUIVAMENTO:'] || ''), mot: limpa(m['MOTIVO:'])
    };
  }
  async function rodar(itens) {
    let feitos = 0, erros = 0, i = 0;
    const total = itens.length;
    msg(`Consultando ${total} processos…`);
    const worker = async () => {
      while (i < itens.length && !parar) {
        const it = itens[i++];
        let r;
        try { r = await consulta(it); }
        catch (e) {
          if (e.message === 'login') { parar = true; enviar({ tipo: 'erro', msg: 'A sessão do SIGED expirou. Entre de novo e clique no favorito.' }); msg('A sessão do SIGED expirou. Entre de novo e clique no favorito.'); return; }
          r = { id: it.id, erro: 'falha de conexão' };
        }
        if (r.erro) erros++;
        feitos++; enviar({ tipo: 'item', r }); bar(feitos / total);
        msg(`Consultados ${feitos} de ${total}${erros ? ` · ${erros} com erro` : ''}…`);
      }
    };
    await Promise.all([worker(), worker(), worker(), worker()]);
    if (!parar) { enviar({ tipo: 'fim' }); msg(`Pronto: ${feitos} consultados. Volte à aba do painel para ver o resultado.`); }
  }
  window.addEventListener('message', e => {
    if (e.origin !== PAINEL || e.source !== op || !e.data || !e.data.gp) return;
    if (e.data.tipo === 'lista') rodar(e.data.itens || []);
    if (e.data.tipo === 'negado') msg(e.data.msg || 'O painel recusou a atualização.');
  });
  enviar({ tipo: 'oi' });
  setTimeout(() => { if (box.querySelector('#gpMsg').textContent.startsWith('Conectando')) msg('O painel não respondeu. Abra o SIGED pelo botão "Atualizar SIGED" do painel e tente de novo.'); }, 6000);
})();
