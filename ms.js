/* Camada Microsoft do app Despesas e Viagens — Saúde Brasil.
   Login com a conta Microsoft da empresa (MSAL), dados em listas do SharePoint
   (site /sites/DespesasViagens) e comprovantes no OneDrive de cada pessoa.
   Oferece ao app a mesma interface que ele usava no Claude: claude.use('db'|'user'|'assets'|'downloads'). */
(function () {
  const C = window.SB_CONFIG;
  const SP = `https://${C.spHost}`;
  const SITE_URL = `${SP}/sites/${C.siteNome}`;
  const G = 'https://graph.microsoft.com/v1.0';
  const ESC_GRAPH = ['User.Read', 'Sites.ReadWrite.All', 'Files.ReadWrite.All'];
  const ESC_SP = [`${SP}/AllSites.FullControl`];
  const LISTAS = { despesas: 'Despesas', pedidos: 'Pedidos', log: 'Registro', dec: 'Decisoes', pessoas: 'Pessoas', config: 'Config' };
  const PASTA = 'Despesas Saúde Brasil';
  const msal = new msalLib.PublicClientApplication({
    auth: { clientId: C.clientId, authority: `https://login.microsoftonline.com/${C.tenantId}`, redirectUri: location.origin + location.pathname },
    cache: { cacheLocation: 'localStorage' },
  });
  let conta = null, eu = null, siteId = null, listaId = {}, aprovador = false;

  /* ---------- tela de entrada / configuração ---------- */
  const tela = (html) => { let el = document.getElementById('ms-tela'); if (!el) { el = document.createElement('div'); el.id = 'ms-tela'; el.style.cssText = 'position:fixed;inset:0;z-index:50;background:var(--papel,#F5F7FB);display:flex;align-items:center;justify-content:center;padding:24px'; document.body.append(el); } el.innerHTML = `<div style="max-width:460px;width:100%;background:var(--folha,#fff);border:1px solid var(--linha,#E3E8F0);border-radius:16px;padding:28px;text-align:center"><img src="${document.querySelector('.marca img')?.src || ''}" alt="Saúde Brasil" style="max-width:200px;margin:0 auto 14px;display:block">${html}</div>`; return el; };
  const fechaTela = () => document.getElementById('ms-tela')?.remove();

  /* ---------- tokens ---------- */
  async function token(escopos) {
    try { return (await msal.acquireTokenSilent({ scopes: escopos, account: conta })).accessToken; }
    catch (e) { if (!navigator.onLine) throw { code: 'unavailable' }; await msal.acquireTokenRedirect({ scopes: escopos, account: conta }); throw { code: 'redirect' }; }
  }
  async function graph(metodo, url, corpo, extra = {}) {
    const t = await token(ESC_GRAPH);
    let r;
    try { r = await fetch(url.startsWith('http') ? url : G + url, { method: metodo, headers: { Authorization: 'Bearer ' + t, ...(corpo && !(corpo instanceof Blob) ? { 'Content-Type': 'application/json' } : {}), ...extra }, body: corpo instanceof Blob ? corpo : corpo ? JSON.stringify(corpo) : undefined }); }
    catch { throw { code: 'unavailable', message: 'sem internet' }; }
    if (r.status === 204) return null;
    const txt = await r.text(); let j = null; try { j = txt ? JSON.parse(txt) : null; } catch { j = txt; }
    if (!r.ok) throw { code: r.status === 403 || r.status === 401 ? 'invalid_argument' : r.status === 404 ? 'not_found' : r.status === 429 || r.status >= 500 ? 'unavailable' : 'erro_' + r.status, status: r.status, message: j?.error?.message || String(txt).slice(0, 200) };
    return j;
  }
  async function sp(metodo, caminho, corpo, extra = {}) {
    const t = await token(ESC_SP);
    const r = await fetch(caminho.startsWith('http') ? caminho : SITE_URL + caminho, { method: metodo, headers: { Authorization: 'Bearer ' + t, Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', ...extra }, body: corpo ? JSON.stringify(corpo) : undefined });
    const txt = await r.text(); let j = null; try { j = txt ? JSON.parse(txt) : null; } catch { j = txt; }
    if (!r.ok) throw { code: 'erro_' + r.status, status: r.status, message: j?.['odata.error']?.message?.value || j?.error?.message?.value || String(txt).slice(0, 300) };
    return j;
  }

  /* ---------- cache das listas (o app lê tudo daqui) ---------- */
  const cache = {}; // lista -> Map(chave -> {itemId, dono, dados})
  const assinantes = new Set();
  const avisar = () => assinantes.forEach((f) => { try { f(); } catch (e) { console.error(e); } });
  async function carregarLista(nome) {
    const m = new Map(); let url = `/sites/${siteId}/lists/${listaId[nome]}/items?$expand=fields($select=Title,Dados,Dono)&$top=999`;
    while (url) { const j = await graph('GET', url); for (const it of j.value || []) { let d = {}; try { d = JSON.parse(it.fields.Dados || '{}'); } catch {} m.set(it.fields.Title, { itemId: it.id, dono: it.fields.Dono || '', dados: d }); } url = j['@odata.nextLink'] || null; }
    cache[nome] = m;
  }
  let carregando = null;
  async function recarregar() { if (carregando) return carregando; carregando = (async () => { try { await Promise.all(Object.values(LISTAS).filter((n) => n !== 'Registro').map(carregarLista)); avisar(); } catch (e) { console.warn('recarregar', e); } finally { carregando = null; } })(); return carregando; }

  // caminho do app -> [lista, chave, dono]
  function mapear(path) {
    const p = path.split('/');
    if (p[0] === 'lanc' && p.length === 4) { const l = { despesas: 'Despesas', pedidos: 'Pedidos', log: 'Registro' }[p[2]]; if (!l) throw { code: 'invalid_argument', message: 'caminho não suportado: ' + path }; return [l, p[1] + '/' + p[3], p[1]]; }
    if (p[0] === 'dec' && p.length === 4) return ['Decisoes', p[1] + '/' + p[3], p[1]];
    if (p[0] === 'pessoas' && p.length === 2) return ['Pessoas', p[1], p[1]];
    if (p[0] === 'config' && p.length === 2) return ['Config', p[1], ''];
    throw { code: 'invalid_argument', message: 'caminho não suportado: ' + path };
  }
  function colecao(path) { // -> [lista, filtro por dono]
    const p = path.split('/');
    if (p[0] === 'lanc' && p.length === 3) return [{ despesas: 'Despesas', pedidos: 'Pedidos', log: 'Registro' }[p[2]], p[1]];
    if (p[0] === 'dec' && p.length === 3) return ['Decisoes', p[1]];
    if (p[0] === 'pessoas' && p.length === 1) return ['Pessoas', null];
    throw { code: 'invalid_argument', message: 'coleção não suportada: ' + path };
  }
  const filaChave = new Map(); // serializa gravações da mesma chave
  function emFila(chave, fn) { const ant = filaChave.get(chave) || Promise.resolve(); const nova = ant.catch(() => {}).then(fn); filaChave.set(chave, nova); return nova; }
  async function gravar(lista, chave, dono, dados) {
    return emFila(lista + '|' + chave, async () => {
      if (lista === 'Pessoas' && chave === eu.id) dados = { ...dados, nome: eu.nome, email: eu.email };
      const m = cache[lista] || (cache[lista] = new Map()); const atual = m.get(chave);
      const campos = { Dados: JSON.stringify(dados) };
      if (atual?.itemId) await graph('PATCH', `/sites/${siteId}/lists/${listaId[lista]}/items/${atual.itemId}/fields`, campos);
      else { const r = await graph('POST', `/sites/${siteId}/lists/${listaId[lista]}/items`, { fields: { Title: chave, Dono: dono, ...campos } }); m.set(chave, { itemId: r.id, dono, dados }); }
      m.set(chave, { ...(m.get(chave) || {}), dono, dados });
      avisar();
    });
  }
  const snap = (id, existe, dados) => ({ id, exists: existe, data: () => dados, metadata: { fromCache: false, hasPendingWrites: false } });
  function docRef(path) {
    const [lista, chave, dono] = mapear(path); const id = path.split('/').pop();
    const ler = () => { const v = cache[lista]?.get(chave); return snap(id, !!v, v?.dados); };
    return {
      id, path,
      get: async () => { if (lista === 'Registro') { await carregarLista('Registro'); } return ler(); },
      set: (d) => gravar(lista, chave, dono, JSON.parse(JSON.stringify(d))),
      update: async (d) => { const v = cache[lista]?.get(chave); if (!v) throw { code: 'invalid_argument', message: 'documento não existe' }; return gravar(lista, chave, dono, { ...v.dados, ...JSON.parse(JSON.stringify(d)) }); },
      delete: () => emFila(lista + '|' + chave, async () => { const v = cache[lista]?.get(chave); if (v?.itemId) await graph('DELETE', `/sites/${siteId}/lists/${listaId[lista]}/items/${v.itemId}`); cache[lista]?.delete(chave); avisar(); }),
      onSnapshot: (next) => { const f = () => next(ler()); assinantes.add(f); setTimeout(f, 0); return () => assinantes.delete(f); },
      collection: (c) => colRef(path + '/' + c),
    };
  }
  function colRef(path) {
    const [lista, dono] = colecao(path);
    const ler = (ord, lim) => { let docs = [...(cache[lista] || new Map()).entries()].filter(([, v]) => !dono || v.dono === dono).map(([k, v]) => snap(k.split('/').pop(), true, v.dados)); if (ord) docs.sort((a, b) => String(b.data()[ord] || '').localeCompare(String(a.data()[ord] || ''))); if (lim) docs = docs.slice(0, lim); return { docs, size: docs.length, empty: !docs.length, metadata: { fromCache: false, hasPendingWrites: false }, docChanges: () => [] }; };
    const get = async (ord, lim) => { if (lista === 'Registro') await carregarLista('Registro'); return ler(ord, lim); };
    return {
      path, doc: (id) => docRef(path + '/' + (id || crypto.randomUUID().replace(/-/g, ''))),
      get: () => get(), orderBy: (f) => ({ limit: (n) => ({ get: () => get(f, n) }) }),
      onSnapshot: (next) => { const f = () => next(ler()); assinantes.add(f); setTimeout(f, 0); return () => assinantes.delete(f); },
    };
  }
  const db = { doc: docRef, collection: colRef };

  /* ---------- pessoas (nomes) ---------- */
  const user = {
    me: async () => ({ id: eu.id, name: eu.nome, email: eu.email, isOwner: aprovador, canEdit: aprovador, avatarUrl: '', color: '#0B45BB' }),
    profiles: async (ids) => Object.fromEntries(ids.map((i) => { const p = cache.Pessoas?.get(i)?.dados; return [i, { id: i, name: i === eu.id ? eu.nome : p?.nome || '', email: p?.email || null, isMe: i === eu.id }]; })),
    id: async () => eu.id, canEdit: async () => aprovador, isOwner: async () => aprovador, can: async () => null,
  };

  /* ---------- comprovantes no OneDrive ---------- */
  const b64url = (s) => btoa(unescape(encodeURIComponent(s))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
  const caminhoOD = (rel) => rel.split('/').map(encodeURIComponent).join('/');
  async function enviarArquivo(blob, rel) {
    if (blob.size <= 3.8e6) return graph('PUT', `/me/drive/root:/${caminhoOD(rel)}:/content?@microsoft.graph.conflictBehavior=rename`, blob, { 'Content-Type': blob.type || 'application/octet-stream' });
    const s = await graph('POST', `/me/drive/root:/${caminhoOD(rel)}:/createUploadSession`, { item: { '@microsoft.graph.conflictBehavior': 'rename' } });
    let ini = 0, fim, r; const passo = 5 * 327680;
    while (ini < blob.size) { fim = Math.min(blob.size, ini + passo); r = await fetch(s.uploadUrl, { method: 'PUT', headers: { 'Content-Range': `bytes ${ini}-${fim - 1}/${blob.size}` }, body: blob.slice(ini, fim) }); if (!r.ok && r.status !== 202) throw { code: 'unavailable', message: 'falha no envio' }; ini = fim; }
    return r.json();
  }
  const assets = {
    upload: async (blob, opt = {}) => {
      const tipo = opt.type || blob.type || 'application/octet-stream';
      const ext = /pdf/.test(tipo) ? 'pdf' : /png/.test(tipo) ? 'png' : /text|xml/.test(tipo) ? 'xml' : 'jpg';
      const it = await enviarArquivo(new Blob([blob], { type: tipo }), `${PASTA}/_entrada/${Date.now()}-${(blob.name || 'comprovante').replace(/[\\/:*?"<>|]/g, ' ').slice(0, 60)}${/\.\w{2,4}$/.test(blob.name || '') ? '' : '.' + ext}`);
      const l = await graph('POST', `/me/drive/items/${it.id}/createLink`, { type: 'view', scope: 'organization' });
      return { id: 'u!' + b64url(l.link.webUrl), url: l.link.webUrl, webUrl: l.link.webUrl, item: it.id, contentType: tipo, sizeBytes: blob.size };
    },
    list: async () => ({ assets: [], usage: {} }), delete: async () => ({ deleted: false }),
  };
  async function garantirPasta(rel) {
    let pai = PASTA;
    for (const parte of rel.split('/')) { try { await graph('POST', `/me/drive/root:/${caminhoOD(pai)}:/children`, { name: parte, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }); } catch (e) { if (e.status !== 409) throw e; } pai += '/' + parte; }
    return pai;
  }
  const ms = window.ms = {
    async organizar(itemId, rel, nome) { const dest = await garantirPasta(rel); await graph('PATCH', `/me/drive/items/${itemId}?@microsoft.graph.conflictBehavior=rename`, { parentReference: { path: `/drive/root:/${dest}` }, name: nome }); },
    async conteudo(shareId) { const t = await token(ESC_GRAPH); const r = await fetch(`${G}/shares/${shareId}/driveItem/content`, { headers: { Authorization: 'Bearer ' + t } }); if (!r.ok) throw new Error('comprovante indisponível'); return r; },
    async miniatura(shareId, tam = 'medium') { try { const j = await graph('GET', `/shares/${shareId}/driveItem/thumbnails`); return j.value?.[0]?.[tam]?.url || j.value?.[0]?.large?.url || ''; } catch { return ''; } },
    hidratar(raiz) { raiz?.querySelectorAll('img[data-comp]').forEach(async (img) => { const id = img.dataset.comp; img.removeAttribute('data-comp'); const u = await ms.miniatura(id, 'medium'); if (u) img.src = u; else img.replaceWith(Object.assign(document.createElement('span'), { className: 'selo neutro', textContent: 'abrir' })); }); },
    async pastaUrl() { try { const j = await graph('GET', `/me/drive/root:/${caminhoOD(PASTA)}`); return j.webUrl; } catch { const j = await graph('GET', '/me/drive/root'); return j.webUrl; } },
    async aprovadores() { const g = await sp('GET', '/_api/web/associatedOwnerGroup/users?$select=Id,Title,Email'); return g.value || []; },
    async addAprovador(email) { const u = await sp('POST', '/_api/web/ensureuser', { logonName: email }); await sp('POST', '/_api/web/associatedOwnerGroup/users', { LoginName: u.LoginName }); },
    async removerAprovador(id) { await sp('POST', `/_api/web/associatedOwnerGroup/users/removebyid(${id})`); },
    recarregar,
    sair: () => msal.logoutRedirect({ account: conta }),
    get eu() { return eu; }, get aprovador() { return aprovador; },
  };
  const downloads = {
    save: async ({ filename, data }) => { const b = data instanceof Blob ? data : new Blob([data]); const a = document.createElement('a'); a.href = URL.createObjectURL(b); a.download = filename; document.body.append(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000); return { status: 'saved' }; },
  };

  /* ---------- configuração inicial (uma vez, pela administradora) ---------- */
  async function configurar(msg) {
    const passo = (t) => { msg.textContent = t; };
    passo('Criando o site Despesas e Viagens no SharePoint…');
    const ex = await sp('GET', `${SP}/_api/SPSiteManager/status?url='${encodeURIComponent(SITE_URL)}'`).catch(() => null);
    if (!ex || ex.SiteStatus !== 2) {
      await sp('POST', `${SP}/_api/SPSiteManager/create`, { request: { Title: 'Despesas e Viagens', Url: SITE_URL, Lcid: 1046, ShareByEmailEnabled: false, Description: 'Despesas e viagens da equipe comercial', WebTemplate: 'SITEPAGEPUBLISHING#0', Owner: eu.email } });
      for (let i = 0; i < 40; i++) { const s = await sp('GET', `${SP}/_api/SPSiteManager/status?url='${encodeURIComponent(SITE_URL)}'`).catch(() => null); if (s?.SiteStatus === 2) break; await new Promise((r) => setTimeout(r, 3000)); }
    }
    const todos = await sp('POST', '/_api/web/ensureuser', { logonName: `c:0-f|rolemanager|spo-grid-all-users/${C.tenantId}` });
    const READ = 1073741826, CONTRIB = 1073741827;
    passo('Liberando leitura do site para a empresa…');
    await sp('POST', `/_api/web/roleassignments/addroleassignment(principalid=${todos.Id},roledefid=${READ})`).catch(() => {});
    for (const [chave, titulo] of Object.entries(LISTAS)) {
      passo(`Criando a lista ${titulo}…`);
      let existe = await sp('GET', `/_api/web/lists/getbytitle('${titulo}')?$select=Id`).catch(() => null);
      if (!existe) {
        await sp('POST', '/_api/web/lists', { BaseTemplate: 100, Title: titulo, Description: 'Dados do app Despesas e Viagens (não editar à mão)' });
        await sp('POST', `/_api/web/lists/getbytitle('${titulo}')/fields/createfieldasxml`, { parameters: { SchemaXml: '<Field Type="Note" Name="Dados" StaticName="Dados" DisplayName="Dados" NumLines="6" RichText="FALSE" />' } });
        await sp('POST', `/_api/web/lists/getbytitle('${titulo}')/fields/createfieldasxml`, { parameters: { SchemaXml: '<Field Type="Text" Name="Dono" StaticName="Dono" DisplayName="Dono" Indexed="TRUE" />' } });
      }
      const propria = ['despesas', 'pedidos', 'log', 'pessoas'].includes(chave);
      if (propria) {
        await sp('POST', `/_api/web/lists/getbytitle('${titulo}')`, { ReadSecurity: 2, WriteSecurity: 2 }, { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
        await sp('POST', `/_api/web/lists/getbytitle('${titulo}')/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=true)`).catch(() => {});
        await sp('POST', `/_api/web/lists/getbytitle('${titulo}')/roleassignments/addroleassignment(principalid=${todos.Id},roledefid=${CONTRIB})`).catch(() => {});
      }
    }
    passo('Pronto. Abrindo o aplicativo…');
  }

  /* ---------- inicialização ---------- */
  async function localizar() {
    const s = await graph('GET', `/sites/${C.spHost}:/sites/${C.siteNome}?$select=id`);
    siteId = s.id;
    const ls = await graph('GET', `/sites/${siteId}/lists?$select=id,displayName&$top=200`);
    for (const n of Object.values(LISTAS)) { const l = ls.value.find((x) => x.displayName === n); if (!l) throw { code: 'not_found', message: 'lista ' + n }; listaId[n] = l.id; }
  }
  async function eAprovador() {
    try { const r = await sp('GET', `/_api/web/doesuserhavepermissions(@v)?@v=${encodeURIComponent("{'High':'0','Low':'2048'}")}`); return !!(r?.value ?? r); } catch { return false; }
  }
  const pronto = (async () => {
    const r = await msal.handleRedirectPromise().catch((e) => { console.warn(e); return null; });
    conta = r?.account || msal.getAllAccounts()[0] || null;
    if (!conta) {
      await new Promise((ok) => { const el = tela('<h2 style="margin:0 0 8px">Despesas e Viagens</h2><p style="color:var(--tinta-2,#4A5566);margin:0 0 18px">Entre com a sua conta Microsoft da empresa (@sdbrasil.com.br).</p><button class="btn primario" id="ms-entrar" style="width:100%;justify-content:center">Entrar com a conta Microsoft</button>'); el.querySelector('#ms-entrar').onclick = () => msal.loginRedirect({ scopes: ESC_GRAPH, prompt: 'select_account' }); });
    }
    msal.setActiveAccount(conta);
    const me = await graph('GET', '/me?$select=id,displayName,mail,userPrincipalName');
    eu = { id: me.id, nome: me.displayName, email: (me.mail || me.userPrincipalName || '').toLowerCase() };
    try { await localizar(); }
    catch (e) {
      if (e.code !== 'not_found') throw e;
      await new Promise((ok, no) => { const el = tela(`<h2 style="margin:0 0 8px">Primeira configuração</h2><p style="color:var(--tinta-2,#4A5566)">O aplicativo ainda não foi configurado na empresa. Quem administra o Microsoft 365 clica abaixo uma única vez: será criado o site <b>Despesas e Viagens</b> no SharePoint com as listas e as permissões (cada pessoa vê só as próprias despesas).</p><button class="btn primario" id="ms-conf" style="width:100%;justify-content:center">Configurar agora</button><p id="ms-msg" style="margin-top:12px;color:var(--estrada,#0B45BB);font-weight:600"></p>`); el.querySelector('#ms-conf').onclick = async (ev) => { ev.target.disabled = true; try { await configurar(el.querySelector('#ms-msg')); await localizar(); ok(); } catch (er) { el.querySelector('#ms-msg').textContent = 'Não deu certo: ' + (er.message || er.code) + '. Somente quem administra o Microsoft 365 consegue configurar.'; ev.target.disabled = false; } }; });
    }
    aprovador = await eAprovador();
    await recarregar();
    fechaTela();
    setInterval(() => { if (navigator.onLine && document.visibilityState === 'visible') recarregar(); }, 25000);
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') recarregar(); });
  })();
  pronto.catch((e) => { if (e?.code !== 'redirect') tela(`<h2>Não foi possível abrir</h2><p>${String(e?.message || e?.code || e).replace(/[<>&]/g, '')}</p><button class="btn" onclick="location.reload()">Tentar de novo</button>`); });

  const servicos = { db, user, assets, downloads };
  window.claude = { use: async (n) => { await pronto; return servicos[n] || null; } };
})();
