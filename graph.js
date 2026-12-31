// ===== Subir a SharePoint/OneDrive con Microsoft Graph =====
{
const T = window.__t, $ = id => document.getElementById(id);
const C = window.FECHADOR_CONFIG || {};
const SCOPES = ['User.Read', 'Files.ReadWrite.All'];
const GRAPH = 'https://graph.microsoft.com/v1.0';
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const LS = { get: k => { try { return JSON.parse(localStorage.getItem('fechador-' + k)); } catch (e) { return null; } },
             set: (k, v) => { try { localStorage.setItem('fechador-' + k, JSON.stringify(v)); } catch (e) {} } };
let msal = null, account = null, root = LS.get('clientes'), clients = [], topNames = [];
window.__tipo = 'reporte';
function fixCode(v) { let c = L.normalizeCode(v); const m = /^([A-Z]{3})-?(\d{2,4})-?([A-Z])?$/.exec(c); return m ? m[1] + '-' + m[2] + (m[3] ? '-' + m[3] : '') : c; }
$('cod').addEventListener('change', () => { $('cod').value = fixCode($('cod').value); T.update(); });

function acct(html) { $('acctTxt').innerHTML = html; }
function ready() { return !!(account && root); }
function refreshButtons() {
  $('login').style.display = account ? 'none' : '';
  $('logout').style.display = account ? '' : 'none';
  $('setup').style.display = account && !root ? '' : 'none';
  $('upload').disabled = !ready();
}

// ---------- tipo ----------
$('tRep').onclick = () => { window.__tipo = 'reporte'; $('tRep').classList.add('on'); $('tIns').classList.remove('on'); T.update(); };
$('tIns').onclick = () => { window.__tipo = 'instalacion'; $('tIns').classList.add('on'); $('tRep').classList.remove('on'); T.update(); };

// ---------- inicio de sesión ----------
async function token() {
  const req = { scopes: SCOPES, account };
  try { return (await msal.acquireTokenSilent(req)).accessToken; }
  catch (e) { await msal.acquireTokenRedirect(req); throw new Error('Volviendo a iniciar sesión…'); }
}
async function g(method, path, body, extra) {
  const h = { Authorization: 'Bearer ' + await token() };
  let b = body;
  if (body && !(body instanceof Blob)) { h['Content-Type'] = 'application/json'; b = JSON.stringify(body); }
  const ex = Object.assign({}, extra || {}); if (ex.headers) { Object.assign(h, ex.headers); delete ex.headers; }
  const r = await fetch(path.startsWith('http') ? path : GRAPH + path, Object.assign({ method, headers: h, body: b }, ex));
  if (r.status === 204) return null;
  const j = await r.json().catch(() => ({}));
  if (!r.ok) { const e = new Error((j.error && j.error.message) || ('Error ' + r.status)); e.status = r.status; throw e; }
  return j;
}
async function init() {
  if (!C.clientId || /PEGAR/.test(C.clientId) || !window.msal) {
    acct('Falta conectar con Microsoft (el administrador aún no registró la app). Por ahora puedes fechar y <b>Guardar en el celular</b>.');
    $('upload').disabled = true; return;
  }
  msal = new window.msal.PublicClientApplication({
    auth: { clientId: C.clientId, authority: 'https://login.microsoftonline.com/' + C.tenantId, redirectUri: location.origin + location.pathname.replace(/index\.html$/, '') },
    cache: { cacheLocation: 'localStorage' }
  });
  await msal.initialize();
  try { const r = await msal.handleRedirectPromise(); if (r && r.account) account = r.account; }
  catch (e) { acct('<span class="bad">No se pudo iniciar sesión: ' + esc(e.message) + '</span>'); }
  account = account || msal.getAllAccounts()[0] || null;
  refreshButtons();
  if (!account) { acct('Entra con tu cuenta de Altavista para subir las fotos directo a CLIENTES.'); return; }
  acct('Conectado como <b>' + esc(account.username) + '</b>' + (root ? ' · CLIENTES listo' : ''));
  if (!root) await findClientes();
  if (root) loadClients().catch(e => acct('<span class="bad">No pude leer CLIENTES: ' + esc(e.message) + '</span>'));
}
// Busca sola la carpeta OPERACIONES\CLIENTES en SharePoint, para no tener que pegar el enlace.
async function findClientes() {
  acct('Conectado como <b>' + esc(account.username) + '</b> · buscando la carpeta CLIENTES…');
  try {
    const j = await g('POST', '/search/query', { requests: [{ entityTypes: ['driveItem'], query: { queryString: 'CLIENTES' }, from: 0, size: 50 }] });
    const hits = [];
    for (const c of (j.value || [])) for (const h of (c.hitsContainers || [])) for (const x of (h.hits || [])) hits.push(x.resource || {});
    const ok = hits.filter(r => r.folder && L.compact(r.name || '') === 'CLIENTES' && r.parentReference && r.parentReference.driveId &&
      /\/OPERACIONES\/CLIENTES\/?$/i.test(decodeURIComponent(r.webUrl || '')));
    if (ok.length === 1) {
      const r = ok[0];
      root = { drive: r.parentReference.driveId, id: r.id, name: r.name, auto: true };
      LS.set('clientes', root);
    }
  } catch (e) { /* si falla, se pide el enlace como antes */ }
  refreshButtons();
  acct('Conectado como <b>' + esc(account.username) + '</b>' + (root ? ' · CLIENTES listo' : ''));
}
$('login').onclick = () => msal.loginRedirect({ scopes: SCOPES, prompt: 'select_account' });
$('logout').onclick = () => msal.logoutRedirect({ account });

// ---------- carpeta CLIENTES ----------
function shareId(url) {
  const b = btoa(unescape(encodeURIComponent(url.trim()))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
  return 'u!' + b;
}
$('linkOk').onclick = async () => {
  const url = $('link').value.trim();
  if (!/^https:\/\//.test(url)) { T.show('Pega el enlace completo (empieza con https://).', 'bad'); return; }
  try {
    const it = await g('GET', '/shares/' + shareId(url) + '/driveItem');
    if (!it.folder) throw new Error('Ese enlace no es de una carpeta.');
    if (L.compact(it.name) !== 'CLIENTES' && !confirmName(it.name)) return;
    root = { drive: it.parentReference.driveId, id: it.id, name: it.name, parent: it.parentReference.id };
    LS.set('clientes', root);
    refreshButtons(); acct('Conectado como <b>' + esc(account.username) + '</b> · CLIENTES listo');
    await loadClients();
  } catch (e) { T.show('No pude abrir esa carpeta: ' + e.message, 'bad'); }
};
function confirmName(n) { T.show('La carpeta del enlace se llama "' + n + '", no "CLIENTES". Copia el enlace de la carpeta CLIENTES.', 'bad'); return false; }

async function children(drive, id) {
  let url = `/drives/${drive}/items/${id}/children?$select=name,id,folder&$top=999`, out = [];
  while (url) { const j = await g('GET', url); out = out.concat(j.value || []); url = j['@odata.nextLink'] || null; }
  return out;
}
async function loadClients() {
  const dirs = async id => (await children(root.drive, id)).filter(x => x.folder);
  const group = async list => {
    const subs = {};
    for (const t of list) if (L.isAgency(t.name)) subs[t.name] = (await dirs(t.id)).map(x => x.name);
    return { top: list.map(x => x.name), subs };
  };
  // La lista junta los clientes de siempre (directo en CLIENTES) con los de cada carpeta de año (2027, …).
  const top = await dirs(root.id), groups = [await group(top)];
  for (const t of top) if (L.yearOf(t.name)) groups.push(await group(await dirs(t.id)));
  topNames = top.map(x => x.name);
  clients = L.mergeClients(groups);
  $('cliList').innerHTML = clients.map(c => `<option value="${esc(c.label)}">`).join('');
  document.dispatchEvent(new Event('clientes-listos'));
}

// ---------- armar la ruta ----------
function clientPath(txt) {
  const t = L.compact(txt);
  const hit = clients.find(c => L.compact(c.label) === t) || clients.find(c => L.compact(c.path[c.path.length - 1]) === t);
  if (hit) return { path: hit.path, known: true };
  return { path: txt.split(/\s*[\/\\]\s*/).map(x => L.safeFolderName(x.toUpperCase())).filter(Boolean), known: false };
}
// Recorre/crea la ruta. create=false: solo simula.
async function resolve(cp, code, date, create, tipo) {
  tipo = tipo || window.__tipo;
  const st = { id: root.id, segs: [], nuevas: [] };
  const step = async (finder, name) => {
    if (st.id) {
      const kids = (await children(root.drive, st.id)).filter(x => x.folder);
      const found = finder(kids.map(k => k.name));
      if (found) { st.segs.push(found); st.id = kids.find(k => k.name === found).id; return kids; }
      if (create) {
        let made;
        try { made = await g('POST', `/drives/${root.drive}/items/${st.id}/children`, { name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }); }
        catch (e) { if (e.status !== 409) throw e; made = (await children(root.drive, st.id)).find(k => k.name.toLowerCase() === name.toLowerCase()); }
        st.segs.push(name); st.nuevas.push(st.segs.join(' \\ ')); st.id = made.id; return [];
      }
      st.id = null;
    }
    st.segs.push(name); st.nuevas.push(st.segs.join(' \\ ')); return [];
  };
  // El año sale de la fecha de la foto: una de diciembre de 2026 subida en enero va con las de 2026.
  const year = L.yearFolder((await children(root.drive, root.id)).filter(x => x.folder).map(x => x.name), date.y);
  if (year) await step(ds => L.findYearFolder(ds, date.y), year);
  for (const s of cp) await step(ds => L.findSameName(ds, s), s);
  await step(ds => L.findMonthFolder(ds, date.m), L.monthFolderName(date.m));
  if (tipo === 'instalacion') {
    await step(L.findReporteFolder, 'REPORTE FOTOGRAFICO');
    await step(L.findInstalacionesFolder, 'INSTALACIONES');
    await step(ds => L.findSameName(ds, code), code);
  } else {
    const dd = L.ddmm(date);
    let direct = null;
    if (st.id) {
      const month = (await children(root.drive, st.id)).filter(x => x.folder);
      const rep = L.findReporteFolder(month.map(k => k.name));
      let inRep = null;
      if (rep) inRep = L.findDDMMFolder((await children(root.drive, month.find(k => k.name === rep).id)).filter(x => x.folder).map(k => k.name), dd, code);
      if (!inRep) direct = L.findDDMMFolder(month.map(k => k.name), dd, code);
    }
    if (!direct) await step(L.findReporteFolder, 'REPORTE FOTOGRAFICO');
    await step(ds => L.findDDMMFolder(ds, dd, code), `${dd} - ${code}`);
  }
  return st;
}

// ---------- subir ----------
async function exists(parentId, name) {
  try { await g('GET', `/drives/${root.drive}/items/${parentId}:/${encodeURIComponent(name)}`); return true; }
  catch (e) { if (e.status === 404) return false; throw e; }
}
async function put(parentId, name, blob) {
  const path = `/drives/${root.drive}/items/${parentId}:/${encodeURIComponent(name)}`;
  if (blob.size < 4 * 1024 * 1024) {
    return g('PUT', path + ':/content?@microsoft.graph.conflictBehavior=fail', blob);
  }
  const s = await g('POST', path + ':/createUploadSession', { item: { '@microsoft.graph.conflictBehavior': 'fail' } });
  const CH = 320 * 1024 * 10; let off = 0, last = null;
  while (off < blob.size) {
    const end = Math.min(off + CH, blob.size);
    const r = await fetch(s.uploadUrl, { method: 'PUT', headers: { 'Content-Range': `bytes ${off}-${end - 1}/${blob.size}` }, body: blob.slice(off, end) });
    if (!r.ok && r.status !== 202) { const j = await r.json().catch(() => ({})); const e = new Error((j.error && j.error.message) || 'Error ' + r.status); e.status = r.status; throw e; }
    last = r.status === 202 ? null : await r.json().catch(() => null);
    off = end;
  }
  return last;
}

function groups() {
  const list = T.items().filter(i => i.state !== 'bad' && i.state !== 'ok');
  const by = {};
  for (const it of list) { const k = window.__tipo === 'instalacion' ? it.date.y + '-' + L.pad2(it.date.m) : L.isoDate(it.date); (by[k] = by[k] || []).push(it); }
  return Object.keys(by).sort().map(k => ({ key: k, date: by[k][0].date, items: by[k] }));
}
function modalBox(html, onOk) {
  const m = $('msg'); m.style.display = 'block'; m.className = 'box';
  m.innerHTML = html + '<div class="tg" style="margin-top:12px"><button id="mNo">Cancelar</button><button class="prim" id="mOk">Confirmar y subir</button></div>';
  m.scrollIntoView({ behavior: 'smooth', block: 'start' });
  $('mNo').onclick = () => { m.style.display = 'none'; };
  $('mOk').onclick = () => { m.innerHTML = 'Subiendo…'; onOk(); };
}
$('upload').onclick = async () => {
  if (!ready()) return;
  const cli = $('cli').value.trim(), code = fixCode($('cod').value);
  if (!cli) { T.show('Elige el cliente.', 'bad'); return; }
  if (!code) { T.show('Escribe el código del elemento (ej.: TRU-310-A).', 'bad'); return; }
  const warn = L.nameWarning(cli.split('/').pop().trim(), cli.includes('/'));
  const gs = groups(); if (!gs.length) { T.show('No hay fotos pendientes por subir.', 'bad'); return; }
  const btn = $('upload'); btn.disabled = true; btn.textContent = 'Revisando carpetas…';
  try {
    const cp = clientPath(cli);
    let html = '<b>Simulación: esto es lo que va a pasar</b><br><br>';
    if (warn) html += `<div class="warn">${esc(warn)}</div><br>`;
    if (!cp.known) html += `<div class="warn">"${esc(cp.path.join(' / '))}" no existe en CLIENTES: se creará como cliente nuevo. Si no es correcto, cancela y elige uno de la lista.</div><br>`;
    for (const gr of gs) {
      const st = await resolve(cp.path, code, gr.date, false);
      gr.sim = st;
      const nf = gr.items.filter(i => i.stamp).length;
      html += `<b>${gr.items.length} foto(s)</b> (${nf} con fecha) →<br>CLIENTES \\ ${esc(st.segs.join(' \\ '))}<br>`;
      if (st.nuevas.length) html += `<span class="ruta">Carpetas nuevas: ${st.nuevas.map(esc).join('; ')}</span><br>`;
      if (st.id) {
        const names = new Set((await children(root.drive, st.id)).map(k => k.name.toLowerCase()));
        const rep = gr.items.filter(i => names.has(outNameOf(i).toLowerCase()));
        if (rep.length) html += `<span class="bad">Ya existen y se saltarán: ${rep.map(i => esc(outNameOf(i))).join(', ')}</span><br>`;
      }
      html += '<br>';
    }
    modalBox(html, () => doUpload(cp.path, code, gs));
  } catch (e) { T.show('No pude revisar las carpetas: ' + e.message, 'bad'); }
  btn.disabled = false; btn.textContent = 'Subir a OneDrive';
};
function outNameOf(it) { return it.stamp ? it.name.replace(/\.(png|heic|heif|webp)$/i, '.jpg').replace(/^(?!.*\.jpe?g$)(.*)$/i, '$1.jpg') : it.name; }

async function doUpload(cp, code, gs) {
  const btn = $('upload'); btn.disabled = true;
  const ok = [], skip = [], err = [];
  try {
    for (const gr of gs) {
      btn.textContent = 'Creando carpetas…';
      const st = await resolve(cp, code, gr.date, true);
      const files = await T.prepare(gr.items, btn);
      let n = 0;
      for (const f of files) {
        btn.textContent = `Subiendo ${++n} de ${files.length}…`;
        try {
          if (await exists(st.id, f.name)) { skip.push(f.name); continue; }
          const r = await put(st.id, f.name, f.blob);
          if (r && r.size && r.size !== f.blob.size) throw new Error('La copia en OneDrive no quedó completa.');
          T.markDone([f]); ok.push(f.name);
        } catch (e) {
          if (e.status === 409) skip.push(f.name); else err.push(f.name + ': ' + e.message);
        }
      }
      gr.dest = 'CLIENTES \\ ' + st.segs.join(' \\ ');
    }
    let t = `✓ Subidas: ${ok.length}   ⏭ Saltadas (ya existían): ${skip.length}   ❌ Con error: ${err.length}\n\n` + gs.map(g => g.dest).filter(Boolean).join('\n');
    if (skip.length) t += '\n\nSaltadas: ' + skip.join(', ');
    if (err.length) t += '\n\nErrores:\n' + err.join('\n');
    T.show(t, err.length ? 'bad' : 'ok');
  } catch (e) { T.show('Se detuvo la subida: ' + e.message + (ok.length ? `\nSe alcanzaron a subir ${ok.length} foto(s).` : ''), 'bad'); }
  btn.disabled = false; btn.textContent = 'Subir a OneDrive';
}

// Baja un archivo. Desde el navegador no sirve pedir ".../content" (Microsoft redirige y el navegador lo bloquea):
// se usa el enlace de descarga temporal. Microsoft retira esos enlaces el 1/4/2027; de respaldo queda "contentStream".
async function gBlob(path) {
  const it = await g('GET', path.replace(/:?\/content$/, ''));
  const url = it['@microsoft.graph.downloadUrl'];
  if (url) try { const r = await fetch(url, { cache: 'no-store' }); if (r.ok) return await r.blob(); } catch (e) { /* probar el respaldo */ }
  const r = await fetch(GRAPH.replace('/v1.0', '/beta') + `/drives/${root.drive}/items/${it.id}/contentStream`, { headers: { Authorization: 'Bearer ' + await token() }, cache: 'no-store' });
  if (!r.ok) { const e = new Error('Error ' + r.status); e.status = r.status; throw e; }
  return r.blob();
}
async function opsFolder() {
  if (!root.parent) { const it = await g('GET', `/drives/${root.drive}/items/${root.id}?$select=id,parentReference`); root.parent = it.parentReference.id; LS.set('clientes', root); }
  return root.parent;
}
// Para mostrar la ruta: "2027 \\ " o nada si las fotos de ese año van directo en CLIENTES.
function yearPrefix(y) { const f = L.yearFolder(topNames, y); return f ? f + ' \\ ' : ''; }
window.__G = { yearPrefix, ready, g, gBlob, children, resolve, put, exists, clientPath, fixCode, opsFolder,
  clients: () => clients, root: () => root, user: () => account && account.username };
init().catch(e => acct('<span class="bad">' + esc(e.message) + '</span>'));
}
