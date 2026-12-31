// ===== Modo calle: tomar fotos, reconocer el punto, cola y SUBIR TODO =====
{
const T = window.__t, G = window.__G, $ = id => document.getElementById(id);
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const pad = n => String(n).padStart(2, '0');
const LSg = k => { try { return JSON.parse(localStorage.getItem('fechador-' + k)); } catch (e) { return null; } };
const LSs = (k, v) => { try { localStorage.setItem('fechador-' + k, JSON.stringify(v)); } catch (e) {} };
const APPDIR = 'APP CAMPO', CATFILE = 'puntos.json';
const NEAR = 300;       // metros: se muestran como "cerca"
const GOODACC = 60;     // metros: precisión mínima para aprender la ubicación

// ---------- pestañas ----------
const TABS = { calle: ['modoCalle', 'tabCalle'], obs: ['modoObs', 'tabObs'], fechar: ['modoFechar', 'tabFechar'] };
function setTab(t) {
  if (!TABS[t]) t = 'calle';
  for (const [k, [box, tab]] of Object.entries(TABS)) {
    document.body.classList.toggle(k, k === t);
    $(box).style.display = k === t ? '' : 'none';
    $(tab).classList.toggle('on', k === t);
  }
  LSs('tab', t);
  if (t !== 'fechar') startGps();
}
$('tabCalle').onclick = () => setTab('calle');
$('tabObs').onclick = () => setTab('obs');
$('tabFechar').onclick = () => setTab('fechar');
const st = document.createElement('style');
st.textContent = 'body:not(.fechar) #bar{display:none!important}body:not(.calle) #barC{display:none!important}body:not(.obs) #barO{display:none!important}#barC,#barO{display:block}';
document.head.appendChild(st);

// ---------- cola guardada en el celular (IndexedDB) ----------
const DB = {
  db: null,
  open() {
    if (this.db) return Promise.resolve(this.db);
    return new Promise((ok, ko) => {
      const r = indexedDB.open('fotos-altavista', 1);
      r.onupgradeneeded = () => r.result.createObjectStore('cola', { keyPath: 'id' });
      r.onsuccess = () => { this.db = r.result; ok(this.db); };
      r.onerror = () => ko(r.error);
    });
  },
  async tx(mode, fn) {
    const db = await this.open();
    return new Promise((ok, ko) => {
      const t = db.transaction('cola', mode), s = t.objectStore('cola'); let out;
      const r = fn(s); if (r) r.onsuccess = () => { out = r.result; };
      t.oncomplete = () => ok(out); t.onerror = () => ko(t.error); t.onabort = () => ko(t.error);
    });
  },
  all() { return this.tx('readonly', s => s.getAll()); },
  put(v) { return this.tx('readwrite', s => s.put(v)); },
  del(id) { return this.tx('readwrite', s => s.delete(id)); }
};

// ---------- catálogo de puntos (compartido en OPERACIONES \ APP CAMPO \ puntos.json) ----------
let cat = LSg('puntos') || { puntos: {} }, catTag = null;
function codesList() { $('codList').innerHTML = Object.keys(cat.puntos).sort().map(c => `<option value="${esc(c)}">${esc(cat.puntos[c].dir || '')}</option>`).join(''); }
codesList();
async function catRead() {
  const ops = await G.opsFolder(), d = G.root().drive;
  try {
    const it = await G.g('GET', `/drives/${d}/items/${ops}:/${encodeURIComponent(APPDIR)}/${CATFILE}`);
    const j = JSON.parse(await (await G.gBlob(`/drives/${d}/items/${it.id}/content`)).text());
    return { data: j && j.puntos ? j : { puntos: {} }, tag: it.eTag, id: it.id };
  } catch (e) { if (e.status === 404) return { data: { puntos: {} }, tag: null }; throw e; }
}
async function catLoad() {
  if (!G.ready()) return;
  try { const r = await catRead(); cat = r.data; catTag = r.tag; LSs('puntos', cat); codesList(); gpsLine(); if (cur) suggest(); }
  catch (e) { console.warn('catálogo', e); }
}
document.addEventListener('clientes-listos', () => { catLoad(); thumbs = {}; });
async function ensureFolder(parent, name) {
  const d = G.root().drive;
  const kids = await G.children(d, parent);
  const f = kids.find(k => k.folder && k.name.toLowerCase() === name.toLowerCase());
  if (f) return f.id;
  try { return (await G.g('POST', `/drives/${d}/items/${parent}/children`, { name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' })).id; }
  catch (e) { if (e.status !== 409) throw e; return (await G.children(d, parent)).find(k => k.name.toLowerCase() === name.toLowerCase()).id; }
}
// Junta lo aprendido con lo que hay en la nube (otro operario pudo guardar a la vez).
function learn(c, lessons) {
  for (const l of lessons) {
    const p = c.puntos[l.code] = c.puntos[l.code] || {};
    p.clientes = p.clientes || {};
    if (l.client) p.clientes[l.client] = (p.clientes[l.client] || 0) + 1;
    if (l.gps && l.gps.acc <= GOODACC) {
      if (p.lat == null) { p.lat = l.gps.lat; p.lon = l.gps.lon; p.n = 1; p.fuente = 'app'; }
      else if (p.fuente !== 'lista' && L.gpsMeters({ lat: p.lat, lon: p.lon }, l.gps) < 150) {
        const n = Math.min(p.n || 1, 9);
        p.lat = +((p.lat * n + l.gps.lat) / (n + 1)).toFixed(6); p.lon = +((p.lon * n + l.gps.lon) / (n + 1)).toFixed(6); p.n = n + 1;
      }
    }
    if (l.fp) { p.fps = (p.fps || []).concat([l.fp]).slice(-3); }
    if (l.thumb) p.mini = true;
    p.ultimo = l.date; p.por = l.user || p.por;
  }
  return c;
}
async function catSave(lessons) {
  const d = G.root().drive, ops = await G.opsFolder();
  const dir = await ensureFolder(ops, APPDIR);
  for (let k = 0; k < 4; k++) {
    const r = await catRead();
    const merged = learn(r.data, lessons);
    const body = new Blob([JSON.stringify(merged)], { type: 'application/json' });
    try {
      const it = await G.g('PUT', `/drives/${d}/items/${dir}:/${CATFILE}:/content` + (r.tag ? '' : '?@microsoft.graph.conflictBehavior=fail'), body, r.tag ? { headers: { 'If-Match': r.tag } } : null);
      cat = merged; catTag = it && it.eTag; LSs('puntos', cat); codesList(); return;
    } catch (e) { if (e.status !== 412 && e.status !== 409) throw e; } // alguien guardó a la vez: reintentar
  }
  throw new Error('No se pudo guardar la lista de puntos (muchos cambios a la vez).');
}
async function saveThumb(code, blob) {
  const d = G.root().drive, ops = await G.opsFolder();
  const dir = await ensureFolder(await ensureFolder(ops, APPDIR), 'miniaturas');
  try { await G.g('PUT', `/drives/${d}/items/${dir}:/${encodeURIComponent(code)}.jpg:/content?@microsoft.graph.conflictBehavior=fail`, blob); }
  catch (e) { if (e.status !== 409) throw e; }
}
let thumbs = {};
function thumbUrl(code) {
  if (!(cat.puntos[code] && cat.puntos[code].mini) || !G.ready()) return Promise.resolve(null);
  if (!thumbs[code]) thumbs[code] = (async () => {
    const ops = await G.opsFolder();
    const b = await G.gBlob(`/drives/${G.root().drive}/items/${ops}:/${encodeURIComponent(APPDIR)}/miniaturas/${encodeURIComponent(code)}.jpg:/content`);
    return URL.createObjectURL(b);
  })().catch(() => null);
  return thumbs[code];
}

// ---------- GPS ----------
let fix = null, watching = false;
function gpsLine() {
  document.dispatchEvent(new Event('gps'));
  const n = Object.values(cat.puntos).filter(p => p.lat != null).length;
  const base = n ? `${n} puntos con ubicación conocida.` : 'Aún no hay puntos con ubicación: la app los aprende al subir.';
  if (!fix) { $('gpsTxt').innerHTML = (watching ? 'Buscando tu ubicación… ' : '') + base; return; }
  const acc = Math.round(fix.acc), old = Date.now() - fix.t > 60000;
  $('gpsTxt').innerHTML = `📍 Ubicación ${old ? '<b class="bad">antigua</b>' : acc <= GOODACC ? '<span class="ok">buena</span>' : '<b class="bad">imprecisa</b>'} (±${acc} m) · ${base}`;
}
function startGps() {
  if (watching) return;
  if (!navigator.geolocation) { $('gpsTxt').textContent = 'Este celular no da la ubicación: tendrás que escribir el código.'; return; }
  watching = true; gpsLine();
  navigator.geolocation.watchPosition(p => {
    fix = { lat: p.coords.latitude, lon: p.coords.longitude, acc: p.coords.accuracy, t: Date.now() }; gpsLine();
  }, e => {
    watching = false;
    $('gpsTxt').innerHTML = '<b class="bad">Sin ubicación.</b> ' + (e.code === 1 ? 'Permite la ubicación para esta página (candado junto a la dirección) y vuelve a entrar.' : 'Sal a cielo abierto y espera unos segundos.');
  }, { enableHighAccuracy: true, maximumAge: 5000, timeout: 30000 });
}

// ---------- el punto que se está armando ----------
let cur = null, seq = 0;
function today() { const t = new Date(); return { y: t.getFullYear(), m: t.getMonth() + 1, d: t.getDate() }; }
const iso = d => `${d.y}-${pad(d.m)}-${pad(d.d)}`;
function newPoint() {
  cur = { fotos: [], code: '', client: '', tipo: LSg('ctipo') || 'reporte', date: null, gps: null, sug: [] };
  $('ptCod').value = ''; $('ptCli').value = '';
  $('ptRep').classList.toggle('on', cur.tipo !== 'instalacion'); $('ptIns').classList.toggle('on', cur.tipo === 'instalacion');
}
// Lee una foto (fecha, ubicación, si ya está fechada) y prepara su miniatura. Devuelve null si no se puede abrir.
async function loadPhoto(f, fromCam, warn) {
  const it = { id: ++seq, file: f, name: f.name || 'foto.jpg', stamp: true, cam: fromCam };
  it.buf = /jpe?g/i.test(f.type) || /\.jpe?g$/i.test(it.name) ? await f.arrayBuffer() : null;
  it.info = it.buf ? T.scanJpeg(it.buf) : { orientation: 1, dto: null };
  const ex = it.buf ? L.parseExif(it.buf) : {};
  if (ex.gps) it.gps = { lat: ex.gps.lat, lon: ex.gps.lon, acc: 30, src: 'foto' };
  if (fromCam) it.date = today();
  else if (it.info.dto) it.date = it.info.dto;
  else { it.date = T.dateFromName(it.name) || today(); it.rev = true; }
  if (it.info.marked) { it.stamp = false; it.why = 'ya fechada'; }
  if (/^(arte|mapa|prueba)/i.test(it.name)) { it.stamp = false; it.why = 'arte/mapa'; }
  try {
    it.bmp = await createImageBitmap(f, { imageOrientation: 'from-image', resizeWidth: 480, resizeQuality: 'medium' });
  } catch (e) {
    try { const u = URL.createObjectURL(f); const im = new Image(); im.src = u; await im.decode(); it.bmp = im; }
    catch (e2) { warn(/hei[cf]/i.test(f.type + it.name) ? 'Foto HEIC de iPhone: este celular no la puede abrir. Déjala aparte.' : 'No se pudo abrir ' + it.name); return null; }
  }
  return it;
}
async function addPhotos(files, fromCam) {
  if (!files.length) return;
  if (!cur) newPoint();
  $('pt').style.display = '';
  for (const f of files) {
    const it = await loadPhoto(f, fromCam, t => showC(t, 'bad'));
    if (!it) continue;
    if (it.gps && !cur.gps) cur.gps = it.gps;
    if (!cur.fp) {
      const c = document.createElement('canvas'); c.width = 64; c.height = 48;
      const x = c.getContext('2d'); x.drawImage(it.bmp, 0, 0, 64, 48);
      cur.fp = L.fingerprint(x.getImageData(0, 0, 64, 48));
    }
    cur.fotos.push(it);
  }
  // La ubicación actual del celular solo vale para fotos tomadas ahora (las de galería pudieron tomarse en otro lugar).
  if (!cur.gps && fromCam && fix && Date.now() - fix.t < 120000) cur.gps = Object.assign({ src: 'celular' }, fix);
  if (!cur.date) { const f0 = cur.fotos[0]; cur.date = f0 ? f0.date : today(); cur.rev = f0 && f0.rev; }
  $('ptFecha').value = iso(cur.date);
  drawThumbs(); suggest(); ruta();
  $('pt').scrollIntoView({ behavior: 'smooth', block: 'start' });
}
$('cam').addEventListener('change', e => { const f = [...e.target.files]; e.target.value = ''; addPhotos(f, true); });
$('gal').addEventListener('change', e => { const f = [...e.target.files]; e.target.value = ''; addPhotos(f, false); });

// Dibuja las miniaturas con su sello. Tocar la foto pone o quita la fecha.
function thumbsInto(box, fotos, date, onRemove) {
  box.innerHTML = '';
  for (const it of fotos) {
    const w = document.createElement('div'); w.className = 'th';
    const c = document.createElement('canvas');
    const W = it.bmp.width || it.bmp.naturalWidth, H = it.bmp.height || it.bmp.naturalHeight, sc = 220 / H;
    c.width = Math.round(W * sc); c.height = 220;
    const x = c.getContext('2d'); x.drawImage(it.bmp, 0, 0, c.width, c.height);
    if (it.stamp) T.drawStamp(x, c.width, c.height, T.stampText(date));
    w.appendChild(c);
    w.insertAdjacentHTML('beforeend', `<button aria-label="Quitar foto">✕</button><span class="nf">${it.stamp ? 'con fecha' : 'sin fecha' + (it.why ? ' (' + esc(it.why) + ')' : '')}</span>`);
    w.querySelector('button').onclick = () => onRemove(it);
    c.onclick = () => { it.stamp = !it.stamp; thumbsInto(box, fotos, date, onRemove); };
    box.appendChild(w);
  }
}
function drawThumbs() {
  thumbsInto($('ptFotos'), cur.fotos, cur.date, it => { cur.fotos = cur.fotos.filter(f => f !== it); if (!cur.fotos.length) discard(); else drawThumbs(); });
}

// Sugerencias: los más cercanos; si hay varios juntos (cara A/B), ordena por parecido.
function rank(gps, fp) {
  const out = [];
  for (const [code, p] of Object.entries(cat.puntos)) {
    const d = gps && p.lat != null ? L.gpsMeters(gps, { lat: p.lat, lon: p.lon }) : null;
    let sim = 0;
    if (fp && p.fps && p.fps.length) for (const f of p.fps) sim = Math.max(sim, L.similarity(fp, f));
    if (d != null && d <= NEAR) out.push({ code, d, sim, p });
    else if (d == null && sim >= 0.86) out.push({ code, d: null, sim, p });
  }
  const tol = Math.max(25, gps ? gps.acc || 0 : 0);
  out.sort((a, b) => {
    if (a.d != null && b.d != null && Math.abs(a.d - b.d) > tol) return a.d - b.d;
    if ((a.d == null) !== (b.d == null)) return a.d == null ? 1 : -1;
    return b.sim - a.sim;
  });
  return out.slice(0, 4);
}
function topClient(p) {
  const e = Object.entries((p && p.clientes) || {}).sort((a, b) => b[1] - a[1]);
  return e.length ? e[0][0] : '';
}
function suggest() {
  if (!cur) return;
  cur.sug = rank(cur.gps, cur.fp);
  const box = $('ptSug');
  if (!cur.sug.length) {
    box.innerHTML = `<div class="ruta">${cur.gps ? 'No hay elementos conocidos cerca de aquí.' : 'Sin ubicación.'} Escribe el código abajo; la app lo recordará para la próxima vez.</div>`;
    return;
  }
  box.innerHTML = cur.sug.map((s, i) => `<button data-i="${i}" class="${cur.code === s.code ? 'on' : ''}"><img alt="" data-code="${esc(s.code)}"><span><b>${esc(s.code)}</b><br><span class="d">${s.d != null ? Math.round(s.d) + ' m' : 'por parecido'}${s.p.dir ? ' · ' + esc(s.p.dir) : ''}${topClient(s.p) ? ' · ' + esc(topClient(s.p)) : ''}</span></span></button>`).join('');
  box.querySelectorAll('button').forEach(b => b.onclick = () => pickCode(cur.sug[+b.dataset.i].code));
  box.querySelectorAll('img').forEach(im => thumbUrl(im.dataset.code).then(u => { if (u) im.src = u; else im.style.visibility = 'hidden'; }));
  // Si hay uno solo muy cerca y claro, se marca solo (igual se puede cambiar).
  const a = cur.sug[0], b = cur.sug[1];
  if (!cur.code && a.d != null && a.d <= 40 && (!b || b.d == null || b.d - a.d > 30)) pickCode(a.code);
}
function pickCode(code) {
  cur.code = code; $('ptCod').value = code;
  const p = cat.puntos[code];
  if (!$('ptCli').value && p) $('ptCli').value = topClient(p);
  if (!$('ptCli').value) $('ptCli').value = LSg('ccli') || '';
  $('ptSug').querySelectorAll('button').forEach(b => b.classList.toggle('on', cur.sug[+b.dataset.i].code === code));
  ruta();
}
$('ptCod').addEventListener('change', () => { const c = G.fixCode($('ptCod').value); $('ptCod').value = c; pickCode(c); });
$('ptCli').addEventListener('input', ruta);
$('ptFecha').addEventListener('change', () => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec($('ptFecha').value); if (m) { cur.date = { y: +m[1], m: +m[2], d: +m[3] }; cur.rev = false; drawThumbs(); ruta(); } });
$('ptRep').onclick = () => { cur.tipo = 'reporte'; LSs('ctipo', 'reporte'); $('ptRep').classList.add('on'); $('ptIns').classList.remove('on'); ruta(); };
$('ptIns').onclick = () => { cur.tipo = 'instalacion'; LSs('ctipo', 'instalacion'); $('ptIns').classList.add('on'); $('ptRep').classList.remove('on'); ruta(); };
function rutaTxt(cli, code, d, tipo) {
  const m = `${d.m}. ${L.MESES[d.m - 1]}`;
  cli = G.yearPrefix(d.y) + cli;
  return tipo === 'instalacion' ? `${cli} \\ ${m} \\ REPORTE FOTOGRAFICO \\ INSTALACIONES \\ ${code}` : `${cli} \\ ${m} \\ REPORTE FOTOGRAFICO \\ ${L.ddmm(d)} - ${code}`;
}
function ruta() {
  if (!cur) return;
  const cli = $('ptCli').value.trim(), code = G.fixCode($('ptCod').value);
  const w = cli ? L.nameWarning(cli.split('/').pop().trim(), cli.includes('/')) : '';
  const known = !cli || G.clients().some(c => L.compact(c.label) === L.compact(cli) || L.compact(c.path[c.path.length - 1]) === L.compact(cli));
  $('ptRuta').innerHTML = (cur.rev ? '<span class="warn">Revisa la fecha: no salió de la foto.</span><br>' : '') + (w ? `<span class="bad">${esc(w)}</span><br>` : '') +
    (cli && !known && G.clients().length ? `<span class="bad">"${esc(cli)}" no está en CLIENTES. Elige uno de la lista.</span><br>` : '') +
    (cli && code ? 'Irá a: <b>CLIENTES \\ ' + esc(rutaTxt(cli.toUpperCase(), code, cur.date, cur.tipo)) + '</b>' : 'Elige el elemento y el cliente.');
}
function discard() { cur = null; $('pt').style.display = 'none'; $('ptFotos').innerHTML = ''; }
$('ptCancel').onclick = () => { if (!cur || confirm('¿Descartar las fotos de este punto? (Las de la galería siguen en tu celular.)')) discard(); };

function fileName(it, code, i) {
  if (!it.cam && !/^(image|photo|foto)?[-_ ]?\d*\.(jpe?g|png)$/i.test(it.name)) return it.stamp ? it.name.replace(/\.(png|heic|heif|webp)$/i, '.jpg') : it.name;
  const t = new Date(it.file.lastModified || Date.now());
  return `${code} ${t.getFullYear()}${pad(t.getMonth() + 1)}${pad(t.getDate())}_${pad(t.getHours())}${pad(t.getMinutes())}${pad(t.getSeconds())}${i ? '-' + (i + 1) : ''}.jpg`;
}
$('ptOk').onclick = async () => {
  const code = G.fixCode($('ptCod').value), cli = $('ptCli').value.trim();
  if (!code || !/^[A-Z]{3}-\d{2,4}(-[A-Z])?$/.test(code)) { showC('Elige el elemento o escribe un código válido (ej.: TRU-310-A).', 'bad'); return; }
  if (!cli) { showC('Elige el cliente.', 'bad'); return; }
  const btn = $('ptOk'); btn.disabled = true;
  try {
    const user = G.user ? G.user() : null, group = Date.now();
    let thumb = null;
    if (!(cat.puntos[code] && cat.puntos[code].mini)) {
      const f = cur.fotos[0], c = document.createElement('canvas'), W = f.bmp.width || f.bmp.naturalWidth, H = f.bmp.height || f.bmp.naturalHeight, sc = 320 / Math.max(W, H);
      c.width = Math.round(W * sc); c.height = Math.round(H * sc); c.getContext('2d').drawImage(f.bmp, 0, 0, c.width, c.height);
      thumb = await new Promise(r => c.toBlob(r, 'image/jpeg', 0.8));
    }
    let i = 0;
    for (const it of cur.fotos) {
      btn.textContent = `Fechando ${i + 1} de ${cur.fotos.length}…`;
      it.date = cur.date;
      const blob = it.stamp ? await T.makeStamped(it) : it.file;
      await DB.put({ id: group + '-' + i, group, name: fileName(it, code, i), blob, size: blob.size, code, client: cli, tipo: cur.tipo, date: cur.date,
        gps: cur.gps ? { lat: cur.gps.lat, lon: cur.gps.lon, acc: cur.gps.acc } : null, fp: i === 0 && cur.fp ? { hog: [...cur.fp.hog].map(v => +v.toFixed(3)), col: [...cur.fp.col].map(v => +v.toFixed(3)), lay: [...cur.fp.lay].map(v => +v.toFixed(3)) } : null,
        thumb: i === 0 ? thumb : null, user, t: Date.now() });
      i++;
    }
    LSs('ccli', cli);
    cur.fotos.forEach(f => f.bmp && f.bmp.close && f.bmp.close());
    discard(); showC(`✓ ${i} foto(s) de ${code} en la cola. Sigue con el siguiente punto.`, 'ok');
  } catch (e) { showC('No se pudo guardar en el celular: ' + e.message, 'bad'); }
  btn.disabled = false; btn.textContent = '✓ OK, guardar en la cola';
  drawQueue();
};
function showC(t, cls) { const m = $('msgC'); m.style.display = 'block'; m.className = 'box ' + (cls || ''); m.textContent = t; }

// ---------- cola ----------
function groupsOf(recs) {
  const by = new Map();
  for (const r of recs) {
    const k = [r.client.toUpperCase(), r.code, r.tipo, r.tipo === 'instalacion' ? r.date.y + '-' + r.date.m : L.isoDate(r.date)].join('|');
    if (!by.has(k)) by.set(k, { key: k, client: r.client, code: r.code, tipo: r.tipo, date: r.date, recs: [] });
    by.get(k).recs.push(r);
  }
  return [...by.values()];
}
async function drawQueue() {
  let recs = [];
  try { recs = await DB.all(); } catch (e) { $('cola').textContent = 'No se pudo leer la cola: ' + e.message; return; }
  const gs = groupsOf(recs);
  $('cntC').textContent = recs.length ? `${recs.length} foto(s) de ${gs.length} punto(s) esperando` : 'Cola vacía';
  $('subirTodo').disabled = !recs.length;
  $('subirTodo').textContent = recs.length ? `SUBIR TODO (${recs.length})` : 'SUBIR TODO';
  if (!recs.length) { $('cola').textContent = 'Nada todavía. Toma fotos, elige el elemento y toca OK.'; return; }
  $('cola').innerHTML = gs.map((g, i) => `<div class="qg"><div><b>${esc(g.code)}</b> · ${esc(g.client)} · ${T.stampText(g.date)}${g.tipo === 'instalacion' ? ' · Instalación' : ''}<br>${g.recs.length} foto(s)</div><button data-i="${i}">Quitar</button></div>`).join('');
  $('cola').querySelectorAll('button').forEach(b => b.onclick = async () => {
    const g = gs[+b.dataset.i];
    if (!confirm(`¿Quitar de la cola las ${g.recs.length} foto(s) de ${g.code}? No se subirán.`)) return;
    for (const r of g.recs) await DB.del(r.id);
    drawQueue();
  });
}

function modal(html, onOk) {
  const m = $('msgC'); m.style.display = 'block'; m.className = 'box';
  m.innerHTML = html + '<div class="tg" style="margin-top:12px"><button id="cNo">Cancelar</button><button class="prim" id="cOk">Confirmar y subir</button></div>';
  m.scrollIntoView({ behavior: 'smooth', block: 'start' });
  $('cNo').onclick = () => { m.style.display = 'none'; };
  $('cOk').onclick = () => { m.innerHTML = 'Subiendo…'; onOk(); };
}
$('subirTodo').onclick = async () => {
  if (!G.ready()) { showC('Primero entra con tu cuenta de Altavista (arriba) y conecta la carpeta CLIENTES. Las fotos siguen guardadas en la cola.', 'bad'); window.scrollTo(0, 0); return; }
  if (!navigator.onLine) { showC('No hay internet. Las fotos siguen en la cola; súbelas cuando tengas señal.', 'bad'); return; }
  const btn = $('subirTodo'); btn.disabled = true; btn.textContent = 'Revisando carpetas…';
  try {
    const gs = groupsOf(await DB.all());
    let html = '<b>Simulación: esto es lo que va a pasar</b><br><br>';
    for (const g of gs) {
      const cp = G.clientPath(g.client);
      const s = await G.resolve(cp.path, g.code, g.date, false, g.tipo);
      html += `<b>${g.recs.length} foto(s)</b> → CLIENTES \\ ${esc(s.segs.join(' \\ '))}<br>`;
      if (!cp.known) html += `<span class="bad">"${esc(cp.path.join(' / '))}" no existe en CLIENTES: se creará como cliente nuevo.</span><br>`;
      if (s.nuevas.length) html += `<span class="ruta">Carpetas nuevas: ${s.nuevas.map(esc).join('; ')}</span><br>`;
      html += '<br>';
    }
    html += 'Ninguna foto se reemplaza: si ya existe una con el mismo nombre, se salta.';
    modal(html, () => upload(gs));
  } catch (e) { showC('No pude revisar las carpetas: ' + e.message + '. Las fotos siguen en la cola.', 'bad'); }
  drawQueue();
};
async function upload(gs) {
  const btn = $('subirTodo'); btn.disabled = true;
  const ok = [], skip = [], err = [], lessons = [], dests = [];
  let n = 0; const total = gs.reduce((a, g) => a + g.recs.length, 0);
  for (const g of gs) {
    try {
      btn.textContent = 'Creando carpetas…';
      const cp = G.clientPath(g.client);
      const s = await G.resolve(cp.path, g.code, g.date, true, g.tipo);
      const d = G.root().drive, names = new Map((await G.children(d, s.id)).map(k => [k.name.toLowerCase(), k]));
      let upl = 0;
      for (const r of g.recs) {
        btn.textContent = `Subiendo ${++n} de ${total}…`;
        try {
          if (names.has(r.name.toLowerCase())) {
            const ex = await G.g('GET', `/drives/${d}/items/${names.get(r.name.toLowerCase()).id}?$select=size`);
            if (ex.size === r.size) { await DB.del(r.id); ok.push(r.name); upl++; } else skip.push(r.name + ' (ya existe otra con ese nombre)');
            continue;
          }
          const res = await G.put(s.id, r.name, r.blob);
          if (res && res.size && res.size !== r.size) throw new Error('la copia no quedó completa');
          await DB.del(r.id); ok.push(r.name); upl++;
        } catch (e) { if (e.status === 409) skip.push(r.name + ' (ya existe)'); else err.push(r.name + ': ' + e.message); }
      }
      if (upl) {
        const first = g.recs.find(r => r.gps) || g.recs[0];
        const th = g.recs.find(r => r.thumb);
        lessons.push({ code: g.code, client: cp.known ? g.client : g.client.toUpperCase(), gps: first.gps, fp: (g.recs.find(r => r.fp) || {}).fp, thumb: !!th, date: L.isoDate(g.date), user: first.user });
        if (th) await saveThumb(g.code, th.thumb).catch(() => {});
      }
      dests.push('CLIENTES \\ ' + s.segs.join(' \\ '));
    } catch (e) { err.push(g.code + ': ' + e.message); }
  }
  let note = '';
  if (lessons.length) { try { await catSave(lessons); note = '\n\nLa app aprendió la ubicación de estos puntos.'; } catch (e) { note = '\n\n(No se pudo actualizar la lista de puntos: ' + e.message + ')'; } }
  let t = `✓ Subidas: ${ok.length}   ⏭ Saltadas: ${skip.length}   ❌ Con error: ${err.length}\n\n` + dests.join('\n');
  if (skip.length) t += '\n\nSaltadas (siguen en la cola):\n' + skip.join('\n');
  if (err.length) t += '\n\nErrores (siguen en la cola, vuelve a tocar SUBIR TODO):\n' + err.join('\n');
  showC(t + note, err.length ? 'bad' : 'ok');
  drawQueue();
}
window.addEventListener('online', drawQueue);

// ---------- inicio ----------
setTab(LSg('tab') || 'calle');
drawQueue();
if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => {});
if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
window.__C = { DB, rank, learn, setTab, ensureFolder, loadPhoto, thumbsInto, today, iso, APPDIR, cat: () => cat, fix: () => fix, setFix: f => { fix = f; gpsLine(); } };
}
