// ===== Observaciones de los elementos: anotar en el momento, con fotos, y subir a OPERACIONES \ APP CAMPO \ OBSERVACIONES =====
{
const T = window.__t, G = window.__G, C = window.__C, $ = id => document.getElementById(id);
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const pad = n => String(n).padStart(2, '0');
const LSg = k => { try { return JSON.parse(localStorage.getItem('fechador-' + k)); } catch (e) { return null; } };
const LSs = (k, v) => { try { localStorage.setItem('fechador-' + k, JSON.stringify(v)); } catch (e) {} };
const DIR = 'OBSERVACIONES', FILE = 'observaciones.json';
const CODE = /^[A-Z]{3}-\d{2,4}(-[A-Z])?$/;
// Tipos de fábrica. Los que agregue el usuario se guardan en observaciones.json, no aquí.
const BASE = [
  { n: 'Competencia cercana (nuevo elemento)' },
  { n: 'Árboles o arbustos', det: ['Ya tapan', 'Pueden llegar a tapar'] },
  { n: 'Deterioro del elemento' },
  { n: 'Deterioro de lona o vinil', det: ['Lona', 'Vinil'] },
  { n: 'Iluminación', det: ['Correcta', 'Con falla'] }
];
const same = (a, b) => L.compact(a) === L.compact(b);
const empty = () => ({ tipos: [], quitados: [], obs: [] });

// ---------- cola en el celular (base aparte de la de fotos) ----------
const DB = {
  db: null,
  open() {
    if (this.db) return Promise.resolve(this.db);
    return new Promise((ok, ko) => {
      const r = indexedDB.open('observaciones-altavista', 1);
      r.onupgradeneeded = () => r.result.createObjectStore('cola', { keyPath: 'id' });
      r.onsuccess = () => { this.db = r.result; ok(this.db); };
      r.onerror = () => ko(r.error);
    });
  },
  async tx(mode, fn) {
    const db = await this.open();
    return new Promise((ok, ko) => {
      const t = db.transaction('cola', mode), r = fn(t.objectStore('cola'));
      t.oncomplete = () => ok(r.result); t.onerror = () => ko(t.error); t.onabort = () => ko(t.error);
    });
  },
  all() { return this.tx('readonly', s => s.getAll()); },
  put(v) { return this.tx('readwrite', s => s.put(v)); },
  del(id) { return this.tx('readwrite', s => s.delete(id)); }
};

// ---------- lista compartida (OPERACIONES \ APP CAMPO \ observaciones.json) ----------
let data = LSg('observaciones') || empty(), ops = LSg('obs-tipos') || []; // ops: cambios de tipos aún sin subir
function applyOps(d, list) {
  for (const o of list) {
    d.tipos = d.tipos.filter(n => !same(n, o.n)); d.quitados = d.quitados.filter(n => !same(n, o.n));
    if (o.op === 'del') d.quitados.push(o.n);
    else if (!BASE.some(b => same(b.n, o.n))) d.tipos.push(o.n);
  }
  return d;
}
function tipos() {
  const d = applyOps({ tipos: [...data.tipos], quitados: [...data.quitados] }, ops);
  return BASE.concat(d.tipos.map(n => ({ n }))).filter(t => !d.quitados.some(q => same(q, t.n)));
}
async function read() {
  const o = await G.opsFolder(), d = G.root().drive;
  let it;
  try { it = await G.g('GET', `/drives/${d}/items/${o}:/${encodeURIComponent(C.APPDIR)}/${FILE}`); }
  catch (e) { if (e.status === 404) return { data: empty(), tag: null }; throw e; }
  const j = JSON.parse(await (await G.gBlob(`/drives/${d}/items/${it.id}/content`)).text());
  if (!j || !Array.isArray(j.obs)) throw new Error('la lista de observaciones está dañada; no se tocó');
  return { data: Object.assign(empty(), j), tag: it.eTag };
}
function setData(d) { data = d; LSs('observaciones', d); drawTipos(); drawList(); }
// Junta los cambios con lo que haya en la nube (otra persona pudo guardar a la vez). Un guardado a la vez.
let chain = Promise.resolve();
function save(ch) { const p = chain.then(() => save1(ch)); chain = p.catch(() => {}); return p; }
async function save1({ nuevas = [], estado = [] }) {
  const d = G.root().drive, dir = await C.ensureFolder(await G.opsFolder(), C.APPDIR);
  for (let k = 0; k < 4; k++) {
    const r = await read(), m = r.data, nOps = ops.length;
    applyOps(m, ops);
    for (const o of nuevas) if (!m.obs.some(x => x.id === o.id)) m.obs.push(o);
    for (const e of estado) { const x = m.obs.find(y => y.id === e.id); if (x) { x.cerrada = e.cerrada; x.cerradaPor = e.por; } }
    try {
      await G.g('PUT', `/drives/${d}/items/${dir}:/${FILE}:/content` + (r.tag ? '' : '?@microsoft.graph.conflictBehavior=fail'),
        new Blob([JSON.stringify(m)], { type: 'application/json' }), r.tag ? { headers: { 'If-Match': r.tag } } : null);
      ops = ops.slice(nOps); LSs('obs-tipos', ops); setData(m); return;
    } catch (e) { if (e.status !== 412 && e.status !== 409) throw e; }
  }
  throw new Error('muchos cambios a la vez, intenta de nuevo');
}
async function load() {
  if (!G.ready()) return;
  try { if (ops.length) await save({}); else { const r = await read(); setData(r.data); } listErr = ''; }
  catch (e) { listErr = 'No pude actualizar la lista: ' + e.message + '. Se muestra la última copia.'; }
  drawList();
}
let listErr = '';
document.addEventListener('clientes-listos', load);

// ---------- formulario ----------
let cur;
function reset(code) {
  if (cur) cur.fotos.forEach(f => f.bmp.close && f.bmp.close());
  cur = { tipo: '', det: '', fotos: [], date: C.today(), touched: false };
  $('obCod').value = code || ''; $('obNota').value = ''; $('obFecha').value = C.iso(cur.date);
  $('obNuevo').style.display = 'none'; $('obRev').textContent = '';
  drawTipos(); drawFotos(); suggest(true);
}
function drawTipos() {
  if (!cur) return;
  const ts = tipos();
  if (cur.tipo && !ts.some(t => t.n === cur.tipo)) { cur.tipo = ''; cur.det = ''; }
  $('obTipos').innerHTML = ts.map((t, i) => `<button data-i="${i}" class="${t.n === cur.tipo ? 'on' : ''}">${esc(t.n)}</button>`).join('') + '<button id="obMas">＋ Otro tipo</button>';
  $('obTipos').querySelectorAll('[data-i]').forEach(b => b.onclick = () => { cur.tipo = ts[+b.dataset.i].n; cur.det = ''; drawTipos(); });
  $('obMas').onclick = () => { const n = $('obNuevo'); n.style.display = n.style.display === 'none' ? '' : 'none'; };
  $('obQuitar').style.display = cur.tipo ? '' : 'none';
  $('obQuitar').textContent = `Quitar «${cur.tipo}» de la lista`;
  const t = ts.find(x => x.n === cur.tipo), box = $('obDet');
  box.style.display = t && t.det ? '' : 'none';
  box.innerHTML = t && t.det ? t.det.map(x => `<button class="${x === cur.det ? 'on' : ''}">${esc(x)}</button>`).join('') : '';
  box.querySelectorAll('button').forEach((b, i) => b.onclick = () => { cur.det = t.det[i]; drawTipos(); });
  drawFil();
}
function changeTipo(op, n) { ops.push({ op, n }); LSs('obs-tipos', ops); drawTipos(); load(); }
$('obNuevoOk').onclick = () => {
  const n = $('obNuevoTxt').value.replace(/\s+/g, ' ').trim();
  if (!n || !L.compact(n)) { showO('Escribe el nombre del tipo.', 'bad'); return; }
  const ex = tipos().find(t => same(t.n, n));
  cur.det = ''; $('obNuevoTxt').value = ''; $('obNuevo').style.display = 'none';
  if (ex) { cur.tipo = ex.n; drawTipos(); return; }
  const b = BASE.find(t => same(t.n, n)); // se había quitado uno de fábrica: vuelve con su nombre
  const nn = b ? b.n : n;
  ops.push({ op: 'add', n: nn }); LSs('obs-tipos', ops); cur.tipo = nn; drawTipos(); load();
};
$('obQuitar').onclick = () => {
  if (!cur.tipo || !confirm(`¿Quitar «${cur.tipo}» de la lista de tipos? Las observaciones ya guardadas no se borran.`)) return;
  const n = cur.tipo; cur.tipo = ''; cur.det = ''; changeTipo('del', n);
};

let sugKey = '';
function freshFix() { const f = C.fix(); return f && Date.now() - f.t < 120000 ? f : null; }
function suggest(force) {
  const f = freshFix(), s = f ? C.rank(f, null).filter(x => x.d != null) : [];
  const key = s.map(x => x.code).join() + !!f;
  if (!force && key === sugKey) return;
  sugKey = key;
  const box = $('obSug'), code = $('obCod').value;
  box.innerHTML = s.map(x => `<button data-c="${esc(x.code)}" class="${x.code === code ? 'on' : ''}"><span><b>${esc(x.code)}</b> <span class="d">a ${Math.round(x.d)} m${x.p.dir ? ' · ' + esc(x.p.dir) : ''}</span></span></button>`).join('') ||
    '<div class="ruta">No hay elementos conocidos cerca: escribe el código.</div>';
  box.querySelectorAll('button').forEach(b => b.onclick = () => { $('obCod').value = b.dataset.c; suggest(true); });
}
document.addEventListener('gps', () => { if (cur) suggest(); });
$('obCod').addEventListener('change', () => { $('obCod').value = G.fixCode($('obCod').value); suggest(true); });
$('ptObs').onclick = () => {
  const c = G.fixCode($('ptCod').value);
  C.setTab('obs'); if (c) { $('obCod').value = c; suggest(true); } window.scrollTo(0, 0);
};

function drawFotos() {
  C.thumbsInto($('obFotos'), cur.fotos, cur.date, it => { cur.fotos = cur.fotos.filter(f => f !== it); drawFotos(); });
}
async function add(files, cam) {
  const c = cur;
  for (const f of files) {
    const it = await C.loadPhoto(f, cam, t => showO(t, 'bad'));
    if (!it || c !== cur) continue;
    if (!c.touched && !c.fotos.length) {
      c.date = it.date; $('obFecha').value = C.iso(it.date);
      $('obRev').innerHTML = it.rev ? '<span class="warn">Revisa la fecha: no salió de la foto.</span>' : '';
    }
    c.fotos.push(it);
  }
  drawFotos();
}
$('obCam').addEventListener('change', e => { const f = [...e.target.files]; e.target.value = ''; add(f, true); });
$('obGal').addEventListener('change', e => { const f = [...e.target.files]; e.target.value = ''; add(f, false); });
$('obFecha').addEventListener('change', () => {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec($('obFecha').value); if (!m) return;
  cur.date = { y: +m[1], m: +m[2], d: +m[3] }; cur.touched = true; $('obRev').textContent = ''; drawFotos();
});
$('obLimpiar').onclick = () => { if (!(cur.fotos.length || $('obNota').value || cur.tipo) || confirm('¿Borrar lo que escribiste en esta observación?')) reset(); };

function showO(t, cls) { const m = $('msgO'); m.style.display = 'block'; m.className = 'box ' + (cls || ''); m.style.whiteSpace = 'pre-line'; m.textContent = t; m.scrollIntoView({ behavior: 'smooth', block: 'nearest' }); return m; }

$('obOk').onclick = async () => {
  const code = G.fixCode($('obCod').value), t = tipos().find(x => x.n === cur.tipo);
  if (!CODE.test(code)) { showO('Elige el elemento o escribe un código válido (ej.: TRU-310-A).', 'bad'); return; }
  if (!t) { showO('Elige qué observaste.', 'bad'); return; }
  if (t.det && !cur.det) { showO(`Falta elegir: ${t.det.join(' o ')}.`, 'bad'); return; }
  const btn = $('obOk'); btn.disabled = true; btn.textContent = 'Guardando…';
  try {
    const now = new Date(), hms = pad(now.getHours()) + pad(now.getMinutes()) + pad(now.getSeconds());
    const corto = L.safeFolderName(t.n.replace(/\(.*?\)/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 40)).trim() || 'Observacion';
    const base = `${code} ${C.iso(cur.date).replace(/-/g, '')}_${hms} ${corto}`;
    const fotos = [];
    for (const it of cur.fotos) {
      it.date = cur.date;
      const blob = it.stamp ? await T.makeStamped(it) : it.file;
      const ext = it.stamp ? '.jpg' : ((/\.(jpe?g|png|webp)$/i.exec(it.name) || ['.jpg'])[0].toLowerCase());
      fotos.push({ name: `${base} ${fotos.length + 1}${ext}`, blob });
    }
    // La ubicación del celular solo vale si se está anotando ahí mismo (no con solo fotos de galería).
    const gf = cur.fotos.find(f => f.gps), fx = (!cur.fotos.length || cur.fotos.some(f => f.cam)) && C.iso(cur.date) === C.iso(C.today()) ? freshFix() : null, g = gf ? gf.gps : fx;
    await DB.put({ id: `${now.getTime()}-${Math.random().toString(36).slice(2, 7)}`, base, code, tipo: t.n, det: cur.det, nota: $('obNota').value.trim(),
      fecha: C.iso(cur.date), hora: hms.slice(0, 2) + ':' + hms.slice(2, 4), gps: g ? { lat: +g.lat.toFixed(6), lon: +g.lon.toFixed(6) } : null, por: G.user() || '', fotos });
    reset();
    const m = showO(`✓ Observación de ${code} guardada en el celular. Súbela cuando tengas señal.`, 'ok');
    const b = document.createElement('button'); b.textContent = `＋ Otra observación de ${code}`; b.style.cssText = 'display:block;width:100%;margin-top:10px';
    b.onclick = () => { reset(code); m.style.display = 'none'; window.scrollTo(0, 0); }; m.appendChild(b);
  } catch (e) { showO('No se pudo guardar en el celular: ' + e.message, 'bad'); }
  btn.disabled = false; btn.textContent = '✓ Guardar observación';
  drawQueue();
};

// ---------- cola y subida ----------
const fechaTxt = s => { const [y, m, d] = s.split('-').map(Number); return T.stampText({ y, m, d }); };
const tipoTxt = o => o.tipo + (o.det ? ': ' + o.det : '');
let busy = false;
async function drawQueue() {
  let q;
  try { q = await DB.all(); } catch (e) { $('obCola').textContent = 'No se pudo leer la cola: ' + e.message; return; }
  $('tabObs').innerHTML = '📝 Observa&shy;ciones' + (q.length ? ` (${q.length})` : '');
  $('cntO').textContent = q.length ? `${q.length} observación(es) esperando` : 'Nada por subir';
  $('obSubir').disabled = busy || !q.length;
  if (!busy) $('obSubir').textContent = 'SUBIR OBSERVACIONES' + (q.length ? ` (${q.length})` : '');
  $('obCola').innerHTML = q.map((o, i) => `<div class="qg"><div><b>${esc(o.code)}</b> · ${esc(tipoTxt(o))} · ${fechaTxt(o.fecha)}<br>${o.fotos.length} foto(s)${o.nota ? ' · ' + esc(o.nota) : ''}</div><button data-i="${i}">Quitar</button></div>`).join('') || 'Nada todavía.';
  $('obCola').querySelectorAll('button').forEach(b => {
    b.disabled = busy;
    b.onclick = async () => { const o = q[+b.dataset.i]; if (!confirm(`¿Quitar esta observación de ${o.code} con sus ${o.fotos.length} foto(s)? No se subirá.`)) return; await DB.del(o.id); drawQueue(); };
  });
}
function ficha(o) {
  return new Blob(['\ufeff' + [`ELEMENTO: ${o.code}`, `OBSERVACIÓN: ${tipoTxt(o)}`, `DETALLE: ${o.nota || '-'}`, `FECHA: ${fechaTxt(o.fecha)} ${o.hora}`, `REGISTRÓ: ${o.por || '-'}`,
    `UBICACIÓN: ${o.gps ? mapa(o.gps) : '-'}`, `FOTOS: ${o.fotos.map(f => f.name).join(', ') || '-'}`].join('\r\n') + '\r\n'], { type: 'text/plain' });
}
const mapa = g => `https://maps.google.com/?q=${g.lat},${g.lon}`;
// Sube sin pisar. Si ya está el mismo archivo (un intento anterior se cortó), se da por subido.
async function putOnce(dir, name, blob) {
  try {
    const r = await G.put(dir, name, blob);
    if (r && r.size && r.size !== blob.size) throw new Error('la copia no quedó completa');
  } catch (e) {
    if (e.status !== 409) throw e;
    const ex = await G.g('GET', `/drives/${G.root().drive}/items/${dir}:/${encodeURIComponent(name)}`);
    if (ex.size !== blob.size) throw new Error('ya existe otro archivo con el nombre ' + name);
  }
}
$('obSubir').onclick = async () => {
  if (!G.ready()) { showO('Primero entra con tu cuenta de Altavista (arriba) y conecta la carpeta CLIENTES. Tus observaciones siguen guardadas en el celular.', 'bad'); return; }
  if (!navigator.onLine) { showO('No hay internet. Tus observaciones siguen guardadas; súbelas cuando tengas señal.', 'bad'); return; }
  const q = await DB.all(); if (!q.length) return;
  const m = showO('');
  m.innerHTML = '<b>Esto es lo que se va a subir</b>\n\n' + q.map(o => `<b>${esc(o.code)}</b> · ${esc(tipoTxt(o))} (${o.fotos.length} foto(s))\n<span class="ruta">OPERACIONES \\ ${C.APPDIR} \\ ${DIR} \\ ${esc(o.code)}</span>`).join('\n') +
    '\n\nNo se reemplaza ningún archivo.<div class="tg" style="margin-top:12px"><button>Cancelar</button><button class="prim" id="obSi">Confirmar y subir</button></div>';
  m.querySelector('button').onclick = () => { m.style.display = 'none'; };
  $('obSi').onclick = () => upload(q);
  m.scrollIntoView({ behavior: 'smooth', block: 'start' });
};
async function upload(q) {
  if (busy) return;
  busy = true; await drawQueue(); showO('Subiendo…');
  const done = [], err = [], btn = $('obSubir');
  try {
    const top = await C.ensureFolder(await C.ensureFolder(await G.opsFolder(), C.APPDIR), DIR), dirs = {};
    let n = 0;
    for (const o of q) {
      btn.textContent = `Subiendo ${++n} de ${q.length}…`;
      try {
        const dir = dirs[o.code] = dirs[o.code] || await C.ensureFolder(top, o.code);
        for (const f of o.fotos) await putOnce(dir, f.name, f.blob);
        await putOnce(dir, o.base + '.txt', ficha(o));
        done.push(o);
      } catch (e) { err.push(`${o.code}: ${e.message}`); }
    }
    if (done.length) {
      await save({ nuevas: done.map(o => Object.assign({}, o, { fotos: o.fotos.map(f => f.name) })) });
      for (const o of done) await DB.del(o.id);
    }
    showO(`✓ Subidas: ${done.length}` + (err.length ? `   ❌ Con error: ${err.length}\n\n${err.join('\n')}\n\nLas que fallaron siguen guardadas en el celular. Vuelve a tocar SUBIR OBSERVACIONES.` : `\nEstán en OPERACIONES \\ ${C.APPDIR} \\ ${DIR}`), err.length ? 'bad' : 'ok');
  } catch (e) { showO('Se detuvo la subida: ' + e.message + '.\nNo se perdió nada: siguen guardadas en el celular. Vuelve a intentarlo.', 'bad'); }
  busy = false; drawQueue();
}

// ---------- lista de registradas ----------
let verCerradas = false;
function drawFil() {
  const v = $('obFil').value, ns = [...new Set(tipos().map(t => t.n).concat(data.obs.map(o => o.tipo)))];
  $('obFil').innerHTML = '<option value="">Todos</option>' + ns.map(n => `<option${n === v ? ' selected' : ''}>${esc(n)}</option>`).join('');
}
function filtered() {
  const b = L.compact($('obBus').value), t = $('obFil').value;
  return data.obs.filter(o => (verCerradas || !o.cerrada) && (!t || o.tipo === t) && (!b || L.compact([o.code, o.tipo, o.det, o.nota, o.por].join(' ')).includes(b)))
    .sort((a, c) => (c.fecha + c.hora).localeCompare(a.fecha + a.hora));
}
function drawList() {
  const l = filtered(), max = 100;
  $('obEstado').textContent = listErr || (G.ready() ? `${l.length} observación(es)` + (l.length > max ? `; se muestran las ${max} más recientes. Usa el buscador.` : '') : 'Entra con tu cuenta para ver la lista al día.');
  $('obVer').textContent = verCerradas ? 'Ocultar las cerradas' : 'Ver también las cerradas';
  $('obXls').disabled = !l.length;
  const box = $('obLista'); box.innerHTML = '';
  for (const o of l.slice(0, max)) {
    const e = document.createElement('div'); e.className = 'oi' + (o.cerrada ? ' fin' : '');
    e.innerHTML = `<b>${esc(o.code)}</b> · ${esc(tipoTxt(o))}${o.cerrada ? ' · <span class="ok">Cerrada</span>' : ''}<br>${o.nota ? esc(o.nota) + '<br>' : ''}<span class="nm">${fechaTxt(o.fecha)} ${esc(o.hora)}${o.por ? ' · ' + esc(o.por) : ''}${o.gps ? ` · <a target="_blank" rel="noopener" href="${esc(mapa(o.gps))}">mapa</a>` : ''}</span>
      <div class="tg">${o.fotos.length ? `<button data-a="f">Ver fotos (${o.fotos.length})</button>` : ''}<button data-a="c">${o.cerrada ? 'Volver a abrir' : 'Marcar como cerrada'}</button></div><div class="fo"></div>`;
    const bf = e.querySelector('[data-a=f]'), bc = e.querySelector('[data-a=c]');
    if (bf) bf.onclick = () => verFotos(o, bf, e.querySelector('.fo'));
    bc.onclick = async () => {
      if (!G.ready() || !navigator.onLine) { showO('Para cambiar esto necesitas internet y haber entrado con tu cuenta.', 'bad'); return; }
      bc.disabled = true;
      try { await save({ estado: [{ id: o.id, cerrada: o.cerrada ? null : C.iso(C.today()), por: G.user() || '' }] }); }
      catch (x) { bc.disabled = false; showO('No se pudo guardar: ' + x.message, 'bad'); }
    };
    box.appendChild(e);
  }
}
async function verFotos(o, btn, box) {
  btn.disabled = true; btn.textContent = 'Cargando…'; box.textContent = '';
  let bad = 0;
  try {
    const base = `/drives/${G.root().drive}/items/${await G.opsFolder()}:/${[C.APPDIR, DIR, o.code].map(encodeURIComponent).join('/')}/`;
    for (const n of o.fotos) {
      try {
        const u = URL.createObjectURL(await G.gBlob(base + encodeURIComponent(n) + ':/content'));
        const a = document.createElement('a'); a.href = u; a.target = '_blank'; a.innerHTML = '<img alt="Foto de la observación">'; a.firstChild.src = u; box.appendChild(a);
      } catch (e) { bad++; }
    }
  } catch (e) { bad = o.fotos.length; }
  if (bad) box.insertAdjacentHTML('beforeend', `<span class="bad">No se pudieron abrir ${bad} foto(s): revisa tu conexión, o quizá las movieron de carpeta.</span>`);
  btn.disabled = false; btn.textContent = `Ver fotos (${o.fotos.length})`;
}
$('obBus').addEventListener('input', drawList);
$('obFil').addEventListener('change', drawList);
$('obVer').onclick = () => { verCerradas = !verCerradas; drawList(); };

// Excel (.xlsx) hecho a mano: un ZIP con las hojas en XML.
function xlsx(rows) {
  const x = s => esc(String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, ''));
  const enc = s => new TextEncoder().encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + s), P = 'http://schemas.openxmlformats.org/';
  const W = [11, 8, 14, 36, 22, 50, 11, 30, 44, 60];
  const sheet = `<worksheet xmlns="${P}spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${W.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${rows.map((r, i) =>
    `<row r="${i + 1}">${r.map((c, k) => { const ref = String.fromCharCode(65 + k) + (i + 1); return typeof c === 'number' ? `<c r="${ref}" s="2"><v>${c}</v></c>` : `<c r="${ref}" s="${i ? 0 : 1}" t="inlineStr"><is><t xml:space="preserve">${x(c)}</t></is></c>`; }).join('')}</row>`).join('')}</sheetData><autoFilter ref="A1:J${rows.length}"/></worksheet>`;
  return T.makeZip([
    ['[Content_Types].xml', `<Types xmlns="${P}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`],
    ['_rels/.rels', `<Relationships xmlns="${P}package/2006/relationships"><Relationship Id="rId1" Type="${P}officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml', `<workbook xmlns="${P}spreadsheetml/2006/main" xmlns:r="${P}officeDocument/2006/relationships"><sheets><sheet name="Observaciones" sheetId="1" r:id="rId1"/></sheets></workbook>`],
    ['xl/_rels/workbook.xml.rels', `<Relationships xmlns="${P}package/2006/relationships"><Relationship Id="rId1" Type="${P}officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${P}officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml', `<styleSheet xmlns="${P}spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf/><xf fontId="1" applyFont="1"/><xf numFmtId="14" applyNumberFormat="1"/></cellXfs></styleSheet>`],
    ['xl/worksheets/sheet1.xml', sheet]
  ].map(([name, s]) => ({ name, data: enc(s) })));
}
$('obXls').onclick = () => {
  const dia = s => { const [y, m, d] = s.split('-').map(Number); return Date.UTC(y, m - 1, d) / 864e5 + 25569; }; // número de fecha de Excel
  const b = xlsx([['Fecha', 'Hora', 'Elemento', 'Tipo', 'Precisión', 'Detalle', 'Estado', 'Registró', 'Ubicación', 'Fotos']].concat(
    filtered().map(o => [dia(o.fecha), o.hora, o.code, o.tipo, o.det || '', o.nota || '', o.cerrada ? 'Cerrada' : 'Abierta', o.por || '', o.gps ? mapa(o.gps) : '', o.fotos.join(', ')])));
  const a = document.createElement('a'); a.href = URL.createObjectURL(b); a.download = `OBSERVACIONES ${C.iso(C.today())}.xlsx`;
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 60000);
};

// ---------- inicio ----------
reset(); drawQueue(); drawList();
window.__O = { DB, load, data: () => data };
}
