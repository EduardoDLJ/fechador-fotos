// ===== Lógica pura (fechas, EXIF, nombres de carpetas). Sin acceso a archivos. =====
const L = (() => {
  const MESES = ['ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SETIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE'];

  // Quita tildes, pasa a mayúsculas y junta espacios.
  function norm(s) {
    return String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();
  }
  // Solo letras y números (para comparar "0809 - PIU-310-A" con "0809-PIU 310A").
  function compact(s) { return norm(s).replace(/[^A-Z0-9]/g, ''); }

  function pad2(n) { return String(n).padStart(2, '0'); }

  function isValidDate(y, m, d, today) {
    if (!(y >= 2010 && m >= 1 && m <= 12 && d >= 1 && d <= 31)) return false;
    const dt = new Date(y, m - 1, d);
    if (dt.getFullYear() !== y || dt.getMonth() !== m - 1 || dt.getDate() !== d) return false;
    const t = today || new Date();
    const limit = new Date(t.getFullYear(), t.getMonth(), t.getDate() + 1);
    return dt <= limit; // no aceptar fechas futuras
  }

  // Fecha desde el nombre del archivo. Devuelve {y,m,d} o null.
  function dateFromFilename(name, today) {
    const base = String(name);
    // AAAA-MM-DD, AAAAMMDD, AAAA_MM_DD (WhatsApp Image 2026-09-03, IMG_20260610_, 20261104_131138, PXL_2026...)
    const re = /(?:^|[^0-9])(20\d{2})([-_.]?)(\d{2})\2(\d{2})(?![0-9])/g;
    let m;
    while ((m = re.exec(base)) !== null) {
      const y = +m[1], mo = +m[3], d = +m[4];
      if (isValidDate(y, mo, d, today)) return { y, m: mo, d };
      re.lastIndex = m.index + 1;
    }
    // AAMMDD al inicio: "260108-..." , "260108_..."
    m = /^(\d{2})(\d{2})(\d{2})(?=[-_ .]|$)/.exec(base);
    if (m) {
      const y = 2000 + +m[1], mo = +m[2], d = +m[3];
      if (isValidDate(y, mo, d, today)) return { y, m: mo, d };
    }
    return null;
  }

  const MARK = 'ALTAVISTA-FECHADO';
  // Inserta un comentario invisible en el JPG para reconocer que ya lo fechamos.
  function addMarker(bytes, text) {
    const t = MARK + ' ' + text;
    const seg = new Uint8Array(4 + t.length);
    seg[0] = 0xFF; seg[1] = 0xFE; seg[2] = (t.length + 2) >> 8; seg[3] = (t.length + 2) & 255;
    for (let i = 0; i < t.length; i++) seg[4 + i] = t.charCodeAt(i) & 255;
    const out = new Uint8Array(bytes.length + seg.length);
    out.set(bytes.subarray(0, 2), 0); out.set(seg, 2); out.set(bytes.subarray(2), 2 + seg.length);
    return out;
  }

  // ---- EXIF ----
  function readTiff(view, tiffStart) {
    const out = { orientation: 1, dateTimeOriginal: null, gps: null, marked: false };
    const bo = view.getUint16(tiffStart);
    const le = bo === 0x4949; // 'II'
    if (!le && bo !== 0x4D4D) return out;
    const u16 = o => view.getUint16(o, le);
    const u32 = o => view.getUint32(o, le);
    if (u16(tiffStart + 2) !== 42) return out;
    const readAscii = (entry) => {
      const count = u32(entry + 4);
      const off = count <= 4 ? entry + 8 : tiffStart + u32(entry + 8);
      let s = '';
      for (let i = 0; i < count && off + i < view.byteLength; i++) {
        const c = view.getUint8(off + i);
        if (c === 0) break;
        s += String.fromCharCode(c);
      }
      return s;
    };
    const parseDT = s => {
      const mm = /^(\d{4})[:\-](\d{2})[:\-](\d{2})[ T](\d{2}):(\d{2}):(\d{2})/.exec(s);
      if (!mm) return null;
      const r = { y: +mm[1], m: +mm[2], d: +mm[3], h: +mm[4], mi: +mm[5], s: +mm[6] };
      return r.y > 1990 && r.m >= 1 && r.m <= 12 && r.d >= 1 && r.d <= 31 ? r : null;
    };
    const walk = (ifdOff, onEntry) => {
      const p = tiffStart + ifdOff;
      if (p + 2 > view.byteLength) return;
      const n = u16(p);
      for (let i = 0; i < n; i++) {
        const e = p + 2 + i * 12;
        if (e + 12 > view.byteLength) return;
        onEntry(u16(e), e);
      }
    };
    let exifPtr = 0, gpsPtr = 0;
    walk(u32(tiffStart + 4), (tag, e) => {
      if (tag === 0x0112) out.orientation = u16(e + 8);
      if (tag === 0x8769) exifPtr = u32(e + 8);
      if (tag === 0x8825) gpsPtr = u32(e + 8);
    });
    if (gpsPtr) {
      const g = {};
      const rat3 = e => { const o = tiffStart + u32(e + 8); const r = i => { const d = u32(o + i * 8 + 4); return d ? u32(o + i * 8) / d : 0; }; return r(0) + r(1) / 60 + r(2) / 3600; };
      walk(gpsPtr, (tag, e) => {
        if (tag === 1) g.latRef = String.fromCharCode(view.getUint8(e + 8));
        if (tag === 2) g.lat = rat3(e);
        if (tag === 3) g.lonRef = String.fromCharCode(view.getUint8(e + 8));
        if (tag === 4) g.lon = rat3(e);
      });
      if (g.lat && g.lon) out.gps = { lat: g.latRef === 'S' ? -g.lat : g.lat, lon: g.lonRef === 'W' ? -g.lon : g.lon };
    }
    if (exifPtr) {
      let created = null;
      walk(exifPtr, (tag, e) => {
        if (tag === 0x9003) out.dateTimeOriginal = parseDT(readAscii(e));
        if (tag === 0x9004) created = parseDT(readAscii(e));
      });
      if (!out.dateTimeOriginal && created) out.dateTimeOriginal = created;
    }
    return out;
  }

  // Lee EXIF de un ArrayBuffer (inicio de un JPG o PNG). Nunca lanza error.
  function parseExif(buf) {
    const empty = { orientation: 1, dateTimeOriginal: null, gps: null, marked: false };
    let marked = false;
    const done = r => { r.marked = r.marked || marked; return r; };
    try {
      const v = new DataView(buf);
      if (v.byteLength < 12) return empty;
      if (v.getUint16(0) === 0xFFD8) { // JPEG
        let p = 2, exifFound = null;
        while (p + 4 <= v.byteLength) {
          if (v.getUint8(p) !== 0xFF) return empty;
          const marker = v.getUint8(p + 1);
          if (marker === 0xD9 || marker === 0xDA) return done(exifFound || { ...empty });
          const len = v.getUint16(p + 2);
          if (marker === 0xFE) { // comentario: ¿lo fechó esta app?
            let t = ''; for (let i = 0; i < Math.min(len - 2, 64) && p + 4 + i < v.byteLength; i++) t += String.fromCharCode(v.getUint8(p + 4 + i));
            if (t.indexOf(MARK) === 0) marked = true;
          }
          if (marker === 0xE1 && !exifFound && p + 10 <= v.byteLength &&
              v.getUint32(p + 4) === 0x45786966 && v.getUint16(p + 8) === 0) { // "Exif\0\0"
            exifFound = readTiff(v, p + 10);
          }
          p += 2 + len;
        }
        return done(exifFound || { ...empty });
      }
      if (v.getUint32(0) === 0x89504E47) { // PNG
        let p = 8;
        while (p + 8 <= v.byteLength) {
          const len = v.getUint32(p);
          const type = v.getUint32(p + 4);
          if (type === 0x65584966) return readTiff(v, p + 8); // eXIf
          if (type === 0x49444154) return empty; // IDAT: ya no hay EXIF antes
          p += 12 + len;
        }
      }
    } catch (e) { /* archivo raro: sin EXIF */ }
    return empty;
  }

  // Decide la fecha: 1) EXIF, 2) nombre, 3) fecha de modificación (a revisar).
  function decideDate(exifDT, filename, lastModifiedMs, today) {
    if (exifDT && isValidDate(exifDT.y, exifDT.m, exifDT.d, today)) {
      return { y: exifDT.y, m: exifDT.m, d: exifDT.d, source: 'exif' };
    }
    const f = dateFromFilename(filename, today);
    if (f) return { ...f, source: /whatsapp/i.test(filename) ? 'whatsapp' : 'nombre' };
    const t = new Date(lastModifiedMs);
    return { y: t.getFullYear(), m: t.getMonth() + 1, d: t.getDate(), source: 'modificacion' };
  }

  // "7/11/26"
  function stampText(dt) { return `${dt.d}/${dt.m}/${pad2(dt.y % 100)}`; }
  // "0711"
  function ddmm(dt) { return pad2(dt.d) + pad2(dt.m); }
  function monthFolderName(m) { return `${m}. ${MESES[m - 1]}`; }
  function isoDate(dt) { return `${dt.y}-${pad2(dt.m)}-${pad2(dt.d)}`; }
  function fromIso(s) {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || '');
    return m ? { y: +m[1], m: +m[2], d: +m[3] } : null;
  }

  // ---- Buscar carpetas existentes aunque estén escritas distinto ----
  function monthOf(name) {
    const n = norm(name);
    const mm = /^0?(\d{1,2})\s*[.\-_)]?\s*([A-Z]+)\s*$/.exec(n);
    const word = mm ? mm[2] : (/^[A-Z]+$/.test(n) ? n : null);
    if (!word) return null;
    const w = word === 'SEPTIEMBRE' ? 'SETIEMBRE' : word;
    const idx = MESES.indexOf(w);
    return idx < 0 ? null : { month: idx + 1, num: mm ? +mm[1] : null };
  }
  function findMonthFolder(names, m) {
    const hits = names.filter(n => { const r = monthOf(n); return r && r.month === m; });
    if (!hits.length) return null;
    return hits.find(n => monthOf(n).num === m) || hits[0];
  }
  function isReporteName(name) { return /^REPORTES?FO/.test(compact(name)); }
  function findReporteFolder(names) {
    const hits = names.filter(isReporteName);
    if (!hits.length) return null;
    return hits.find(n => norm(n) === 'REPORTE FOTOGRAFICO') || hits[0];
  }
  function findInstalacionesFolder(names) {
    const hits = names.filter(n => /^INSTALACI(ON|ONES)$/.test(compact(n)));
    if (!hits.length) return null;
    return hits.find(n => norm(n) === 'INSTALACIONES') || hits[0];
  }
  function findDDMMFolder(names, dd, code) {
    const target = compact(dd + code);
    return names.find(n => compact(n) === target) || null;
  }
  function findSameName(names, name) {
    const target = compact(name);
    if (!target) return null;
    return names.find(n => compact(n) === target) || null;
  }

  function normalizeCode(s) {
    return norm(s).replace(/\s+/g, '-').replace(/[^A-Z0-9-]/g, '').replace(/-+/g, '-').replace(/^-|-$/g, '');
  }
  function looksLikeCode(s) { return /^[A-Z]{3}-\d{2,4}(-[A-Z])?$/.test(s); }

  // Nombre de carpeta seguro para Windows.
  function safeFolderName(s) {
    return String(s).replace(/[<>:"/\\|?*\u0000-\u001F]/g, ' ').replace(/\s+/g, ' ').trim().replace(/[. ]+$/, '');
  }

  // Lista de clientes: carpetas de CLIENTES; GLOBAL y NESTLÉ se muestran por marca.
  function isAgency(name) { const c = compact(name); return c === 'GLOBAL' || c === 'NESTLE'; }
  function isBrandFolder(name) {
    if (monthOf(name)) return false;
    if (isReporteName(name)) return false;
    const c = compact(name);
    if (/^\d{4}[A-Z]{3}\d/.test(c)) return false;     // "1410 - CIX-310-A"
    if (/^[A-Z]{3}\d{2,4}[A-Z]?$/.test(c)) return false; // "CIX-310-A"
    if (/^(PAUTA|DOCUMENTOS|PRUEBASDECOLOR|PRUEBADECOLOR|INSTALACIONES?)/.test(c)) return false;
    return true;
  }
  function buildClientList(top, subsByAgency) {
    const list = [];
    for (const t of top) {
      if (isAgency(t)) {
        for (const b of (subsByAgency[t] || [])) if (isBrandFolder(b)) list.push({ label: `${t} / ${b}`, path: [t, b] });
      } else {
        list.push({ label: t, path: [t] });
      }
    }
    return list.sort((a, b) => a.label.localeCompare(b.label, 'es'));
  }

  // ---- Carpeta del año ----
  // Desde 2027 la ruta es CLIENTES \ 2027 \ CLIENTE...; lo de 2026 está directo en CLIENTES (o en "2026" si algún día se crea esa carpeta).
  const FIRST_YEAR = 2027;
  function yearOf(name) { const m = /^(?:ANO )?(20\d{2})$/.exec(norm(name)); return m ? +m[1] : null; }
  function findYearFolder(names, y) { return names.find(n => norm(n) === String(y)) || names.find(n => yearOf(n) === y) || null; }
  // Carpeta del año que va antes del cliente: la que ya existe, la que toca crear, o null si va directo en CLIENTES.
  function yearFolder(names, y) { return findYearFolder(names, y) || (y >= FIRST_YEAR ? String(y) : null); }
  // Une los clientes de CLIENTES y de cada carpeta de año, sin repetir. groups: [{top:[...], subs:{GLOBAL:[...]}}]
  function mergeClients(groups) {
    const top = [], subs = {};
    const add = (list, n) => findSameName(list, n) || (list.push(n), n);
    for (const g of groups) for (const t of g.top) {
      if (yearOf(t)) continue;
      const name = add(top, t);
      if (isAgency(t)) { subs[name] = subs[name] || []; for (const b of (g.subs[t] || [])) add(subs[name], b); }
    }
    return buildClientList(top, subs);
  }

  // Avisos de nombres correctos según las reglas.
  function nameWarning(name, parent) {
    const c = compact(name);
    if (!parent && c === 'TOTTUS') return 'El nombre correcto es "HIPERMERCADOS TOTTUS".';
    if (c === 'DONOFRIO' && name.indexOf("'") < 0) return 'El nombre correcto es "D\'ONOFRIO".';
    if (c === 'CULQUI') return 'El nombre correcto es "CULQI".';
    if (!parent && c.startsWith('JUEVESDEENTEL') || !parent && /^ENTEL.+/.test(c)) return 'Las campañas de ENTEL van dentro de ENTEL (usa la subcarpeta).';
    return '';
  }

  function csvCell(s) {
    s = String(s == null ? '' : s);
    return /[;"\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  }
  function csvRow(cells) { return cells.map(csvCell).join(';') + '\r\n'; }

  // Nombre del archivo de salida: mismo nombre; si se fecha un PNG, se guarda como .jpg
  function outputName(name, stamp) {
    if (stamp && /\.png$/i.test(name)) return name.replace(/\.png$/i, '.jpg');
    return name;
  }

  // Tipo de archivo de ENTRADA
  function kindOf(name) {
    if (/\.(jpe?g|png)$/i.test(name)) return 'foto';
    if (/\.(heic|heif)$/i.test(name)) return 'heic';
    return null;
  }

  // ---- ¿La foto ya tiene fecha impresa? ----
  // img = {data (RGBA), width, height}. Busca una fila de 5+ caracteres claros con borde oscuro
  // (o naranjas, como los de cámara) abajo a la derecha o arriba a la izquierda.
  function detectStamp(img) {
    const { data, width: W, height: H } = img;
    const S = Math.min(W, H);
    const lum = new Float32Array(W * H), ink = new Uint8Array(W * H);
    for (let i = 0, j = 0; i < W * H; i++, j += 4) {
      const r = data[j], g = data[j + 1], b = data[j + 2];
      lum[i] = 0.299 * r + 0.587 * g + 0.114 * b;
      const mx = Math.max(r, g, b), mn = Math.min(r, g, b);
      if ((mn > 190 && mx - mn < 45) || (r > 190 && g > 90 && b < 130 && r - b > 90)) ink[i] = 1;
    }
    // tinta con borde: a 1-3 px hay algo bastante más oscuro
    const mask = new Uint8Array(W * H), maskDark = new Uint8Array(W * H);
    const R = Math.max(2, Math.round(S * 0.004));
    for (let y = R; y < H - R; y++) for (let x = R; x < W - R; x++) {
      const i = y * W + x; if (!ink[i]) continue;
      const L0 = lum[i] - 70;
      if (lum[i - R] < L0 || lum[i + R] < L0 || lum[i - R * W] < L0 || lum[i + R * W] < L0) mask[i] = 1;
      // borde negro (estilo Hikvision)
      if (Math.min(lum[i - R], lum[i + R], lum[i - R * W], lum[i + R * W]) < 70) maskDark[i] = 1;
    }
    const regions = [
      // nuestro sello y el de cámara: abajo a la derecha, 6+ caracteres ("7/11/26")
      { where: 'abajo a la derecha', x0: Math.round(W * 0.5), x1: W, y0: Math.round(H * 0.8), y1: H, min: 6, m: mask },
      // Hikvision: texto blanco con borde negro, fecha larga ("11-24-2026 Mon 12:38:00")
      { where: 'arriba a la izquierda', x0: 0, x1: Math.round(W * 0.6), y0: 0, y1: Math.round(H * 0.15), min: 8, m: maskDark },
      { where: 'abajo a la izquierda', x0: 0, x1: Math.round(W * 0.5), y0: Math.round(H * 0.85), y1: H, min: 8, m: maskDark },
      { where: 'arriba a la derecha', x0: Math.round(W * 0.5), x1: W, y0: 0, y1: Math.round(H * 0.12), min: 8, m: maskDark },
    ];
    let best = { found: false, chars: 0, where: '' };
    for (const rg of regions) {
      const comps = components(rg.m, W, rg);
      const hMin = S * 0.012, hMax = S * 0.07;
      const ok = comps.filter(c => c.h >= hMin && c.h <= hMax && c.w <= c.h * 1.3 && c.w >= 1 && c.n / (c.w * c.h) < 0.75 && c.n >= 6);
      ok.sort((a, b) => a.x0 - b.x0);
      // agrupar en líneas: misma base, altura parecida, separados menos de 1,2 alturas
      for (let i = 0; i < ok.length; i++) {
        let line = [ok[i]], last = ok[i];
        for (let j = i + 1; j < ok.length; j++) {
          const c = ok[j], ref = line[0];
          const slash = c.h > ref.h * 1.05 && c.w < c.h * 0.7; // la "/" baja un poco más
          if (!slash && (Math.abs(c.y1 - ref.y1) > ref.h * 0.22 || Math.abs(c.y0 - ref.y0) > ref.h * 0.22)) continue;
          if (c.h < ref.h * 0.75 || c.h > ref.h * 1.45) continue;
          const gap = c.x0 - last.x1;
          if (gap > ref.h * 1.2) break;
          if (gap < -2) continue;
          line.push(c); last = c;
        }
        if (line.length >= rg.min && !best.found || (!best.found && line.length > best.chars)) best = { found: line.length >= rg.min, chars: line.length, where: rg.where, h: line[0].h / S };
      }
    }
    return best;
  }
  function components(mask, W, rg) {
    const seen = new Uint8Array((rg.x1 - rg.x0) * (rg.y1 - rg.y0));
    const RW = rg.x1 - rg.x0, out = [], stack = [];
    for (let y = rg.y0; y < rg.y1; y++) for (let x = rg.x0; x < rg.x1; x++) {
      const li = (y - rg.y0) * RW + (x - rg.x0);
      if (seen[li] || !mask[y * W + x]) continue;
      let c = { x0: x, x1: x, y0: y, y1: y, n: 0 };
      stack.push(x, y); seen[li] = 1;
      while (stack.length) {
        const yy = stack.pop(), xx = stack.pop();
        c.n++; if (xx < c.x0) c.x0 = xx; if (xx > c.x1) c.x1 = xx; if (yy < c.y0) c.y0 = yy; if (yy > c.y1) c.y1 = yy;
        for (let dy = -1; dy <= 1; dy++) for (let dx = -1; dx <= 1; dx++) {
          const nx = xx + dx, ny = yy + dy;
          if (nx < rg.x0 || nx >= rg.x1 || ny < rg.y0 || ny >= rg.y1) continue;
          const nl = (ny - rg.y0) * RW + (nx - rg.x0);
          if (!seen[nl] && mask[ny * W + nx]) { seen[nl] = 1; stack.push(nx, ny); }
        }
        if (c.n > 4000) { stack.length = 0; }
      }
      c.w = c.x1 - c.x0 + 1; c.h = c.y1 - c.y0 + 1;
      out.push(c);
    }
    return out;
  }

  // ---- Huella visual para reconocer el elemento ----
  // img pequeño (p.ej. 64x48) RGBA. Devuelve un vector numérico.
  function fingerprint(img) {
    const { data, width: W, height: H } = img;
    const g = new Float32Array(W * H);
    for (let i = 0, j = 0; i < W * H; i++, j += 4) g[i] = 0.299 * data[j] + 0.587 * data[j + 1] + 0.114 * data[j + 2];
    // 1) bordes por zonas (4x3 celdas, 8 direcciones)
    const CX = 4, CY = 3, B = 8, hog = new Float32Array(CX * CY * B);
    for (let y = 1; y < H - 1; y++) for (let x = 1; x < W - 1; x++) {
      const gx = g[y * W + x + 1] - g[y * W + x - 1], gy = g[(y + 1) * W + x] - g[(y - 1) * W + x];
      const m = Math.hypot(gx, gy); if (m < 4) continue;
      let a = Math.atan2(gy, gx); if (a < 0) a += Math.PI;
      const bin = Math.min(B - 1, Math.floor(a / Math.PI * B));
      const cell = Math.min(CY - 1, Math.floor(y / H * CY)) * CX + Math.min(CX - 1, Math.floor(x / W * CX));
      hog[cell * B + bin] += m;
    }
    // 2) colores por zonas (2x2 celdas, 15 tonos)
    const col = new Float32Array(4 * 15);
    for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) {
      const j = (y * W + x) * 4, r = data[j] / 255, gg = data[j + 1] / 255, b = data[j + 2] / 255;
      const mx = Math.max(r, gg, b), mn = Math.min(r, gg, b), s = mx ? (mx - mn) / mx : 0;
      let bin;
      if (s < 0.2) bin = 12 + Math.min(2, Math.floor(mx * 3));
      else { let h = mx === r ? (gg - b) / (mx - mn) : mx === gg ? 2 + (b - r) / (mx - mn) : 4 + (r - gg) / (mx - mn); h = (h * 60 + 360) % 360; bin = Math.floor(h / 60) * 2 + (s > 0.55 ? 1 : 0); }
      col[(Math.min(1, Math.floor(y / H * 2)) * 2 + Math.min(1, Math.floor(x / W * 2))) * 15 + bin] += 1;
    }
    // 3) disposición: miniatura 16x12 en grises, centrada
    const lay = new Float32Array(16 * 12);
    for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) lay[Math.min(11, Math.floor(y / H * 12)) * 16 + Math.min(15, Math.floor(x / W * 16))] += g[y * W + x];
    let mean = 0; for (const v of lay) mean += v; mean /= lay.length;
    for (let i = 0; i < lay.length; i++) lay[i] -= mean;
    const unit = a => { let n = 0; for (const v of a) n += v * v; n = Math.sqrt(n) || 1; return Array.from(a, v => +(v / n).toFixed(4)); };
    const sq = a => Array.from(a, v => Math.sqrt(v)); // suaviza
    return { hog: unit(sq(hog)), col: unit(sq(col)), lay: unit(lay) };
  }
  function dot(a, b) { let s = 0; for (let i = 0; i < a.length; i++) s += a[i] * b[i]; return s; }
  function similarity(f1, f2) {
    return 0.45 * dot(f1.hog, f2.hog) + 0.30 * dot(f1.col, f2.col) + 0.25 * Math.max(0, dot(f1.lay, f2.lay));
  }
  function gpsMeters(a, b) {
    const R = 6371000, t = Math.PI / 180;
    const dLat = (b.lat - a.lat) * t, dLon = (b.lon - a.lon) * t;
    const h = Math.sin(dLat / 2) ** 2 + Math.cos(a.lat * t) * Math.cos(b.lat * t) * Math.sin(dLon / 2) ** 2;
    return 2 * R * Math.asin(Math.sqrt(h));
  }
  // refs: [{code, client, fp, gps}] → mejores códigos [{code, client, score, by}]
  function suggest(fp, gps, refs) {
    const byKey = new Map();
    for (const r of refs) {
      let sc = 0, by = 'parecido';
      if (gps && r.gps) { const d = gpsMeters(gps, r.gps); if (d < 150) { sc = 1.5 - d / 1000; by = 'GPS'; } }
      if (!sc && fp && r.fp) sc = similarity(fp, r.fp);
      const k = r.client + '|' + r.code;
      const cur = byKey.get(k);
      if (!cur || sc > cur.score) byKey.set(k, { code: r.code, client: r.client, score: sc, by });
    }
    return [...byKey.values()].sort((a, b) => b.score - a.score).slice(0, 3);
  }
  // ¿Confiamos en la sugerencia? Devuelve 'alta' | 'media' | null
  function confidence(list) {
    if (!list.length) return null;
    const a = list[0], b = list[1];
    if (a.by === 'GPS') return 'alta';
    const margin = b ? a.score - b.score : 1;
    if (a.score >= 0.86 && margin >= 0.03) return 'alta';
    if (a.score >= 0.78) return 'media';
    return null;
  }
  // De una ruta dentro de CLIENTES saca cliente y código: ['GLOBAL','VIALE','11. NOVIEMBRE','REPORTE FOTOGRAFICO','0711 - TRU-310-A', ...]
  function refFromPath(segs) {
    if (segs.length && yearOf(segs[0])) segs = segs.slice(1); // CLIENTES \ 2027 \ ...
    let ci = -1, code = null;
    for (let i = 0; i < segs.length; i++) {
      const c = compact(segs[i]);
      const m = /^(\d{4})?([A-Z]{3})(\d{2,4})([A-Z]?)$/.exec(c);
      if (m) { ci = i; code = m[2] + '-' + m[3] + (m[4] ? '-' + m[4] : ''); break; }
    }
    if (!code) return null;
    let end = segs.findIndex(s => monthOf(s));
    if (end < 0 || end > ci) end = ci;
    const head = segs.slice(0, end).filter(s => !isReporteName(s) && !/^INSTALACI/.test(compact(s)));
    if (!head.length) return null;
    const client = isAgency(head[0]) ? head.slice(0, 2).join(' / ') : head[0];
    return { code, client };
  }

  return { MARK, addMarker, detectStamp, fingerprint, similarity, suggest, confidence, gpsMeters, refFromPath, MESES, norm, compact, pad2, isValidDate, dateFromFilename, parseExif, decideDate,
    stampText, ddmm, monthFolderName, isoDate, fromIso, monthOf, findMonthFolder, isReporteName,
    findReporteFolder, findInstalacionesFolder, findDDMMFolder, findSameName, normalizeCode,
    looksLikeCode, safeFolderName, isAgency, isBrandFolder, buildClientList, yearOf, findYearFolder, yearFolder, mergeClients, nameWarning,
    csvRow, outputName, kindOf };
})();
if (typeof module !== 'undefined') module.exports = L;
