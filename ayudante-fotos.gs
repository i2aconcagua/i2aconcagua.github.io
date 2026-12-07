/**
 * Ayudante de fotos – Ilusiones Industriales
 * Completa la columna "Foto (link)" de las pestañas Singles y Sellados:
 *  1) Foto propia: un archivo en la carpeta de Drive "Fotos tienda" con el mismo nombre que el producto.
 *  2) Singles: imagen oficial de la carta (TCGdex), usando Nombre + Número (+ Expansión).
 *  3) Sellados: imagen del catálogo de TCGplayer (vía TCGCSV), usando Expansión + Tipo + Nombre.
 * Nunca borra ni cambia un link que hayas puesto a mano.
 */
const CARPETA = 'Fotos tienda';
const HOJAS = ['Singles', 'Sellados'];
const UA = 'IlusionesIndustrialesCatalogo/1.0';
const LIMITE_MS = 4.5 * 60 * 1000;

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Tienda')
    .addItem('Completar fotos ahora', 'completarFotos')
    .addItem('Activar fotos automáticas (cada 10 min)', 'activarAutomatico')
    .addItem('Desactivar fotos automáticas', 'desactivarAutomatico')
    .addSeparator()
    .addItem('Hacer respaldo ahora', 'respaldoAhora')
    .addItem('Activar respaldo semanal', 'activarRespaldo')
    .addToUi();
}

function activarAutomatico() {
  borrarTriggers_();
  ScriptApp.newTrigger('completarFotos').timeBased().everyMinutes(10).create();
  completarFotos();
  SpreadsheetApp.getUi().alert('Listo. Desde ahora las fotos se completarán solas cada 10 minutos.');
}

function desactivarAutomatico() {
  borrarTriggers_();
  SpreadsheetApp.getUi().alert('Fotos automáticas desactivadas. Puedes seguir usando "Completar fotos ahora".');
}

function completarFotos() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  const inicio = Date.now();
  let nuevas = 0, sinFoto = 0;
  try {
    const ss = SpreadsheetApp.getActive();
    const propias = fotosPropias_();
    for (const nombreHoja of HOJAS) {
      const sh = ss.getSheetByName(nombreHoja);
      if (!sh) continue;
      const colIngreso = asegurarIngreso_(sh);
      const datos = sh.getDataRange().getValues();
      if (datos.length < 2) continue;
      const col = columnas_(datos[0]);
      if (col.nombre < 0 || col.foto < 0) continue;
      const notas = sh.getRange(1, col.foto + 1, datos.length, 1).getNotes();

      for (let r = 1; r < datos.length; r++) {
        if (Date.now() - inicio > LIMITE_MS) break; // sigue en la próxima vuelta
        const fila = datos[r];
        const nombre = String(fila[col.nombre]).trim();
        if (!nombre) continue;
        // Fecha de ingreso (para "Recién llegados"): se anota sola la primera vez que se ve el producto
        if (!String(fila[colIngreso] || '').trim()) sh.getRange(r + 1, colIngreso + 1).setValue(hoy_());
        const actual = String(fila[col.foto]).trim();
        const nota = notas[r][0] || '';
        const celda = sh.getRange(r + 1, col.foto + 1);
        const firma = firma_(fila, col);

        // 1) Foto propia en la carpeta: siempre tiene prioridad
        const id = propias[norm_(nombre)];
        if (id) {
          const link = 'https://drive.google.com/file/d/' + id + '/view';
          if (actual !== link) {
            compartir_(id);
            celda.setValue(link).setNote('Foto propia (carpeta "' + CARPETA + '").');
            nuevas++;
          }
          continue;
        }

        // 2) Si ya tiene foto: se respeta, salvo una automática de un producto que cambió de nombre/número
        if (actual && (!esAutomatica_(actual) || nota.indexOf('[' + firma + ']') >= 0)) continue;
        // Ya se buscó antes sin éxito y el producto no cambió
        if (!actual && nota.indexOf('Sin foto automática') === 0 && nota.indexOf('[' + firma + ']') >= 0) { sinFoto++; continue; }

        let url;
        try {
          url = nombreHoja === 'Singles' ? buscarCarta_(fila, col) : buscarSellado_(fila, col);
        } catch (e) {
          continue; // falla de internet o del servicio: se reintenta en la próxima vuelta
        }
        if (url) {
          celda.setValue(url).setNote('Foto automática (' + (nombreHoja === 'Singles' ? 'TCGdex' : 'TCGplayer') +
            '). Para usar una propia, súbela a la carpeta "' + CARPETA + '" con el nombre: ' + nombre + ' [' + firma + ']');
          nuevas++;
        } else {
          if (actual) celda.clearContent();
          celda.setNote('Sin foto automática. Sube una a la carpeta "' + CARPETA + '" con el nombre: ' + nombre + ' [' + firma + ']');
          sinFoto++;
        }
      }
    }
  } finally {
    lock.releaseLock();
  }
  try {
    SpreadsheetApp.getActive().toast(nuevas + ' fotos nuevas · ' + sinFoto + ' productos sin foto automática', 'Fotos', 8);
  } catch (e) {}
}

/* ---------- Singles: TCGdex ---------- */
function buscarCarta_(fila, col) {
  const nombre = String(fila[col.nombre]).trim();
  const numTxt = col.numero >= 0 ? String(fila[col.numero]).trim() : '';
  const partes = numTxt.split('/');
  const num = parseInt(partes[0].replace(/\D/g, ''), 10);
  const total = partes[1] ? parseInt(partes[1].replace(/\D/g, ''), 10) : NaN;
  const exp = col.expansion >= 0 ? norm_(fila[col.expansion]) : '';

  // Búsquedas de la más exacta a la más amplia (por si el nombre trae la expansión u otras palabras)
  const palabrasExp = exp.split(' ');
  const limpio = norm_(nombre).split(' ').filter(w => w && palabrasExp.indexOf(w) < 0 &&
    !/^\d+(st|nd|rd|th)?$/.test(w) && !/^(celebrations?|edicion|edition|holo|promo|full|art|alt)$/.test(w)).join(' ');
  const busquedas = [nombre];
  if (limpio && limpio !== norm_(nombre)) busquedas.push(limpio);
  const primera = norm_(nombre).split(' ')[0];
  if (!isNaN(num) && primera && busquedas.indexOf(primera) < 0) busquedas.push(primera);

  let cands = [];
  for (const q of busquedas) {
    let lista = json_('https://api.tcgdex.net/v2/en/cards?name=' + encodeURIComponent(q));
    if (!Array.isArray(lista)) lista = [];
    let c = lista.filter(x => x && x.image);
    const exactos = c.filter(x => norm_(x.name) === norm_(nombre));
    if (exactos.length) c = exactos;
    if (isNaN(num)) { if (c.length === 1) return c[0].image + '/high.webp'; continue; }
    c = c.filter(x => parseInt(String(x.localId).replace(/\D/g, ''), 10) === num);
    if (c.length) { cands = c; break; }
    Utilities.sleep(100);
  }
  if (!cands.length) return '';
  if (cands.length > 1) {
    const puntaje = c => {
      Utilities.sleep(100);
      const d = json_('https://api.tcgdex.net/v2/en/cards/' + encodeURIComponent(c.id));
      if (!d || !d.set) return 0;
      let p = 0;
      const sn = norm_(d.set.name);
      if (exp && (sn === exp || sn.indexOf(exp) >= 0 || exp.indexOf(sn) >= 0)) p += 2;
      if (!isNaN(total) && d.set.cardCount && d.set.cardCount.official === total) p += 1;
      return p;
    };
    cands = cands.slice(0, 8).map(c => ({ c: c, p: puntaje(c) })).sort((a, b) => b.p - a.p).map(x => x.c);
  }
  return cands[0].image + '/high.webp';
}

/* ---------- Sellados: TCGplayer vía TCGCSV ---------- */
const TIPOS = {
  'elite trainer box': ['elite trainer box'],
  'booster box': ['booster box', 'booster display'],
  'booster bundle': ['booster bundle'],
  'sobre': ['booster pack', 'sleeved booster'],
  'coleccion especial': ['collection'],
  'lata': ['tin'],
};
const IGNORAR = ['espanol', 'ingles', 'japones', 'pokemon', 'tcg', 'de', 'la', 'el', 'en', 'the', 'and', 'y'];

function buscarSellado_(fila, col) {
  let nombre = norm_(fila[col.nombre]).replace(/\betb\b/g, 'elite trainer box');
  const exp = col.expansion >= 0 ? norm_(fila[col.expansion]) : '';
  const tipo = col.tipo >= 0 ? norm_(fila[col.tipo]) : '';
  const claves = TIPOS[tipo] || [];

  const grupos = gruposTCG_();
  let gs = exp ? grupos.filter(g => sinPrefijo_(g.n) === exp) : [];
  if (!gs.length && exp) gs = grupos.filter(g => norm_(g.n).indexOf(exp) >= 0);
  if (!gs.length) gs = grupos.filter(g => { const s = sinPrefijo_(g.n); return s.length > 3 && nombre.indexOf(s) >= 0; });
  if (!gs.length) return '';

  const palabras = nombre.split(' ').filter(w => w.length > 1 && IGNORAR.indexOf(w) < 0);
  let mejor = null, mejorP = -99;
  for (const g of gs.slice(0, 3)) {
    for (const p of productosTCG_(g.i)) {
      const pn = norm_(p[0]);
      let pts = 0;
      if (claves.some(k => pn.indexOf(k) >= 0)) pts += 5;
      // Variantes que no son el producto normal: se descartan salvo que el nombre las pida
      ['case', 'display', 'half', 'code card', 'pokemon center', 'bundle of', 'set of', 'art bundle', 'blister', 'exclusive'].forEach(m => {
        if (pn.indexOf(m) >= 0 && nombre.indexOf(m) < 0 && !(m === 'display' && tipo === 'booster box') && !(m === 'blister' && tipo === 'sobre')) pts -= 6;
      });
      palabras.forEach(w => { if ((' ' + pn + ' ').indexOf(' ' + w + ' ') >= 0) pts += 1; });
      // A igual puntaje, gana el nombre más corto (el producto "normal")
      pts -= pn.split(' ').filter(w => palabras.indexOf(w) < 0 && claves.join(' ').indexOf(w) < 0).length * 0.1;
      if (pts > mejorP) { mejorP = pts; mejor = p; }
    }
  }
  const minimo = claves.length ? 5 : 3;
  if (!mejor || mejorP < minimo) return '';
  return String(mejor[1]).replace('_200w', '_in_1000x1000');
}

function gruposTCG_() {
  const cache = CacheService.getScriptCache();
  const c = cache.get('grupos');
  if (c) return JSON.parse(c);
  const d = json_('https://tcgcsv.com/tcgplayer/3/groups');
  if (!d || !d.results) throw new Error('TCGCSV no responde');
  const lista = d.results.map(g => ({ i: g.groupId, n: g.name }));
  try { cache.put('grupos', JSON.stringify(lista), 21600); } catch (e) {}
  return lista;
}

function productosTCG_(groupId) {
  const cache = CacheService.getScriptCache();
  const c = cache.get('p' + groupId);
  if (c) return JSON.parse(c);
  Utilities.sleep(150);
  const d = json_('https://tcgcsv.com/tcgplayer/3/' + groupId + '/products');
  if (!d || !d.results) throw new Error('TCGCSV no responde');
  // Solo productos sellados (las cartas traen "Number")
  const lista = d.results
    .filter(p => p.imageUrl && !(p.extendedData || []).some(e => e.name === 'Number'))
    .map(p => [p.name, p.imageUrl]);
  try { cache.put('p' + groupId, JSON.stringify(lista), 21600); } catch (e) {}
  return lista;
}

/* ---------- Utilidades ---------- */
function json_(url) {
  const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': UA } });
  const code = r.getResponseCode();
  if (code === 404) return null;
  if (code !== 200) throw new Error('HTTP ' + code);
  return JSON.parse(r.getContentText());
}

// Las carpetas se recuerdan por su ID, así funcionan igual para todas las cuentas que administran la tienda
function carpetaPorNombre_(nombre, clave) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(clave);
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const it = DriveApp.getFoldersByName(nombre);
  const f = it.hasNext() ? it.next() : DriveApp.createFolder(nombre);
  props.setProperty(clave, f.getId());
  return f;
}

function carpeta_() {
  return carpetaPorNombre_(CARPETA, 'CARPETA_FOTOS_ID');
}

function fotosPropias_() {
  const mapa = {};
  const archivos = carpeta_().getFiles();
  while (archivos.hasNext()) {
    const f = archivos.next();
    if (String(f.getMimeType()).indexOf('image/') !== 0) continue;
    mapa[norm_(f.getName().replace(/\.[^.]+$/, ''))] = f.getId();
  }
  return mapa;
}

function compartir_(id) {
  try { DriveApp.getFileById(id).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
}

function esAutomatica_(url) {
  return /assets\.tcgdex\.net|tcgplayer-cdn\.tcgplayer\.com/.test(url);
}

function columnas_(cabecera) {
  const h = cabecera.map(x => norm_(String(x).replace(/\(.*?\)/g, '')));
  const buscar = k => h.findIndex(x => x.indexOf(k) === 0);
  return { nombre: buscar('nombre'), numero: buscar('numero'), expansion: buscar('expansion'), tipo: buscar('tipo'), foto: buscar('foto') };
}

function firma_(fila, col) {
  const txt = [col.nombre, col.numero, col.expansion, col.tipo].map(i => i >= 0 ? norm_(fila[i]) : '').join('|');
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, txt);
  return Utilities.base64Encode(bytes).replace(/[^A-Za-z0-9]/g, '').slice(0, 8);
}

function sinPrefijo_(nombreGrupo) {
  const s = String(nombreGrupo);
  return norm_(s.indexOf(':') >= 0 ? s.slice(s.indexOf(':') + 1) : s);
}

function norm_(s) {
  return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase()
    .replace(/&/g, ' and ').replace(/[^a-z0-9]+/g, ' ').trim();
}

function borrarTriggers_() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'completarFotos') ScriptApp.deleteTrigger(t); });
}

/* =====================================================================
 * App de inventario para el celular (aplicación web privada)
 * Se abre con el link de la implementación. Solo la cuenta autorizada puede usarla.
 * ===================================================================== */
const LISTAS = {
  idioma: ['Español', 'Inglés', 'Japonés', 'Otro'],
  condicion: ['Near Mint (NM)', 'Lightly Played (LP)', 'Moderately Played (MP)', 'Heavily Played (HP)', 'Dañada (DMG)'],
  tipo: ['Elite Trainer Box', 'Booster Box', 'Booster Bundle', 'Sobre', 'Colección especial', 'Lata', 'Otro']
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('app')
    .setTitle('I² Inventario')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setFaviconUrl('https://i2aconcagua.github.io/icon.png');
}

function appInicio() {
  return { listas: LISTAS, productos: appProductos_() };
}

function appProductos_() {
  const ss = SpreadsheetApp.getActive();
  const out = [];
  HOJAS.forEach(h => {
    const sh = ss.getSheetByName(h);
    if (!sh) return;
    const d = sh.getDataRange().getDisplayValues();
    if (d.length < 2) return;
    const c = colsTodas_(d[0]);
    const v = (f, k) => c[k] >= 0 ? String(f[c[k]] || '').trim() : '';
    for (let r = 1; r < d.length; r++) {
      const f = d[r];
      const nombre = v(f, 'nombre');
      if (!nombre) continue;
      out.push({
        hoja: h, fila: r + 1, nombre: nombre, expansion: v(f, 'expansion'), numero: v(f, 'numero'), tipo: v(f, 'tipo'),
        idioma: v(f, 'idioma'), condicion: v(f, 'condicion'), precio: numero_(v(f, 'precio')), stock: numero_(v(f, 'stock')),
        visible: !/^no$/i.test(v(f, 'visible')), destacado: /^s/i.test(v(f, 'destacado')), foto: v(f, 'foto')
      });
    }
  });
  return out;
}

function appBuscarCartas(q) {
  q = String(q || '').trim();
  if (q.length < 2) return [];
  const lista = json_('https://api.tcgdex.net/v2/en/cards?name=' + encodeURIComponent(q)) || [];
  return lista.filter(c => c && c.image).slice(0, 150).map(c => ({ id: c.id, nombre: c.name, num: c.localId, img: c.image }));
}

// Colecciones (sets) para agregar cartas eligiendo primero la colección. Lo más nuevo primero.
function appSets() {
  const cache = CacheService.getScriptCache();
  const c = cache.get('sets');
  if (c) return JSON.parse(c);
  const d = json_('https://api.tcgdex.net/v2/en/sets') || [];
  const lista = d.map(x => ({ id: x.id, nombre: x.name, total: x.cardCount ? (x.cardCount.official || x.cardCount.total || '') : '' })).reverse();
  try { cache.put('sets', JSON.stringify(lista), 21600); } catch (e) {}
  return lista;
}

function appSetCartas(id) {
  const d = json_('https://api.tcgdex.net/v2/en/sets/' + encodeURIComponent(id));
  if (!d || !d.cards) throw new Error('No encontré esa colección. Intenta de nuevo.');
  return {
    nombre: d.name, total: d.cardCount ? (d.cardCount.official || d.cardCount.total || '') : '',
    cartas: d.cards.map(c => ({ id: c.id, nombre: c.name, num: c.localId, img: c.image || '' }))
  };
}

function appCarta(id) {
  const d = json_('https://api.tcgdex.net/v2/en/cards/' + encodeURIComponent(id));
  if (!d) throw new Error('No encontré esa carta. Intenta de nuevo.');
  const total = d.set && d.set.cardCount ? (d.set.cardCount.official || d.set.cardCount.total || '') : '';
  return {
    nombre: d.name || '', expansion: d.set ? d.set.name : '', numero: String(d.localId || '') + (total ? '/' + total : ''),
    rareza: d.rarity || '', img: d.image ? d.image + '/high.webp' : ''
  };
}

function appGuardar(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(p.hoja);
    if (!sh) throw new Error('No existe la pestaña ' + p.hoja);
    asegurarIngreso_(sh);
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const c = colsTodas_(head);
    const nombre = String(p.nombre || '').trim();
    if (!nombre) throw new Error('Falta el nombre del producto.');
    const fila = new Array(head.length).fill('');
    const set = (k, val) => { if (c[k] >= 0) fila[c[k]] = val; };
    set('visible', 'Sí'); set('destacado', p.destacado ? 'Sí' : 'No'); set('nombre', nombre);
    set('expansion', p.expansion || ''); set('numero', p.numero || ''); set('rareza', p.rareza || '');
    set('idioma', p.idioma || ''); set('condicion', p.condicion || ''); set('tipo', p.tipo || '');
    set('precio', numero_(p.precio)); set('stock', numero_(p.stock)); set('descripcion', p.descripcion || '');
    set('ingreso', hoy_());

    let nota = '';
    if (p.fotoBase64) {
      const f = carpeta_().createFile(Utilities.newBlob(Utilities.base64Decode(p.fotoBase64), 'image/jpeg', nombre + '.jpg'));
      compartir_(f.getId());
      set('foto', 'https://drive.google.com/file/d/' + f.getId() + '/view');
      nota = 'Foto propia (carpeta "' + CARPETA + '").';
    }
    const r = sh.getLastRow() + 1;
    if (c.numero >= 0) sh.getRange(r, c.numero + 1).setNumberFormat('@'); // que "12/30" no se convierta en fecha
    sh.getRange(r, 1, 1, fila.length).setValues([fila]);

    if (c.foto >= 0) {
      if (nota) {
        sh.getRange(r, c.foto + 1).setNote(nota);
      } else {
        let url = p.foto || '';
        try { if (!url) url = p.hoja === 'Singles' ? buscarCarta_(fila, c) : buscarSellado_(fila, c); } catch (e) { url = ''; }
        if (url) {
          sh.getRange(r, c.foto + 1).setValue(url).setNote('Foto automática (' + (p.hoja === 'Singles' ? 'TCGdex' : 'TCGplayer') +
            '). Para usar una propia, súbela a la carpeta "' + CARPETA + '" con el nombre: ' + nombre + ' [' + firma_(fila, c) + ']');
        }
      }
    }
    marcarActualizacion_();
    return { ok: true, fila: r };
  } finally {
    lock.releaseLock();
  }
}

function appActualizar(hoja, fila, nombre, cambios) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(hoja);
    const d = sh.getDataRange().getValues();
    const c = colsTodas_(d[0]);
    let r = fila - 1;
    if (!d[r] || String(d[r][c.nombre]).trim() !== nombre) {
      r = d.findIndex((f, i) => i > 0 && String(f[c.nombre]).trim() === nombre);
      if (r < 1) throw new Error('No encontré "' + nombre + '". Puede que lo hayan borrado: recarga la app.');
    }
    if ('stock' in cambios && c.stock >= 0) sh.getRange(r + 1, c.stock + 1).setValue(numero_(cambios.stock));
    if ('precio' in cambios && c.precio >= 0) sh.getRange(r + 1, c.precio + 1).setValue(numero_(cambios.precio));
    if ('visible' in cambios && c.visible >= 0) sh.getRange(r + 1, c.visible + 1).setValue(cambios.visible ? 'Sí' : 'No');
    if ('destacado' in cambios && c.destacado >= 0) sh.getRange(r + 1, c.destacado + 1).setValue(cambios.destacado ? 'Sí' : 'No');
    marcarActualizacion_();
    return { fila: r + 1 };
  } finally {
    lock.releaseLock();
  }
}

// Elimina para siempre uno o varios productos (las filas de la planilla). items: [{hoja, fila, nombre}]
function appEliminar(items) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const porHoja = {};
    (items || []).forEach(it => { (porHoja[it.hoja] = porHoja[it.hoja] || []).push(it); });
    let n = 0;
    Object.keys(porHoja).forEach(h => {
      if (HOJAS.indexOf(h) < 0) return;
      const sh = ss.getSheetByName(h);
      if (!sh) return;
      const d = sh.getDataRange().getValues();
      const c = colsTodas_(d[0]);
      const filas = [];
      porHoja[h].forEach(it => {
        let r = it.fila - 1;
        if (!d[r] || String(d[r][c.nombre]).trim() !== it.nombre || filas.indexOf(r + 1) >= 0) {
          r = d.findIndex((f, i) => i > 0 && String(f[c.nombre]).trim() === it.nombre && filas.indexOf(i + 1) < 0);
        }
        if (r >= 1) filas.push(r + 1);
      });
      filas.sort((a, b) => b - a).forEach(f => { sh.deleteRow(f); n++; });
    });
    if (n) marcarActualizacion_();
    return { eliminados: n };
  } finally {
    lock.releaseLock();
  }
}

function colsTodas_(cabecera) {
  const h = cabecera.map(x => norm_(String(x).replace(/\(.*?\)/g, '')));
  const out = {};
  ['visible', 'destacado', 'nombre', 'expansion', 'numero', 'rareza', 'idioma', 'condicion', 'precio', 'stock', 'foto', 'descripcion', 'tipo', 'ingreso']
    .forEach(k => { out[k] = h.findIndex(x => x.indexOf(k) === 0); });
  return out;
}

function numero_(v) {
  const d = String(v == null ? '' : v).replace(/[^\d]/g, '');
  return d ? Math.max(0, parseInt(d, 10)) : 0;
}

/* ---------- Fecha de ingreso ---------- */
function hoy_() {
  return Utilities.formatDate(new Date(), 'America/Santiago', 'yyyy-MM-dd');
}

function asegurarIngreso_(sh) {
  const ultima = sh.getLastColumn();
  const head = sh.getRange(1, 1, 1, ultima).getValues()[0];
  const i = head.findIndex(x => norm_(x).indexOf('ingreso') === 0);
  if (i >= 0) return i;
  sh.getRange(1, ultima).copyTo(sh.getRange(1, ultima + 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  sh.getRange(1, ultima + 1).setValue('Ingreso');
  sh.getRange(2, ultima + 1, Math.max(1, sh.getMaxRows() - 1), 1).setNumberFormat('@');
  return ultima;
}

/* ---------- Respaldo semanal ---------- */
const CARPETA_RESPALDOS = 'Respaldos tienda';

function activarRespaldo() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'respaldoSemanal') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('respaldoSemanal').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(4).create();
  respaldoSemanal();
  SpreadsheetApp.getUi().alert('Listo. Cada lunes se guardará una copia del inventario en la carpeta "' + CARPETA_RESPALDOS +
    '" de tu Drive. Se conservan las últimas 8 copias (2 meses).');
}

function respaldoAhora() {
  respaldoSemanal();
  SpreadsheetApp.getActive().toast('Copia guardada en la carpeta "' + CARPETA_RESPALDOS + '".', 'Respaldo', 6);
}

function respaldoSemanal() {
  const ss = SpreadsheetApp.getActive();
  const destino = carpetaPorNombre_(CARPETA_RESPALDOS, 'CARPETA_RESPALDOS_ID');
  DriveApp.getFileById(ss.getId()).makeCopy('Respaldo inventario ' + hoy_(), destino);
  const copias = [];
  const archivos = destino.getFiles();
  while (archivos.hasNext()) {
    const f = archivos.next();
    if (f.getName().indexOf('Respaldo inventario ') === 0) copias.push(f);
  }
  copias.sort((a, b) => b.getDateCreated() - a.getDateCreated()).slice(8).forEach(f => f.setTrashed(true));
}

/* ---------- Última actualización (la página muestra "Actualizado hace X") ---------- */
function marcarActualizacion_() {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheets().filter(x => norm_(x.getName()).indexOf('configuracion') === 0)[0];
    if (!sh) return;
    const valor = Utilities.formatDate(new Date(), 'America/Santiago', "yyyy-MM-dd'T'HH:mm:ssXXX");
    const col = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), 1).getValues().map(r => norm_(r[0]));
    let fila = col.findIndex(x => x.indexOf('ultima actualizacion') === 0) + 1;
    if (!fila) { fila = sh.getLastRow() + 1; sh.getRange(fila, 1, 1, 3).setValues([['Última actualización', '', 'Se llena sola: no editar']]); }
    sh.getRange(fila, 2).setNumberFormat('@').setValue(valor);
  } catch (e) {}
}

// Se ejecuta sola cuando alguien edita la planilla a mano
function onEdit(e) {
  try { if (e && e.range && HOJAS.indexOf(e.range.getSheet().getName()) >= 0) marcarActualizacion_(); } catch (err) {}
}
