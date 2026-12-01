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

function carpeta_() {
  const it = DriveApp.getFoldersByName(CARPETA);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA);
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
