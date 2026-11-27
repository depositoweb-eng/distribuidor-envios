/**
 * NEW GARDEN · CENTRO DE DESPACHO — backend (Google Apps Script)
 * ---------------------------------------------------------------
 * Un solo script para:
 *   · Reparto compartido entre PCs y celulares (qué pedido va con Hugo / Rueddo)
 *   · Registro de escaneos (el número exacto de lo que sale con cada logística)
 *   · Shipping en Magento al escanear (con MODO prueba para no tocar pedidos reales)
 *
 * CONFIGURACIÓN (Proyecto → Configuración → Propiedades del script):
 *   CLAVE            clave que pide la app la primera vez (obligatoria; inventala vos)
 *   MAGENTO_URL      ej: https://www.newgarden.com.ar   (sin / al final)
 *   MAGENTO_TOKEN    Access Token de la Integración de Magento
 *   MODO             prueba  |  real     (arranca en prueba: no escribe nada en Magento)
 *   NOTIFICAR        0 | 1   (1 = Magento le manda el mail de "pedido enviado" al cliente)
 *   DIAS_ENVIOS      cuántos días hacia atrás buscar pedidos de Andreani/HOP (default 20)
 *   ESTADOS_PENDIENTES  estados de Magento que cuentan como "listo para despachar" para
 *                    Andreani/HOP, separados por coma (default: preparando). Para ver los
 *                    códigos exactos: Ejecutar → probarMagento.
 *
 * Las hojas del Sheet se crean solas la primera vez: Estado, Escaneos, Contadores.
 */

const TZ = 'America/Argentina/Buenos_Aires';
const HOJAS = {
  Estado:     ['tracking','asignacion','procesado','bultos','jornada','destinatario','cp','localidad','zona','actualizado'],
  Escaneos:   ['id','clave','fecha','hora','logistica','codigo','venta','tracking','chofer','bulto','magento','detalle','dispositivo','anulado'],
  Contadores: ['logistica','fecha','numero'],
};

/* ───────────── utilidades ───────────── */
const P = () => PropertiesService.getScriptProperties().getProperties();
const hoy = () => Utilities.formatDate(new Date(), TZ, 'dd-MM-yyyy');
const ahora = () => Utilities.formatDate(new Date(), TZ, 'HH:mm:ss');
const trkKey = t => String(t || '').replace(/^0+/, '').replace(/-\d+$/, '').trim() || String(t || '');
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function hoja(nombre) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1, 1, HOJAS[nombre].length).setValues([HOJAS[nombre]]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:Z').setNumberFormat('@');   // todo como texto: no perder ceros ni fechas
  }
  return sh;
}
function filas(nombre) {
  const sh = hoja(nombre), n = sh.getLastRow();
  if (n < 2) return [];
  const cols = HOJAS[nombre];
  return sh.getRange(2, 1, n - 1, cols.length).getValues()
    .map((r, i) => { const o = { _fila: i + 2 }; cols.forEach((c, j) => o[c] = r[j]); return o; });
}
function aFila(nombre, o) { return HOJAS[nombre].map(c => o[c] == null ? '' : String(o[c])); }

function conLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function dentroDeDias(fecha, dias) {
  const m = String(fecha).match(/^(\d{2})-(\d{2})-(\d{4})$/); if (!m) return false;
  const d = new Date(+m[3], +m[2] - 1, +m[1]);
  return (Date.now() - d.getTime()) / 864e5 <= dias;
}

/* ───────────── entrada HTTP ───────────── */
function doGet(e) { return manejar(e.parameter || {}); }
function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out({ ok: false, error: 'JSON inválido' }); }
  return manejar(body);
}
function manejar(req) {
  try {
    const cfg = P();
    if (!cfg.CLAVE) return out({ ok: false, error: 'Falta configurar CLAVE en las propiedades del script' });
    if (String(req.clave || '') !== cfg.CLAVE) return out({ ok: false, error: 'clave', mensaje: 'Clave incorrecta' });
    const a = req.action;
    if (a === 'ping')    return out({ ok: true, modo: modo(), magento: !!(cfg.MAGENTO_URL && cfg.MAGENTO_TOKEN), hoy: hoy() });
    if (a === 'load')    return out(cargar());
    if (a === 'reparto') return out(conLock(() => guardarReparto(req.items || [], false)));
    if (a === 'upsert')  return out(conLock(() => guardarReparto(req.items || [], true)));
    if (a === 'setNum')  return out(conLock(() => setNum(req.logistica, req.fecha, req.numero)));
    if (a === 'scans')   return out(escaneosDe(req.desde || hoy(), req.hasta || req.desde || hoy()));
    if (a === 'scan')    return out(escanear(req));
    if (a === 'despachar') return out(despacharLote(req.items || [], req.dispositivo));
    if (a === 'pendientesMagento') return out(pendientesMagento(!!req.forzar));
    if (a === 'anular')  return out(conLock(() => anular(req.id)));
    if (a === 'mes')     return out(resumenMes(req.mes));   // mes = "11-2026"
    return out({ ok: false, error: 'Acción desconocida: ' + a });
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  }
}
const modo = () => (String(P().MODO || 'prueba').toLowerCase() === 'real' ? 'real' : 'prueba');

/* ───────────── reparto ───────────── */
function cargar() {
  const estado = filas('Estado').filter(r => dentroDeDias(r.jornada, 10) || !r.jornada)
    .map(r => ({ tracking: r.tracking, asignacion: r.asignacion, procesado: r.procesado, bultos: r.bultos,
                 jornada: r.jornada, destinatario: r.destinatario, cp: r.cp, localidad: r.localidad, zona: r.zona }));
  const contadores = {};
  filas('Contadores').forEach(r => { (contadores[r.logistica] = contadores[r.logistica] || {})[r.fecha] = Number(r.numero) || 0; });
  return { ok: true, estado, contadores, modo: modo(), hoy: hoy() };
}
/**
 * forzar=false → viene de cargar el CSV: completa datos, y la asignación SOLO si no había una
 *                (así una PC no pisa lo que la otra cambió a mano).
 * forzar=true  → cambio explícito (asignación a mano, procesado, bultos): pisa.
 */
function guardarReparto(items, forzar) {
  const sh = hoja('Estado'), cols = HOJAS.Estado;
  const actuales = filas('Estado'), idx = {};
  actuales.forEach(r => idx[trkKey(r.tracking)] = r);
  const nuevas = [], stamp = hoy() + ' ' + ahora();
  items.forEach(it => {
    const k = trkKey(it.tracking); if (!k) return;
    const prev = idx[k];
    if (prev) {
      const o = Object.assign({}, prev);
      ['destinatario', 'cp', 'localidad', 'zona'].forEach(c => { if (it[c]) o[c] = it[c]; });
      if (it.asignacion !== undefined && (forzar || !prev.asignacion)) o.asignacion = it.asignacion;
      if (it.procesado !== undefined) {
        const p = it.procesado === true || it.procesado === 1 || it.procesado === '1';
        o.procesado = forzar ? (p ? 1 : 0) : (p || String(prev.procesado) === '1' ? 1 : 0);
      }
      if (it.bultos !== undefined && (forzar || !prev.bultos)) o.bultos = it.bultos;
      if (!o.jornada) o.jornada = it.jornada || hoy();
      o.actualizado = stamp;
      sh.getRange(prev._fila, 1, 1, cols.length).setValues([aFila('Estado', o)]);
    } else {
      const o = { tracking: k, asignacion: it.asignacion || '', procesado: it.procesado ? 1 : 0,
                  bultos: it.bultos || 1, jornada: it.jornada || hoy(), destinatario: it.destinatario || '',
                  cp: it.cp || '', localidad: it.localidad || '', zona: it.zona || '', actualizado: stamp };
      nuevas.push(aFila('Estado', o)); idx[k] = o;
    }
  });
  if (nuevas.length) sh.getRange(sh.getLastRow() + 1, 1, nuevas.length, cols.length).setValues(nuevas);
  return { ok: true, nuevos: nuevas.length };
}
function setNum(logistica, fecha, numero) {
  const sh = hoja('Contadores');
  const f = filas('Contadores').find(r => r.logistica === logistica && r.fecha === fecha);
  if (f) sh.getRange(f._fila, 3).setValue(String(numero));
  else sh.appendRow([logistica, fecha, String(numero)]);
  return { ok: true };
}

/* ───────────── escaneos ───────────── */
function escaneosDe(desde, hasta) {
  const d = fechaNum(desde), h = fechaNum(hasta);
  const items = filas('Escaneos').filter(r => { const n = fechaNum(r.fecha); return n >= d && n <= h; })
    .map(r => { delete r._fila; return r; });
  return { ok: true, items };
}
function fechaNum(f) { const m = String(f).match(/^(\d{2})-(\d{2})-(\d{4})$/); return m ? +(m[3] + m[2] + m[1]) : 0; }

/**
 * req: { logistica: lightdata|andreani|hop, venta, tracking, codigo, chofer, dispositivo, bultos, forzar }
 * Devuelve { ok, estado, mensaje, id, ... }
 *   estado: nuevo | duplicado | necesita_venta | error
 *   magento: enviado | confirmado | ya_enviado | prueba | sin_magento | no_encontrado | error
 */
function escanear(req) {
  const log = String(req.logistica || '');
  if (!['lightdata', 'andreani', 'hop'].includes(log)) return { ok: false, error: 'Logística desconocida' };
  const venta = trkKey(req.venta || ''), tracking = String(req.tracking || '').trim();
  const clave = log === 'lightdata' ? 'LD:' + venta : log.toUpperCase().slice(0, 3) + ':' + (tracking || 'V' + venta);
  const bultosTot = Math.max(1, Number(req.bultos) || 1);

  // 1) ¿ya se escaneó? (con lock, para que dos celulares no lo cuenten dos veces)
  const previo = conLock(() => {
    const prev = filas('Escaneos').filter(r => r.clave === clave && String(r.anulado) !== '1');
    if (prev.length >= bultosTot && !req.forzar) return { dup: prev[prev.length - 1] };
    const id = Utilities.getUuid().slice(0, 8);
    const fila = { id, clave, fecha: hoy(), hora: ahora(), logistica: log, codigo: String(req.codigo || '').slice(0, 300),
                   venta, tracking, chofer: req.chofer || '', bulto: (prev.length + 1) + '/' + bultosTot,
                   magento: 'pendiente', detalle: '', dispositivo: req.dispositivo || '', anulado: '' };
    hoja('Escaneos').appendRow(aFila('Escaneos', fila));
    return { id, fila: hoja('Escaneos').getLastRow(), bulto: prev.length + 1, yaEnviadoAntes: prev.length > 0 };
  });
  if (previo.dup) {
    return { ok: true, estado: 'duplicado', mensaje: `Ya escaneado el ${previo.dup.fecha} a las ${previo.dup.hora}`,
             magento: previo.dup.magento, venta: previo.dup.venta, chofer: previo.dup.chofer };
  }

  // 2) Magento (solo en el primer bulto de cada pedido)
  let mg = { magento: 'ya_enviado', detalle: 'Bulto ' + previo.bulto + ' — el envío se hizo con el primero' };
  if (!previo.yaEnviadoAntes) {
    try { mg = magentoDespachar(log, venta, tracking, req.chofer); }
    catch (err) { mg = { magento: 'error', detalle: String(err.message || err).slice(0, 250) }; }
  }
  if (mg.magento === 'necesita_venta' || mg.magento === 'error' || mg.magento === 'no_encontrado') {
    // no se cuenta como despachado: borra la fila provisoria y el pedido sigue pendiente para reintentar
    conLock(() => {
      const sh = hoja('Escaneos');
      const ids = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 1).getValues().map(r => r[0]);
      const i = ids.indexOf(previo.id); if (i >= 0) sh.deleteRow(i + 2);
    });
    return { ok: true, estado: mg.magento === 'necesita_venta' ? 'necesita_venta' : 'error', magento: mg.magento, mensaje: mg.detalle };
  }
  const sh = hoja('Escaneos');
  const cols = HOJAS.Escaneos;
  conLock(() => {
    // la fila pudo moverse si otro borró antes: se busca por id
    const ids = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 1).getValues().map(r => r[0]);
    const i = ids.indexOf(previo.id); if (i < 0) return;
    sh.getRange(i + 2, cols.indexOf('magento') + 1, 1, 2).setValues([[mg.magento, mg.detalle || '']]);
    if (mg.venta && !venta) sh.getRange(i + 2, cols.indexOf('venta') + 1).setValue(mg.venta);
  });
  return { ok: true, estado: 'nuevo', id: previo.id, bulto: previo.bulto + '/' + bultosTot,
           magento: mg.magento, mensaje: mg.detalle || '', venta: mg.venta || venta };
}
function anular(id) {
  const sh = hoja('Escaneos'), cols = HOJAS.Escaneos;
  const r = filas('Escaneos').find(x => x.id === id);
  if (!r) return { ok: false, error: 'No encontré ese escaneo' };
  sh.getRange(r._fila, cols.indexOf('anulado') + 1).setValue('1');
  return { ok: true, aviso: r.magento === 'enviado' ? 'Ojo: en Magento el envío ya quedó creado. Si fue un error, anulalo a mano en el pedido.' : '' };
}
function resumenMes(mes) {
  const [m, a] = String(mes || Utilities.formatDate(new Date(), TZ, 'MM-yyyy')).split('-');
  const items = filas('Escaneos').filter(r => String(r.fecha).slice(3) === m + '-' + a && String(r.anulado) !== '1');
  const porDia = {}, tot = {};
  items.forEach(r => {
    const k = r.logistica === 'lightdata' ? (r.chofer || 'sin chofer') : r.logistica;
    // un pedido con varios bultos cuenta una vez
    if (r.bulto && !/^1\//.test(r.bulto)) return;
    (porDia[r.fecha] = porDia[r.fecha] || {})[k] = (porDia[r.fecha][k] || 0) + 1;
    tot[k] = (tot[k] || 0) + 1;
  });
  return { ok: true, mes: m + '-' + a, porDia, totales: tot };
}

/* ───────────── Magento ───────────── */
function mg(method, path, body) {
  const cfg = P();
  const url = cfg.MAGENTO_URL.replace(/\/+$/, '') + '/rest/V1' + path;
  const opt = { method, muteHttpExceptions: true, contentType: 'application/json',
                headers: { Authorization: 'Bearer ' + cfg.MAGENTO_TOKEN } };
  if (body) opt.payload = JSON.stringify(body);
  const res = UrlFetchApp.fetch(url, opt), code = res.getResponseCode(), txt = res.getContentText();
  let j = null; try { j = JSON.parse(txt); } catch (e) {}
  if (code >= 300) {
    let msg = j && j.message ? j.message : txt.slice(0, 200);
    if (j && j.parameters) Object.entries(j.parameters).forEach(([k, v]) => msg = msg.replace('%' + k, v));
    throw new Error('Magento ' + code + ': ' + msg);
  }
  return j;
}
const qs = o => Object.entries(o).map(([k, v]) => encodeURIComponent(k) + '=' + encodeURIComponent(v)).join('&');

function buscarPedido(venta) {
  const cands = [...new Set([venta, venta.padStart(9, '0')])].join(',');
  const r = mg('get', '/orders?' + qs({
    'searchCriteria[filter_groups][0][filters][0][field]': 'increment_id',
    'searchCriteria[filter_groups][0][filters][0][value]': cands,
    'searchCriteria[filter_groups][0][filters][0][condition_type]': 'in',
    'fields': 'items[entity_id,increment_id,state,status]'
  }));
  return (r && r.items && r.items[0]) || null;
}
function envioDelPedido(orderId) {
  const r = mg('get', '/shipments?' + qs({
    'searchCriteria[filter_groups][0][filters][0][field]': 'order_id',
    'searchCriteria[filter_groups][0][filters][0][value]': orderId,
    'fields': 'items[entity_id,tracks[track_number,title]]'
  }));
  return (r && r.items && r.items[0]) || null;
}
/** Mapa tracking → order_id de los envíos recientes (Andreani/HOP los crea Magento al generar la etiqueta). */
function mapaTrackings(forzar) {
  const cache = CacheService.getScriptCache();
  if (!forzar) { const c = cache.get('mapaTrk'); if (c) return JSON.parse(c); }
  const dias = Number(P().DIAS_ENVIOS) || 20;
  const desde = Utilities.formatDate(new Date(Date.now() - dias * 864e5), 'UTC', 'yyyy-MM-dd HH:mm:ss');
  const mapa = {};
  for (let pag = 1; pag <= 20; pag++) {
    const r = mg('get', '/shipments?' + qs({
      'searchCriteria[filter_groups][0][filters][0][field]': 'created_at',
      'searchCriteria[filter_groups][0][filters][0][value]': desde,
      'searchCriteria[filter_groups][0][filters][0][condition_type]': 'gteq',
      'searchCriteria[pageSize]': 300, 'searchCriteria[currentPage]': pag,
      'fields': 'items[order_id,tracks[track_number]],total_count'
    }));
    (r.items || []).forEach(s => (s.tracks || []).forEach(t => { if (t.track_number) mapa[String(t.track_number).trim()] = s.order_id; }));
    if (!r.items || r.items.length < 300 || pag * 300 >= (r.total_count || 0)) break;
  }
  try { cache.put('mapaTrk', JSON.stringify(mapa), 300); } catch (e) {}
  return mapa;
}
function comentar(orderId, texto) {
  mg('post', '/orders/' + orderId + '/comments', {
    statusHistory: { comment: texto, is_customer_notified: 0, is_visible_on_front: 0, parent_id: orderId }
  });
}

function magentoDespachar(log, venta, tracking, chofer) {
  const cfg = P();
  if (!cfg.MAGENTO_URL || !cfg.MAGENTO_TOKEN) return { magento: 'sin_magento', detalle: 'Magento no está conectado: solo se contó' };
  const real = modo() === 'real';
  const nombre = log === 'lightdata' ? (chofer ? chofer[0].toUpperCase() + chofer.slice(1) : 'LightData')
                                     : (log === 'hop' ? 'HOP' : 'Andreani');
  const pie = `Despachado con ${nombre} — escaneo en depósito ${hoy()} ${ahora()}`;

  // Andreani / HOP: el envío ya existe en Magento con su tracking → se busca y se confirma
  if (log !== 'lightdata' && tracking) {
    let mapa = mapaTrackings(false), orderId = mapa[tracking];
    if (!orderId) { mapa = mapaTrackings(true); orderId = mapa[tracking]; }
    if (orderId) {
      const o = mg('get', '/orders/' + orderId + '?fields=increment_id,status');
      if (real) comentar(orderId, pie);
      return { magento: real ? 'confirmado' : 'prueba', venta: trkKey(o.increment_id),
               detalle: real ? `Pedido ${o.increment_id}: ya tenía el envío, se dejó constancia` : `Encontrado: pedido ${o.increment_id} (modo prueba, no se tocó)` };
    }
    if (!venta) return { magento: 'necesita_venta', detalle: 'No encontré ese tracking en Magento. Escaneá o escribí el número de venta de la etiqueta.' };
    // sin envío previo: se crea con el número de venta que cargó el operario
  }

  const pedido = buscarPedido(venta);
  if (!pedido) return { magento: 'no_encontrado', detalle: `No existe el pedido ${venta} en Magento` };
  const env = envioDelPedido(pedido.entity_id);
  if (env) return { magento: 'ya_enviado', venta, detalle: `El pedido ${pedido.increment_id} ya tenía envío en Magento` };
  if (!real) return { magento: 'prueba', venta, detalle: `Pedido ${pedido.increment_id} listo para enviar (${pedido.status}) — modo prueba, no se tocó` };

  const track = log === 'lightdata' ? venta : tracking;
  const body = { notify: String(cfg.NOTIFICAR) === '1', appendComment: true,
                 comment: { comment: pie, is_visible_on_front: 0 } };
  // LightData: tracking = n° de venta. Andreani/HOP: si no hay número de envío, se crea el envío sin tracking.
  if (track) body.tracks = [{ track_number: track, title: nombre, carrier_code: 'custom' }];
  const id = mg('post', '/order/' + pedido.entity_id + '/ship', body);
  return { magento: 'enviado', venta, detalle: `Envío ${id} creado en el pedido ${pedido.increment_id}` };
}

/* ───────────── despacho por lista ───────────── */
/** items: [{logistica, venta, chofer, tracking, bultos}] → hace el shipping de cada uno */
function despacharLote(items, dispositivo) {
  const t0 = Date.now(), res = [];
  for (const it of items) {
    if (Date.now() - t0 > 300000) { res.push({ venta: it.venta, ok: false, error: 'tiempo', pendiente: true }); continue; }
    const r = escanear(Object.assign({}, it, { dispositivo: dispositivo || it.dispositivo || '', bultos: 1 }));
    res.push(Object.assign({ venta: trkKey(it.venta), logistica: it.logistica }, r));
  }
  return { ok: true, items: res };
}
function nombreCliente(o) {
  const a = o.billing_address || {};
  return [o.customer_firstname || a.firstname || '', o.customer_lastname || a.lastname || ''].join(' ').trim();
}
/** Pedidos de Andreani / HOP listos para despachar (por estado y método de envío). */
function pendientesMagento(forzar) {
  const cfg = P();
  if (!cfg.MAGENTO_URL || !cfg.MAGENTO_TOKEN) return { ok: true, items: [], magento: false };
  const cache = CacheService.getScriptCache();
  if (!forzar) { const c = cache.get('pendMg'); if (c) return JSON.parse(c); }
  const estados = String(cfg.ESTADOS_PENDIENTES || 'preparando').split(',').map(x => x.trim()).filter(Boolean).join(',');
  const dias = Number(cfg.DIAS_ENVIOS) || 20;
  const desde = Utilities.formatDate(new Date(Date.now() - dias * 864e5), 'UTC', 'yyyy-MM-dd HH:mm:ss');
  const items = [];
  for (let pag = 1; pag <= 10; pag++) {
    const r = mg('get', '/orders?' + qs({
      'searchCriteria[filter_groups][0][filters][0][field]': 'status',
      'searchCriteria[filter_groups][0][filters][0][value]': estados,
      'searchCriteria[filter_groups][0][filters][0][condition_type]': 'in',
      'searchCriteria[filter_groups][1][filters][0][field]': 'created_at',
      'searchCriteria[filter_groups][1][filters][0][value]': desde,
      'searchCriteria[filter_groups][1][filters][0][condition_type]': 'gteq',
      'searchCriteria[pageSize]': 200, 'searchCriteria[currentPage]': pag,
      'fields': 'items[increment_id,status,created_at,shipping_description,customer_firstname,customer_lastname,billing_address[firstname,lastname,city,postcode]],total_count'
    }));
    (r.items || []).forEach(o => {
      const d = String(o.shipping_description || '');
      const log = /^\s*andreani/i.test(d) ? 'andreani' : /^\s*hop/i.test(d) ? 'hop' : '';
      if (!log) return;
      const a = o.billing_address || {};
      items.push({ venta: trkKey(o.increment_id), logistica: log, destinatario: nombreCliente(o),
                   localidad: a.city || '', cp: a.postcode || '', estado: o.status, creado: o.created_at });
    });
    if (!r.items || r.items.length < 200 || pag * 200 >= (r.total_count || 0)) break;
  }
  const res = { ok: true, items, magento: true, estados };
  try { cache.put('pendMg', JSON.stringify(res), 120); } catch (e) {}
  return res;
}

/** Para probar desde el editor: Ejecutar → probarMagento (mirá el registro).
 *  Muestra los estados (códigos) de los pedidos de los últimos 3 días por método de envío,
 *  para saber qué poner en ESTADOS_PENDIENTES. */
function probarMagento() {
  const desde = Utilities.formatDate(new Date(Date.now() - 3 * 864e5), 'UTC', 'yyyy-MM-dd HH:mm:ss');
  const r = mg('get', '/orders?' + qs({
    'searchCriteria[filter_groups][0][filters][0][field]': 'created_at',
    'searchCriteria[filter_groups][0][filters][0][value]': desde,
    'searchCriteria[filter_groups][0][filters][0][condition_type]': 'gteq',
    'searchCriteria[pageSize]': 300,
    'fields': 'items[increment_id,status,shipping_description],total_count'
  }));
  const tabla = {};
  (r.items || []).forEach(o => {
    const envio = String(o.shipping_description || '').split(' ')[0] || '(sin envío)';
    const k = envio + '  →  estado: ' + o.status;
    tabla[k] = (tabla[k] || 0) + 1;
  });
  Logger.log('Conexión OK. Pedidos de los últimos 3 días: ' + (r.total_count || 0));
  Object.keys(tabla).sort().forEach(k => Logger.log(k + '   (' + tabla[k] + ')'));
  Logger.log('Pendientes Andreani/HOP con ESTADOS_PENDIENTES actual: ' + pendientesMagento(true).items.length);
}
