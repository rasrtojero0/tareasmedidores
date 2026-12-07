// Google Apps Script: pegar en una planilla NUEVA de Google (Extensiones > Apps Script)
const CLAVE_CAMPO = 'cambiar-campo'; // la usan los operarios en la app de calle
const CLAVE_PANEL = 'cambiar-panel'; // la usa quien asigna y controla en el panel
const VERSION = 2;
const T = ['id','medidor','marca','direccion','partido','localidad','zona','tipo','propietario','telefono','prioridad','vto','complemento','lat','lng','operario','estado','resultado','fecha_resp','relevador','obs_resp','lat_resp','lng_resp'];
const R = ['id','fecha','relevador','zona','medidor','direccion','observacion','lat','lng','precision','resultado'];
const U = ['usuario','pin','fecha'];
const NUM = ['lat','lng','lat_resp','lng_resp','precision'];

function hoja_(nombre, cols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let h = ss.getSheetByName(nombre);
  if (!h) {
    h = ss.insertSheet(nombre);
    cols.forEach((c, i) => { if (NUM.indexOf(c) < 0) h.getRange(1, i + 1, h.getMaxRows(), 1).setNumberFormat('@'); });
    h.setFrozenRows(1);
  }
  h.getRange(1, 1, 1, cols.length).setValues([cols]);
  return h;
}
function leer_(h, cols) {
  const n = h.getLastRow();
  if (n < 2) return [];
  return h.getRange(2, 1, n - 1, cols.length).getValues().map(r => Object.fromEntries(cols.map((c, i) => [c, r[i]])));
}
function norm_(s) { return String(s || '').trim().toLowerCase(); }
function out_(o) {
  o.version = VERSION;
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function hash_(pin) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'tm|' + String(pin)));
}
function usuario_(nombre, pin) {
  const h = hash_(pin), n = norm_(nombre);
  const u = leer_(hoja_('Usuarios', U), U).filter(x => norm_(x.usuario) === n && String(x.pin) === h)[0];
  return u ? String(u.usuario) : null;
}
function registrar_(h, nombre, pin) {
  nombre = String(nombre || '').trim().replace(/\s+/g, ' '); pin = String(pin || '').trim();
  if (nombre.length < 2 || nombre.length > 40) return {ok:false, error:'nombre'};
  if (!/^\d{4,8}$/.test(pin)) return {ok:false, error:'pinformato'};
  const ex = leer_(h, U).filter(x => norm_(x.usuario) === norm_(nombre))[0];
  if (ex) return String(ex.pin) === hash_(pin) ? {ok:true, usuario:String(ex.usuario), nuevo:false} : {ok:false, error:'pin'};
  h.appendRow([nombre, hash_(pin), new Date().toISOString()]);
  return {ok:true, usuario:nombre, nuevo:true};
}
function doGet(e) {
  const p = e.parameter;
  if (p.key === CLAVE_PANEL && p.q === 'panel')
    return out_({ok:true, tareas:leer_(hoja_('Tareas', T), T), libres:leer_(hoja_('Relevamientos', R), R),
      usuarios:leer_(hoja_('Usuarios', U), U).map(u => ({usuario:u.usuario, fecha:u.fecha}))});
  if (p.key === CLAVE_CAMPO && p.q === 'tareas') {
    const u = usuario_(p.operario, p.pin);
    if (!u) return out_({ok:false, error:'pin'});
    return out_({ok:true, tareas:leer_(hoja_('Tareas', T), T).filter(t => norm_(t.operario) === norm_(u))});
  }
  return out_({ok:false, error:'clave'});
}
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return out_({ok:false, error:'formato'}); }
  const panel = ['importar','asignar','borrarTareas','borrarLibres','borrarUsuarios'].indexOf(d.accion) >= 0;
  if (d.key !== (panel ? CLAVE_PANEL : CLAVE_CAMPO)) return out_({ok:false, error:'clave'});
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ht = hoja_('Tareas', T), hr = hoja_('Relevamientos', R), hu = hoja_('Usuarios', U);
    if (d.accion === 'importar') return out_(importar_(ht, d.filas || []));
    if (d.accion === 'asignar') return out_(asignar_(ht, d.ids || [], d.operario || ''));
    if (d.accion === 'borrarTareas') return out_({ok:true, borrados:borrar_(ht, d.ids || [])});
    if (d.accion === 'borrarLibres') return out_({ok:true, borrados:borrar_(hr, d.ids || [])});
    if (d.accion === 'borrarUsuarios') return out_({ok:true, borrados:borrar_(hu, d.ids || [])});
    if (d.accion === 'registrar') return out_(registrar_(hu, d.usuario, d.pin));
    const u = usuario_(d.usuario, d.pin);
    if (!u) return out_({ok:false, error:'pin'});
    if (d.accion === 'responder') return out_(responder_(ht, hr, d.items || [], u));
    return out_({ok:false, error:'accion'});
  } catch (err) {
    return out_({ok:false, error:String(err)});
  } finally { lock.releaseLock(); }
}
function importar_(h, filas) {
  const n = h.getLastRow();
  const ids = new Set(n > 1 ? h.getRange(2, 1, n - 1, 1).getValues().flat().map(String) : []);
  const nuevas = []; let omitidas = 0;
  filas.forEach(f => {
    const id = String(f.id || '').trim();
    if (!id || ids.has(id)) { omitidas++; return; }
    ids.add(id); f.id = id; f.estado = 'PENDIENTE';
    nuevas.push(T.map(c => (f[c] === undefined || f[c] === null) ? '' : f[c]));
  });
  if (nuevas.length) h.getRange(n + 1, 1, nuevas.length, T.length).setValues(nuevas);
  return {ok:true, agregadas:nuevas.length, omitidas};
}
function asignar_(h, ids, op) {
  const n = h.getLastRow();
  if (n < 2) return {ok:true, cambiadas:0};
  const col = h.getRange(2, 1, n - 1, 1).getValues().flat().map(String), set = new Set(ids.map(String));
  const rng = h.getRange(2, T.indexOf('operario') + 1, n - 1, 1), vals = rng.getValues();
  let k = 0;
  col.forEach((id, i) => { if (set.has(id)) { vals[i][0] = op; k++; } });
  rng.setValues(vals);
  return {ok:true, cambiadas:k};
}
function borrar_(h, ids) {
  const n = h.getLastRow();
  if (n < 2) return 0;
  const col = h.getRange(2, 1, n - 1, 1).getValues().flat().map(String), set = new Set(ids.map(String));
  let k = 0;
  for (let i = col.length - 1; i >= 0; i--) if (set.has(col[i])) { h.deleteRow(i + 2); k++; }
  return k;
}
function responder_(ht, hr, items, usuario) {
  const nt = ht.getLastRow(), tv = nt > 1 ? ht.getRange(2, 1, nt - 1, T.length).getValues() : [], idx = {};
  tv.forEach((r, i) => idx[String(r[0])] = i);
  const nr = hr.getLastRow(), rv = nr > 1 ? hr.getRange(2, 1, nr - 1, R.length).getValues() : [];
  const conocidos = new Set(rv.map(r => String(r[0]))), porMed = {};
  rv.forEach(r => porMed[String(r[4])] = r[2]);
  const ids = [], nuevas = [], repetidos = [], faltan = [];
  let tocadas = false;
  items.forEach(it => {
    ids.push(it.id); it.relevador = usuario;
    if (it.tipo === 'tarea') {
      const i = idx[String(it.tareaId)];
      if (i === undefined) { faltan.push(it.tareaId); return; }
      const r = tv[i], set = (c, v) => r[T.indexOf(c)] = v;
      set('estado', 'REALIZADA'); set('resultado', it.resultado || ''); set('fecha_resp', it.fecha || '');
      set('relevador', it.relevador || ''); set('obs_resp', it.observacion || '');
      set('lat_resp', it.lat ?? ''); set('lng_resp', it.lng ?? '');
      tocadas = true;
    } else {
      if (conocidos.has(it.id)) return;
      conocidos.add(it.id);
      const m = String(it.medidor);
      if (porMed[m] !== undefined) repetidos.push({medidor:m, relevador:porMed[m]});
      porMed[m] = it.relevador;
      nuevas.push(R.map(c => it[c] ?? ''));
    }
  });
  if (tocadas) ht.getRange(2, 1, tv.length, T.length).setValues(tv);
  if (nuevas.length) hr.getRange(nr + 1, 1, nuevas.length, R.length).setValues(nuevas);
  return {ok:true, ids, repetidos, noEncontradas:faltan};
}
