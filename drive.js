// Respaldo en Google Drive mediante un "Apps Script" propio en la cuenta de Google del usuario.
// Las fotos se guardan primero en el celu y se suben solas cuando hay internet.
const Drive = (() => {
  let busy = false;
  const listeners = new Set();
  let state = { pending: 0, uploading: false, lastError: '', lastOk: null };
  const emit = () => listeners.forEach(f => f(state));

  function scriptCode(token, root) {
    return `// Pharmapp – respaldo en Google Drive, envío por mail y registro de services y problemas en BASE COMUN (versión 9).
// Pegá este código en script.google.com
const TOKEN = '${token}';
const ROOT = '${root || 'Pharmapp'}';

function doGet() { return out({ ok: true, app: 'pharmapp' }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.token !== TOKEN) return out({ ok: false, error: 'token' });
    if (req.action === 'ping') return out({ ok: true, v: 9 });
    if (req.action === 'ocr') return out({ ok: true, texto: ocrTexto(req.fileId ? DriveApp.getFileById(req.fileId).getBlob() : Utilities.newBlob(Utilities.base64Decode(req.data), req.mime || 'image/jpeg', 'remito.jpg')) });
    if (req.action === 'viajes') return out(Object.assign({ ok: true }, leerViajes(req.baseId)));
    if (req.action === 'equipos') return out(Object.assign({ ok: true }, leerResumen(req.baseId, 'Equipos en clientes (para Pharmapp).json')));
    if (req.action === 'historial') return out({ ok: true, filas: leerHistorial(req.baseId) });
    if (req.action === 'indice') return out({ ok: true, equipos: leerIndice(req.baseId) });
    if (req.action === 'registro') return out(Object.assign({ ok: true }, registrarService(req.baseId, req.s)));
    if (req.action === 'anular') return out(Object.assign({ ok: true }, anularService(req.baseId, req.id, req.motivo)));
    if (req.action === 'mail') {
      const att = Utilities.newBlob(Utilities.base64Decode(req.data), req.mime, req.name);
      MailApp.sendEmail({ to: req.to, subject: req.subject, body: req.body, attachments: [att] });
      return out({ ok: true });
    }
    const folder = getFolder(ROOT + '/' + (req.folder || ''));
    if (req.action === 'upload') {
      const old = folder.getFilesByName(req.name);
      while (old.hasNext()) {
        const f = old.next();
        if (!req.overwrite) return out({ ok: true, id: f.getId(), dup: true });
        f.setTrashed(true);
      }
      const blob = Utilities.newBlob(Utilities.base64Decode(req.data), req.mime, req.name);
      const file = folder.createFile(blob);
      return out({ ok: true, id: file.getId(), url: folder.getUrl() });
    }
    return out({ ok: false, error: 'accion' });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Ejecutar una vez desde el editor (▶ Ejecutar) para dar el permiso de mail: te manda un mail de prueba a vos.
function probarMail() {
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Pharmapp: prueba de envío', 'Si te llegó este mail, Pharmapp ya puede mandar archivos.');
}

// Ejecutar una vez desde el editor (▶ Ejecutar) para dar permiso a BASE COMUN (planillas y documentos).
function probarBase() {
  const base = carpetaBase('');
  const h = historial(base);
  Logger.log('BASE COMUN OK: ' + base.getName() + ' · historial: ' + h.getUrl());
}

// Ejecutar una vez desde el editor (▶ Ejecutar) para dar permiso a la lectura de remitos (convierte una imagen de prueba a texto).
function probarOcr() {
  const r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/about?fields=user', { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  Logger.log(r.getResponseCode() === 200 ? 'Lectura de remitos OK' : 'Error ' + r.getResponseCode() + ': ' + r.getContentText());
}

// ---------- lectura de remitos (OCR de Google Drive) ----------
// Sube la imagen convirtiéndola a documento de Google (Drive reconoce el texto), lee el texto y borra el documento temporal.
function ocrTexto(blob) {
  const b = 'pharmappocr' + Date.now();
  const meta = JSON.stringify({ name: 'Pharmapp OCR temporal', mimeType: 'application/vnd.google-apps.document' });
  const pre = Utilities.newBlob('--' + b + '\\r\\nContent-Type: application/json; charset=UTF-8\\r\\n\\r\\n' + meta + '\\r\\n--' + b + '\\r\\nContent-Type: ' + (blob.getContentType() || 'image/jpeg') + '\\r\\n\\r\\n').getBytes();
  const post = Utilities.newBlob('\\r\\n--' + b + '--').getBytes();
  const r = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&ocrLanguage=es&fields=id', {
    method: 'post', contentType: 'multipart/related; boundary=' + b, payload: pre.concat(blob.getBytes()).concat(post),
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (r.getResponseCode() >= 300) throw new Error('OCR ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 300));
  const id = JSON.parse(r.getContentText()).id;
  try { return DocumentApp.openById(id).getBody().getText(); }
  finally { DriveApp.getFileById(id).setTrashed(true); }
}

// ---------- listas armadas por Claude (BASE COMUN/RESUMENES/... (para Pharmapp).json) ----------
function leerResumen(baseId, nombre) {
  const res = hijo(carpetaBase(baseId), 'RESUMENES', false);
  if (!res) throw new Error('No encuentro la carpeta RESUMENES en BASE COMUN');
  const it = res.getFilesByName(nombre);
  if (!it.hasNext()) throw new Error('No encuentro "' + nombre + '" en BASE COMUN/RESUMENES');
  return JSON.parse(it.next().getBlob().getDataAsString('UTF-8'));
}
function leerViajes(baseId) { return leerResumen(baseId, 'Viajes de service 2025-2026 (para Pharmapp).json'); }

// ---------- BASE COMUN (según "00 - GUIA DE LA BASE COMUN") ----------
const HIST_COLS = ['ID', 'Fecha', 'Técnico', 'Sucursal', 'Cliente', 'Localidad', 'Proveedor', 'Modelo', 'N° de serie', 'Tipo de servicio',
  'Código de error', 'Síntoma', 'Causa', 'Solución aplicada', 'Repuestos o consumibles', 'Tiempo de trabajo', 'Medio de traslado',
  'Estado', 'Etiquetas', 'Nota', 'Registrado', 'Actualizado'];

function carpetaBase(id) {
  if (id) return DriveApp.getFolderById(id);
  const it = DriveApp.getFoldersByName('BASE COMUN');
  if (!it.hasNext()) throw new Error('No encuentro la carpeta BASE COMUN en tu Drive');
  return it.next();
}
function hijo(folder, nombre, crear) {
  const it = folder.getFoldersByName(nombre);
  if (it.hasNext()) return it.next();
  return crear ? folder.createFolder(nombre) : null;
}
function archivo(folder, nombre, mime) {
  const it = folder.getFilesByType(mime);
  while (it.hasNext()) { const f = it.next(); if (f.getName() === nombre) return f; }
  return null;
}
function leerIndice(baseId) {
  const f = archivo(carpetaBase(baseId), 'INDICE DE EQUIPOS', MimeType.GOOGLE_SHEETS);
  if (!f) return [];
  const v = SpreadsheetApp.open(f).getSheets()[0].getDataRange().getValues();
  const h = v.shift().map(x => String(x).toLowerCase());
  const c = k => h.findIndex(x => x.indexOf(k) === 0);
  const P = c('proveedor'), M = c('modelo'), A = c('otros'), T = c('tipo');
  return v.filter(r => r[P] && r[M]).map(r => ({ proveedor: String(r[P]).trim(), modelo: String(r[M]).trim(), alias: A >= 0 ? String(r[A]) : '', tipo: T >= 0 ? String(r[T]) : '' }));
}
// lista de problemas/services de la planilla HISTORIAL DE SERVICES (para la pestaña Problemas)
function leerHistorial(baseId) {
  const sh = SpreadsheetApp.open(historial(carpetaBase(baseId))).getSheets()[0];
  const v = sh.getDataRange().getDisplayValues();
  const h = v.shift();
  const k = ['id', 'fecha', 'tecnico', 'sucursal', 'cliente', 'localidad', 'proveedor', 'modelo', 'serie', 'tipo', 'codigoError', 'problema', 'causa',
    'tareas', 'piezas', 'tiempoTrabajo', 'traslado', 'estado', 'etiquetas', 'nota', 'registrado', 'actualizado'];
  return v.filter(r => r[0]).map(r => { const o = {}; k.forEach((x, i) => { o[x] = r[i] || ''; }); return o; });
}
function historial(base) {
  let f = archivo(base, 'HISTORIAL DE SERVICES', MimeType.GOOGLE_SHEETS);
  if (!f) {
    const ss = SpreadsheetApp.create('HISTORIAL DE SERVICES');
    const sh = ss.getSheets()[0]; sh.setName('Services');
    sh.getRange(1, 1, 1, HIST_COLS.length).setValues([HIST_COLS]).setFontWeight('bold').setBackground('#0b5cab').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    f = DriveApp.getFileById(ss.getId()); f.moveTo(base);
  }
  return f;
}
// agrega el modelo al INDICE si no está (regla 4 de la guía)
function alIndice(base, s) {
  const f = archivo(base, 'INDICE DE EQUIPOS', MimeType.GOOGLE_SHEETS);
  if (!f || !s.proveedor || !s.modelo) return false;
  const sh = SpreadsheetApp.open(f).getSheets()[0];
  const v = sh.getDataRange().getValues();
  const h = v[0].map(x => String(x).toLowerCase());
  const P = h.findIndex(x => x.indexOf('proveedor') === 0), M = h.findIndex(x => x.indexOf('modelo') === 0);
  const norm = x => String(x).trim().toLowerCase().replace(/[\\s\\-_.]/g, '');
  if (v.some((r, i) => i > 0 && norm(r[P]) === norm(s.proveedor) && norm(r[M]) === norm(s.modelo))) return false;
  const row = h.map(() => '');
  row[P] = s.proveedor; row[M] = s.modelo;
  const N = h.findIndex(x => x.indexOf('carpeta') === 0); if (N >= 0) row[N] = 'NOTAS/' + s.proveedor + '/';
  const O = h.findIndex(x => x.indexOf('observ') === 0); if (O >= 0) row[O] = 'Agregado desde Pharmapp el ' + s.fecha + ' (revisar nombre)';
  sh.appendRow(row);
  return true;
}
// nota nueva arriba de todo en NOTAS/<Proveedor>/Notas - <Modelo>; nunca borra ni pisa
function anotar(base, s) {
  const prov = hijo(hijo(base, 'NOTAS', true), s.proveedor, true);
  const nombre = 'Notas - ' + s.modelo;
  let f = archivo(prov, nombre, MimeType.GOOGLE_DOCS), doc;
  if (!f) { // ¿quedó uno suelto en la raíz de un intento anterior? se reusa en vez de crear otro
    const it = DriveApp.getRootFolder().getFilesByName(nombre);
    while (it.hasNext()) { const g = it.next(); if (g.getMimeType() === MimeType.GOOGLE_DOCS) { f = g; f.moveTo(prov); break; } }
  }
  if (!f) {
    doc = DocumentApp.create(nombre);
    f = DriveApp.getFileById(doc.getId());
    f.moveTo(prov); // primero se mueve a su carpeta, después se escribe
    const b = doc.getBody();
    b.appendParagraph(nombre).setHeading(DocumentApp.ParagraphHeading.TITLE);
    b.appendParagraph('Equipo: ' + s.proveedor + ' / ' + s.modelo + '. Entradas de la más nueva a la más vieja.');
    if (b.getNumChildren() > 2 && b.getChild(0).asParagraph().getText() === '') b.getChild(0).removeFromParent();
    doc.saveAndClose();
  }
  doc = DocumentApp.openById(f.getId());
  const body = doc.getBody();
  if (s.actualizacion && modificar(body, s)) { doc.saveAndClose(); return f.getUrl(); }
  let i = 0; // después del título y la línea de presentación
  while (i < body.getNumChildren() && i < 2 && body.getChild(i).getType() === DocumentApp.ElementType.PARAGRAPH &&
    body.getChild(i).asParagraph().getHeading() !== DocumentApp.ParagraphHeading.HEADING2) i++;
  const d = x => (x && String(x).trim()) ? String(x).trim() : '—';
  const tit = s.fecha + ' — ' + (s.codigoError ? s.codigoError + ' · ' : '') + d(s.problema).split('\\n')[0].slice(0, 80) + (s.actualizacion ? ' (actualización)' : '');
  const lineas = [
    'Equipo: ' + s.proveedor + ' / ' + s.modelo, 'N° de serie: ' + d(s.serie), 'Cliente: ' + d(s.cliente),
    'Código de error / mensaje: ' + d(s.codigoError), 'Síntoma: ' + d(s.problema), 'Causa encontrada: ' + d(s.causa),
    'Solución aplicada: ' + d(s.tareas), 'Repuestos o consumibles usados: ' + d(s.piezas), 'Tiempo de trabajo: ' + d(s.tiempoTrabajo),
    'Estado: ' + d(s.estado), 'Fuente: service en app Pharmapp (' + s.fecha + ', ' + d(s.tecnico) + ', ID ' + s.id + ')',
    'Relacionado con: ' + (s.actualizacion ? 'entrada anterior del mismo service (ID ' + s.id + ')' : '—') + (s.observaciones ? '. Obs.: ' + s.observaciones : ''),
    'Etiquetas: ' + d(s.etiquetas)
  ];
  body.insertParagraph(i, tit).setHeading(DocumentApp.ParagraphHeading.HEADING2);
  lineas.forEach((l, k) => body.insertListItem(i + 1 + k, l).setGlyphType(DocumentApp.GlyphType.BULLET));
  body.insertParagraph(i + 1 + lineas.length, '');
  doc.saveAndClose();
  return f.getUrl();
}
// corrección de un service ya anotado: no se pisa nada; se agrega "Modificación N (fecha): qué cambió" al final de su entrada
function modificar(body, s) {
  const n = body.getNumChildren(), marca = 'ID ' + s.id + ')';
  let ini = -1;
  for (let k = 0; k < n; k++) {
    const c = body.getChild(k);
    if (c.getType() === DocumentApp.ElementType.LIST_ITEM && c.asListItem().getText().indexOf(marca) >= 0 && c.asListItem().getText().indexOf('Fuente:') === 0) { ini = k; break; }
  }
  if (ini < 0) return false;
  let fin = ini, mods = 0;
  while (fin + 1 < n) {
    const c = body.getChild(fin + 1);
    if (c.getType() !== DocumentApp.ElementType.LIST_ITEM) break;
    if (c.asListItem().getText().indexOf('Modificación ') === 0) mods++;
    fin++;
  }
  const hoy = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const qu = (s.cambios || []).map(function (c) { return c.campo + ': ' + (c.antes || '—') + ' → ' + (c.ahora || '—'); }).join('; ');
  body.insertListItem(fin + 1, 'Modificación ' + (mods + 1) + ' (' + hoy + (s.tecnico ? ', ' + s.tecnico : '') + '): ' + (qu || 'sin cambios de datos'))
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  return true;
}
function registrarService(baseId, s) {
  const base = carpetaBase(baseId);
  let nota = '', indice = false;
  let notaError = '';
  if (s.proveedor && s.modelo) {
    indice = alIndice(base, s);
    if (s.anotar) { try { nota = anotar(base, s); } catch (err) { notaError = String(err); } }
  }
  const sh = SpreadsheetApp.open(historial(base)).getSheets()[0];
  const ahora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  const ids = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), 1).getValues().map(r => String(r[0]));
  let fila = ids.indexOf(String(s.id)) + 1;
  const prev = fila > 0 ? sh.getRange(fila, 1, 1, HIST_COLS.length).getValues()[0] : null;
  const val = [s.id, s.fecha, s.tecnico, s.sucursal, s.cliente, s.localidad, s.proveedor, s.modelo, s.serie, s.tipo, s.codigoError,
    s.problema, s.causa, s.tareas, s.piezas, s.tiempoTrabajo, s.traslado, s.estado, s.etiquetas,
    nota || (prev ? prev[19] : ''), prev ? prev[20] : ahora, ahora].map(x => x == null ? '' : x);
  if (fila > 0) sh.getRange(fila, 1, 1, val.length).setValues([val]);
  else { sh.appendRow(val); fila = sh.getLastRow(); }
  sh.getRange(fila, 2).setNumberFormat('@');
  return { nota: nota, fila: fila, indice: indice, notaError: notaError };
}

// orden o problema borrado en Pharmapp: su fila del HISTORIAL queda como "Anulada" (nunca se borra)
function anularService(baseId, id, motivo) {
  const sh = SpreadsheetApp.open(historial(carpetaBase(baseId))).getSheets()[0];
  const ids = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), 1).getValues().map(r => String(r[0]));
  const fila = ids.indexOf(String(id)) + 1;
  if (fila < 2) return { fila: 0 };
  const ahora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  sh.getRange(fila, 18).setValue('Anulada');
  sh.getRange(fila, 22).setValue(ahora + ' anulada desde Pharmapp' + (motivo ? ': ' + motivo : ''));
  return { fila: fila };
}

function getFolder(path) {
  let f = DriveApp.getRootFolder();
  path.split('/').filter(String).forEach(function (p) {
    const it = f.getFoldersByName(p);
    f = it.hasNext() ? it.next() : f.createFolder(p);
  });
  return f;
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
`;
  }

  const b64 = blob => new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(String(r.result).split(',')[1]);
    r.onerror = () => rej(r.error);
    r.readAsDataURL(blob);
  });

  async function call(cfg, body) {
    const res = await fetch(cfg.driveUrl, {
      method: 'POST', redirect: 'follow',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(Object.assign({ token: cfg.driveToken }, body))
    });
    const txt = await res.text();
    let j;
    try { j = JSON.parse(txt); } catch (e) { throw new Error('json: Google devolvió una página en vez de responder (revisá quién tiene acceso)'); }
    if (!j.ok) throw new Error(j.error === 'token' ? 'El código secreto no coincide con el del script' : (j.error || 'Error de Drive'));
    return j;
  }

  async function upload(cfg, folder, name, blob, overwrite = false) {
    return call(cfg, { action: 'upload', folder, name, mime: blob.type || 'application/octet-stream', data: await b64(blob), overwrite });
  }

  async function sendMail(cfg, to, subject, body, name, blob) {
    try {
      return await call(cfg, { action: 'mail', to, subject, body, name, mime: blob.type || 'application/octet-stream', data: await b64(blob) });
    } catch (e) {
      if (/accion/.test(e.message)) throw new Error('Hay que actualizar el script de Drive para poder mandar mails (Más → Ver configuración).');
      if (/send_mail|MailApp|permiso|permission/i.test(e.message)) throw new Error('Falta darle permiso al script para mandar mails. En script.google.com elegí la función "probarMail", tocá ▶ Ejecutar y aceptá los permisos (detalle en Más → Ver configuración).');
      throw e;
    }
  }

  const configured = cfg => !!(cfg && cfg.driveUrl && cfg.driveToken);
  const viejo = e => /accion/.test(e.message) ? new Error('Hay que actualizar el script de Drive (versión 9) en Más → Ver configuración.') : e;
  const baseId = cfg => { const m = String(cfg.baseComun || '').match(/[-\w]{25,}/); return m ? m[0] : ''; };
  async function indice(cfg) { try { return (await call(cfg, { action: 'indice', baseId: baseId(cfg) })).equipos || []; } catch (e) { throw viejo(e); } }
  async function historialRemoto(cfg) { try { return (await call(cfg, { action: 'historial', baseId: baseId(cfg) })).filas || []; } catch (e) { throw viejo(e); } }
  async function viajes(cfg) { try { return await call(cfg, { action: 'viajes', baseId: baseId(cfg) }); } catch (e) { throw viejo(e); } }
  async function equipos(cfg) { try { return (await call(cfg, { action: 'equipos', baseId: baseId(cfg) })).equipos || []; } catch (e) { throw viejo(e); } }
  // lee el texto de una foto: si ya está en Drive se usa esa, si no se manda la imagen
  async function ocr(cfg, p) {
    try { return (await call(cfg, p.driveId ? { action: 'ocr', fileId: p.driveId } : { action: 'ocr', mime: p.blob.type || 'image/jpeg', data: await b64(p.blob) })).texto || ''; }
    catch (e) {
      if (/UrlFetchApp|external_request|permiso|permission|autoriz/i.test(e.message)) throw new Error('Falta darle permiso al script para leer remitos: en script.google.com elegí la función "probarOcr" y tocá ▶ Ejecutar (detalle en Más → Ver configuración).');
      throw viejo(e);
    }
  }
  async function registro(cfg, s) { try { return await call(cfg, { action: 'registro', baseId: baseId(cfg), s }); } catch (e) { throw viejo(e); } }
  async function anular(cfg, id, motivo) { try { return await call(cfg, { action: 'anular', baseId: baseId(cfg), id, motivo }); } catch (e) { throw viejo(e); } }

  // describe(photo) -> { folder, name } lo resuelve la app según a qué pertenece la foto
  async function sync(cfg, describe, backupData) {
    const pending = (await DB.all('photos')).filter(p => !p.synced);
    state.pending = pending.length; emit();
    if (busy || !configured(cfg) || !navigator.onLine) return;
    busy = true; state.uploading = true; state.lastError = ''; emit();
    try {
      for (const p of pending) {
        const d = await describe(p);
        if (!d) continue; // todavía no pertenece a nada
        const r = await upload(cfg, d.folder, d.name, p.blob);
        p.synced = true; p.driveId = r.id; p.driveName = d.name; p.driveFolder = d.folder;
        await DB.put('photos', p);
        state.pending = Math.max(0, state.pending - 1); emit();
      }
      // copia de seguridad diaria de los datos (sin fotos)
      const hoy = U.today();
      if (backupData && cfg.lastBackup !== hoy) {
        const data = await backupData();
        await upload(cfg, 'Copias de seguridad', `pharmapp-datos-${hoy}.json`, new Blob([JSON.stringify(data)], { type: 'application/json' }), true);
        cfg.lastBackup = hoy; await DB.put('settings', { key: 'cfg', value: cfg });
      }
      state.lastOk = new Date();
    } catch (e) {
      state.lastError = e.message || String(e);
    } finally {
      busy = false; state.uploading = false; emit();
    }
  }

  return { scriptCode, upload, sendMail, call, sync, configured, indice, registro, anular, viajes, equipos, ocr, historial: historialRemoto, onChange: f => { listeners.add(f); f(state); }, state: () => state };
})();
