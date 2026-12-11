// Pharmapp – pantalla principal
(() => {
  const $ = s => document.querySelector(s);
  const E = U.esc;
  const DEF_CFG = {
    empleado: '', mailTo: 'servicebb@pharmacorp.com.ar', sector: 'SERVICIO TECNICO', sucursal: 'Bahia Blanca', sucursalCorta: 'BB',
    inicio: '08:00', fin: '16:00', cierre: 25, prefijoExtra: true,
    driveUrl: '', driveToken: '', driveRoot: 'Pharmapp', lastBackup: '', baseComun: '', lastIndice: 0
  };
  const SEED_CLIENTS = [
    ['BAHIA BLANCA', 0, 'TALLER'], ['VIEDMA', 278, 'RUF'], ['OLAVARRIA', 298, 'HOSP CURA'],
    ['MAR DEL PLATA', 464, 'TETAMANTI, ALENDE'], ['SANTA ROSA', 327, 'POLYMEDIC, LABSIS'], ['PEDRO LURO', 122, 'PRADERE']
  ];
  const S = { tab: 'dia', day: U.today(), tripId: null, period: null, cfg: null, urls: [], fillMissing: true, installEvt: null,
    compDays: new Set(), indice: [], base: { pend: 0, busy: false, err: '', ok: null },
    hist: [], histAt: 0, histErr: '', pFiltro: 'pend', pQuery: '', equipos: [] };

  // ---------- utilidades de interfaz ----------
  function toast(msg, ms = 2600) {
    const t = $('#toast'); t.textContent = msg; t.classList.remove('hidden');
    clearTimeout(toast.t); toast.t = setTimeout(() => t.classList.add('hidden'), ms);
  }
  function openSheet(title, html, onReady) {
    $('#sheetBox').innerHTML = `<div class="sheet-head"><h2>${E(title)}</h2><button data-act="closeSheet" aria-label="Cerrar">×</button></div>${html}`;
    $('#sheet').classList.remove('hidden');
    $('#sheetBox').scrollTop = 0;
    if (onReady) onReady($('#sheetBox'));
  }
  const closeSheet = () => { $('#sheet').classList.add('hidden'); $('#sheetBox').innerHTML = ''; pendingPhotos = []; pendingRemitos = []; };
  const val = id => { const el = document.getElementById(id); return el ? el.value.trim() : ''; };
  const objURL = blob => { const u = URL.createObjectURL(blob); S.urls.push(u); return u; };
  const freeURLs = () => { S.urls.forEach(u => URL.revokeObjectURL(u)); S.urls = []; };
  const ask = msg => window.confirm(msg);

  async function saveCfg() { await DB.put('settings', { key: 'cfg', value: S.cfg }); }

  // ---------- fotos ----------
  let pendingPhotos = []; // fotos tomadas en el formulario abierto, antes de guardar
  let pendingRemitos = []; // fotos de remitos del formulario de service abierto
  async function compress(file) {
    try {
      const bmp = await createImageBitmap(file, { imageOrientation: 'from-image' });
      const max = 2000, k = Math.min(1, max / Math.max(bmp.width, bmp.height));
      const c = document.createElement('canvas'); c.width = Math.round(bmp.width * k); c.height = Math.round(bmp.height * k);
      c.getContext('2d').drawImage(bmp, 0, 0, c.width, c.height);
      return await new Promise(r => c.toBlob(r, 'image/jpeg', 0.82));
    } catch (e) { return file; }
  }
  function pickPhotos(camera) {
    return new Promise(res => {
      const inp = camera ? $('#fileCam') : $('#fileGal');
      inp.value = '';
      inp.onchange = async () => { const out = []; for (const f of inp.files) out.push(await compress(f)); res(out); };
      inp.click();
    });
  }
  function thumbsHTML(existing, pend, rem) {
    const r = rem ? ' data-r="1"' : '';
    const a = (existing || []).map(p => `<div class="th"><img src="${objURL(p.blob)}" alt=""><button class="x" data-act="delPhoto" data-id="${p.id}"${r}>×</button><span class="cl">${p.synced ? '☁️' : '⏳'}</span></div>`);
    const b = (pend || []).map((blob, i) => `<div class="th"><img src="${objURL(blob)}" alt=""><button class="x" data-act="delPend" data-i="${i}"${r}>×</button></div>`);
    return a.concat(b).join('');
  }
  async function storePhotos(kind, refId) {
    for (const blob of pendingPhotos) await DB.put('photos', { id: DB.id(), kind, refId, blob, created: Date.now(), synced: false });
    pendingPhotos = [];
    if (kind === 'service') { for (const blob of pendingRemitos) await DB.put('photos', { id: DB.id(), kind: 'remito', refId: 'rem:' + refId, blob, created: Date.now(), synced: false }); pendingRemitos = []; }
    syncSoon();
  }
  const photosOf = async refId => (await DB.all('photos')).filter(p => p.refId === refId).sort((a, b) => a.created - b.created);

  // ---------- descarga / compartir ----------
  function downloadBlob(blob, filename) {
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = filename;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 30000);
  }
  let lastFile = null;
  function offerFile(blob, filename, driveFolder) {
    lastFile = { blob, filename, driveFolder };
    const canShare = navigator.canShare && navigator.canShare({ files: [new File([blob], filename, { type: blob.type })] });
    openSheet('Archivo listo', `
      <div class="card"><b>${E(filename)}</b><div class="mute small">${Math.round(blob.size / 1024)} KB</div></div>
      <div class="btns">
        <button class="btn pri big" data-act="fileDownload">⬇️ Descargar</button>
        ${canShare ? '<button class="btn" data-act="fileShare">📤 Compartir (WhatsApp, mail…)</button>' : ''}
        ${S.cfg.mailTo ? `<button class="btn pri" data-act="fileMail">📧 Enviar a ${E(S.cfg.mailTo)}</button>` : ''}
        ${Drive.configured(S.cfg) && driveFolder ? '<button class="btn" data-act="fileDrive">☁️ Guardar en Drive</button>' : ''}
      </div>`);
  }
  const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const xblob = buf => new Blob([buf], { type: XLSX_MIME });

  // ---------- datos ----------
  async function clients() { return (await DB.all('clients')).sort((a, b) => a.localidad.localeCompare(b.localidad)); }
  function clientOptions(list) {
    const out = [];
    for (const c of list) for (const n of String(c.clientes || '').split(',').map(x => x.trim()).filter(Boolean)) out.push({ nombre: n, localidad: c.localidad, km: c.km });
    return out;
  }
  async function daysMap() { const m = {}; for (const d of await DB.all('days')) m[d.date] = d; return m; }
  async function trips() { return (await DB.all('trips')).sort((a, b) => (b.desde || '').localeCompare(a.desde || '')); }
  const tripName = t => `${t.motivo || 'Viaje'} · ${t.localidad || ''}`.trim();
  Visa.init({ tripName });
  const tripCubre = (t, f) => !!f && t.desde <= f && (t.hasta || t.desde) >= f;
  // viajes que tiene sentido elegir para una fecha: los que la incluyen y los abiertos (sin importados ni cerrados viejos)
  const tripsPara = (tr, f, actual) => tr.filter(t => t.id === actual || tripCubre(t, f) || (t.estado !== 'cerrado' && !t.importado))
    .sort((a, b) => (tripCubre(b, f) - tripCubre(a, f)) || (b.desde || '').localeCompare(a.desde || ''));
  const tripDeFecha = (tr, f) => tr.find(t => tripCubre(t, f) && !t.importado && t.estado !== 'cerrado') || tr.find(t => tripCubre(t, f) && !t.importado) || null;
  // crea un viaje rápido desde una orden o un día (sin salir del formulario)
  async function quickTrip(d) {
    const t = { id: DB.id(), estado: 'abierto', created: Date.now(), motivo: d.motivo || '', localidad: d.localidad || '', cliente: d.cliente || '', traslado: d.traslado || '',
      desde: d.fecha, hasta: d.hasta || d.fecha, saldoIda: null };
    await DB.put('trips', t);
    return t;
  }
  const tripOpts = (list, f, sel) => `<option value="">— ninguno —</option>${list.map(t => `<option value="${t.id}" ${t.id === sel ? 'selected' : ''}>${tripCubre(t, f) ? '✓ ' : ''}${E(tripName(t))} ${U.ddmm(t.desde)}${t.hasta && t.hasta !== t.desde ? '–' + U.ddmm(t.hasta) : ''}</option>`).join('')}`;

  // Dónde va cada foto en Drive
  async function describePhoto(p) {
    const root = '';
    if (p.kind === 'service') {
      const v = await DB.get('services', p.refId); if (!v) return null;
      const P = U.periodRange(U.periodOf(v.fecha, S.cfg.cierre), S.cfg.cierre);
      const n = (await photosOf(v.id)).findIndex(x => x.id === p.id) + 1;
      return { folder: `${root}${P.key} ${P.mesFin}/Services`, name: U.safe(`${v.fecha} ${v.cliente || ''} ${v.equipo || ''} hoja ${n}`) + '.jpg' };
    }
    if (p.kind === 'remito') {
      const v = await DB.get('services', p.refId.slice(4)); if (!v) return null;
      const P = U.periodRange(U.periodOf(v.fecha, S.cfg.cierre), S.cfg.cierre);
      const n = (await photosOf(p.refId)).findIndex(x => x.id === p.id) + 1;
      return { folder: `${P.key} ${P.mesFin}/Remitos`, name: U.safe(`${v.fecha} ${v.cliente || ''} ${v.equipo || ''} remito ${n}`) + '.jpg' };
    }
    if (p.kind === 'estudio') {
      const d = p.refId.slice(4);
      const P = U.periodRange(U.periodOf(d, S.cfg.cierre), S.cfg.cierre);
      const n = (await photosOf(p.refId)).findIndex(x => x.id === p.id) + 1;
      return { folder: `${P.key} ${P.mesFin}/Licencias por estudio`, name: `${d} licencia por estudio ${n}.jpg` };
    }
    if (p.kind === 'ticket') {
      const x = await DB.get('expenses', p.refId); if (!x) return null;
      if (!x.tripId) {
        const P = U.periodRange(U.periodOf(x.fecha, S.cfg.cierre), S.cfg.cierre);
        const conc = (U.CONCEPTOS.find(c => c[0] === x.concepto) || [, 'Otros'])[1];
        return { folder: `${P.key} ${P.mesFin}/Gastos sin viaje`, name: U.safe(`${x.fecha} ${conc} ${x.monto} ${x.medio === 'visa' ? 'VISA' : 'personal'} ${p.id.slice(-4)}`) + '.jpg' };
      }
      const t = await DB.get('trips', x.tripId); if (!t) return null;
      const P = U.periodRange(U.periodOf(t.desde, S.cfg.cierre), S.cfg.cierre);
      const conc = (U.CONCEPTOS.find(c => c[0] === x.concepto) || [, 'Otros'])[1];
      return { folder: `${root}${P.key} ${P.mesFin}/Viajes/${U.safe(t.desde + ' ' + (t.localidad || '') + ' - ' + (t.motivo || ''))}`,
        name: U.safe(`${x.fecha} ${conc} ${x.monto} ${x.medio === 'visa' ? 'VISA' : 'personal'} ${p.id.slice(-4)}`) + '.jpg' };
    }
    if (p.kind === 'wa') {
      const w = p.wa || {}; const f = (w.fechaMsg || '').slice(0, 10) || U.today();
      const P = U.periodRange(U.periodOf(f, S.cfg.cierre), S.cfg.cierre);
      const t = p.blob && p.blob.type || '';
      const ext = ((p.nombre || '').match(/\.[a-z0-9]{2,5}$/i) || [''])[0] || (t.startsWith('text') ? '.txt' : /ogg|opus/.test(t) ? '.opus' : t.startsWith('image') ? '.jpg' : t.startsWith('audio') ? '.m4a' : t.startsWith('video') ? '.mp4' : t.includes('pdf') ? '.pdf' : '.bin');
      return { folder: `${P.key} ${P.mesFin}/WhatsApp/${U.safe(w.cliente || 'Sin cliente')}`,
        name: U.safe(`${f} ${(w.fechaMsg || '').slice(11, 16).replace(':', '.')} ${w.modelo || ''} ${w.quien || ''} ${p.id.slice(-4)}`.replace(/\s+/g, ' ').trim()) + ext };
    }
    return null;
  }
  async function backupData() {
    const out = { app: 'pharmapp', version: 1, fecha: new Date().toISOString() };
    for (const s of DB.stores) if (s !== 'photos') out[s] = await DB.all(s);
    out.photos = (await DB.all('photos')).map(({ blob, ...m }) => m);
    return out;
  }
  let syncTimer;
  function syncSoon(ms = 1500) {
    clearTimeout(syncTimer);
    syncTimer = setTimeout(async () => { await Drive.sync(S.cfg, describePhoto, backupData); await syncBase(); await refreshIndice(false); }, ms);
  }

  // ---------- estado de Drive en la cabecera ----------
  // cuenta fotos sin subir + registros esperando para BASE COMUN
  function paintPill(st) {
    st = st || Drive.state();
    const p = $('#syncPill'), b = S.base.pend || 0, n = (st.pending || 0) + b;
    const det = [st.pending ? `${st.pending} foto(s)` : '', b ? `${b} registro(s) BASE COMUN` : ''].filter(Boolean).join(' + ');
    p.title = det;
    if (!navigator.onLine) p.textContent = `📴 Sin señal${n ? ` · ${n} en cola` : ''}`;
    else if (!Drive.configured(S.cfg)) p.textContent = n ? `⚠️ ${n} sin respaldo` : 'Drive sin configurar';
    else if (st.uploading || baseBusy) p.textContent = `⬆️ Subiendo${n ? ` ${n}` : ''}…`;
    else if (st.lastError || S.base.err) p.textContent = `⚠️ Error de Drive${n ? ` · ${n} en cola` : ''}`;
    else p.textContent = n ? `⏳ ${n} en cola` : '☁️ Drive al día';
  }

  // =====================================================================
  // PESTAÑA DÍA
  // =====================================================================
  // Color de un día en las listas: lila si estuvo de viaje u otra localidad, naranja si hizo horas extra
  const faltaComp = (rec, s) => rec && rec.tipo === 'estudio' && !S.compDays.has(s);
  function dayClass(rec, s) {
    if (!rec) return '';
    if (faltaComp(rec, s)) return 'rf';
    const T = U.TIPOS[rec.tipo] || {};
    if (T.viaje) return 'rv';
    if (U.calcDay(rec, s, S.cfg).extra > 0) return 'rx';
    return '';
  }
  function dayStatus(rec, s) {
    if (!rec) return U.isWeekend(s) ? '<span class="status libre">fin de semana</span>' : (s <= U.today() ? '<span class="status falta">sin cargar</span>' : '<span class="status libre">—</span>');
    const t = U.TIPOS[rec.tipo] || U.TIPOS.normal;
    if (faltaComp(rec, s)) return `<span class="status falta">${E(t.label)} · falta comprobante</span>`;
    const { inicio, fin } = U.times(rec);
    const hs = inicio && fin ? ` ${inicio}–${fin}` : '';
    const ex = U.calcDay(rec, s, S.cfg).extra;
    const css = t.viaje ? 'viaje' : (ex > 0 ? 'extra' : t.css);
    return `<span class="status ${css}">${E(t.corto || t.label)}${rec.feriado ? ' (feriado)' : ''}${hs}${ex > 0 ? ` · +${U.fmtHs(ex)}` : ''}</span>`;
  }
  const kmTxt = rec => rec.tipo === 'idavuelta' && rec.kmBase ? `${rec.kmBase} km × 2 = ${rec.km} km (ida y vuelta)` : `${rec.km} km`;
  async function viewDia() {
    const s = S.day, rec = await DB.get('days', s);
    const svcs = (await DB.all('services')).filter(v => v.fecha === s);
    const allTrips = await trips();
    const openTrips = allTrips.filter(t => t.estado !== 'cerrado');
    const diaTrip = rec && U.TIPOS[rec.tipo] && U.TIPOS[rec.tipo].viaje ? (rec.tripId || (tripDeFecha(allTrips, s) || {}).id || '') : '';
    const sinSaldo = openTrips.filter(t => t.saldoIda == null);
    const calc = U.calcDay(rec, s, S.cfg);
    const P = U.periodRange(U.periodOf(s, S.cfg.cierre), S.cfg.cierre);
    const dm = await daysMap();
    let h = '';
    if (!S.cfg.empleado) h += `<div class="banner warn">👋 Primero completá tu nombre en <a href="#" data-act="tab" data-tab="mas">Más → Ajustes</a> para que salga en las planillas.</div>`;
    if (S.installEvt) h += `<div class="banner ok">📲 Podés instalar Pharmapp en el celu. <button class="btn pri" style="margin-top:8px" data-act="install">Instalar app</button></div>`;
    if (S.feriadosNuevos && S.feriadosNuevos.length) h += `<div class="banner ok">📅 Encontré ${S.feriadosNuevos.length} feriado(s) nacional(es) para marcar. <button class="btn pri" style="margin-top:8px" data-act="showFeriados">Revisar feriados</button></div>`;
    for (const t of sinSaldo) h += `<div class="banner warn">💳 <b>Anotá el saldo de la VISA</b> antes de salir a ${E(t.localidad || 'viaje')}. <a href="#" data-act="openTrip" data-id="${t.id}">Anotar ahora</a></div>`;
    h += `<div class="daynav"><button data-act="dayPrev" aria-label="Día anterior">‹</button>
      <label class="d" style="margin:0"><b>${E(U.largo(s))}</b><span class="mute small">${s === U.today() ? 'hoy · ' : ''}toca para cambiar</span>
      <input type="date" id="dayPick" value="${s}" style="position:absolute;opacity:0;width:1px;height:1px"></label>
      <button data-act="dayNext" aria-label="Día siguiente">›</button></div>`;
    if (!rec) {
      h += `<div class="btns">
        <button class="btn ok big" data-act="quickNormal">✅ Jornada normal ${S.cfg.inicio} a ${S.cfg.fin}</button>
        <div class="btns two" style="margin:0">
          <button class="btn pri" data-act="editDay" data-tipo="viaje">🚗 Viaje de ida</button>
          <button class="btn pri" data-act="editDay" data-tipo="idavuelta">🔁 Viaje de ida y vuelta</button>
          <button class="btn pri" data-act="editDay" data-tipo="regreso">🏠 Viaje de vuelta</button>
          <button class="btn pri" data-act="editDay" data-tipo="otra">📍 Otra localidad</button></div>
        <button class="btn" data-act="editDay" data-tipo="${U.isWeekend(s) ? 'extra' : 'normal'}">🕒 Otro horario / horas extra</button></div>
        <div class="chips" style="margin-top:10px">
        ${['vacaciones', 'feriado', 'franco', 'licencia'].map(t => `<button class="chip" data-act="quickTipo" data-tipo="${t}">${U.TIPOS[t].label}</button>`).join('')}
        <button class="chip" data-act="editDay" data-tipo="estudio">🎓 Licencia por estudio</button></div>`;
    } else {
      const ph = rec.tipo === 'estudio' ? await photosOf('day:' + s) : [];
      const T = U.TIPOS[rec.tipo] || {};
      h += `<div class="card ${dayClass(rec, s)}">${dayStatus(rec, s)}
        ${T.viaje ? `<div style="margin-top:8px"><b>${rec.tipo === 'regreso' ? 'Volviendo desde ' : rec.tipo === 'viaje' ? 'Hacia ' : rec.tipo === 'idavuelta' ? 'Ida y vuelta a ' : ''}${E(rec.localidad || '')}</b> ${rec.km && rec.tipo !== 'otra' ? `· ${kmTxt(rec)}` : ''} ${rec.cliente ? `· ${E(rec.cliente)}` : ''}
          ${rec.traslado || (rec.tripId && S.tripTras && S.tripTras[rec.tripId]) ? `<div class="mute small">🚘 ${E(rec.traslado || S.tripTras[rec.tripId])}</div>` : ''}
          ${U.VIAJA.includes(rec.tipo) ? `<div class="mute small">Salida ${E(rec.salida || '—')} · Llegada ${E(rec.llegada || '—')}</div>` : ''}</div>` : ''}
        ${calc.extra > 0 ? `<div style="margin-top:8px" class="status extra">+${U.fmtHs(calc.extra)} hs extra</div>` : ''}
        ${rec.obs ? `<div style="margin-top:8px">${E(rec.obs)}</div>` : ''}
        ${rec.tipo === 'estudio' ? `<div class="thumbs">${thumbsHTML(ph, []).replace(/<button class="x"[^>]*>×<\/button>/g, '')}</div>${ph.length ? '' : '<div class="banner bad" style="margin:8px 0 0">⚠️ Falta la foto del comprobante de la universidad. <a href="#" data-act="editDay">Cargarla</a></div>'}` : ''}
        <div class="btns two"><button class="btn" data-act="editDay">✏️ Editar</button><button class="btn bad" data-act="delDay">Borrar</button></div></div>`;
    }
    h += `<h3>Services de este día</h3><div class="card">${svcs.length ? `<ul class="list">${svcs.map(v => `<li data-act="editService" data-id="${v.id}"><div class="grow"><div class="t">${E(v.cliente || 'Sin cliente')}</div><div class="s">${E([v.equipo, v.tipo].filter(Boolean).join(' · '))}</div></div>›</li>`).join('')}</ul>` : '<div class="mute">Ninguno todavía.</div>'}
      <div class="btns"><button class="btn" data-act="newService" data-fecha="${s}" data-trip="${diaTrip}">🛠️ Nueva orden de service</button>
      <button class="btn ghost" data-act="newExpense" data-trip="">💳 Gasto sin viaje</button></div>
      ${diaTrip ? `<div class="mute small">La orden queda en el viaje "${E(tripName(allTrips.find(t => t.id === diaTrip) || {}))}" y sale en su rendición.</div>` : ''}</div>`;
    // período
    const pend = P.days.filter(d => d <= U.today() && !dm[d] && !U.isWeekend(d));
    h += `<h3>Período ${U.ddmm(P.start)} al ${U.ddmm(P.end)}</h3>`;
    if (pend.length) h += `<div class="banner warn">Hay ${pend.length} día(s) hábiles sin cargar. <button class="btn" style="margin-top:8px" data-act="fillPending">Marcar todos como jornada normal</button></div>`;
    // cuántos services y cuántas fotos de órdenes hay por día (para no olvidarse de ninguna)
    const allSvcs = (await DB.all('services')).filter(v => v.fecha >= P.start && v.fecha <= P.end);
    const allPh = await DB.all('photos');
    const cnt = {};
    for (const v of allSvcs) { const c = cnt[v.fecha] = cnt[v.fecha] || { s: 0, f: 0 }; c.s++; c.f += allPh.filter(p => p.refId === v.id).length; }
    const cols = d => { const c = cnt[d]; if (!c) return '<span class="cnt">–</span><span class="cnt">–</span>';
      return `<span class="cnt">(${c.s})</span><span class="cnt${c.f < c.s ? ' bad' : ''}">(${c.f})</span>`; };
    h += `<div class="card"><ul class="list"><li class="lhead"><div class="grow">Día</div><span class="cnt">Services</span><span class="cnt">Compro&shy;bantes</span></li>${P.days.slice().reverse().map(d => `<li class="${dayClass(dm[d], d)}" data-act="goDay" data-d="${d}"><div class="grow"><div class="t">${U.DIAS[U.dow(d)]} ${U.ddmm(d)}</div>${dayStatus(dm[d], d)}</div>${cols(d)}</li>`).join('')}</ul></div>`;
    return h;
  }
  // tipo de día de viaje según el viaje de la orden: un solo día = ida y vuelta; si dura más, ida / otra localidad / regreso
  async function tipoViajeDe(v) {
    const t = v.tripId ? await DB.get('trips', v.tripId) : null;
    if (!t || !t.hasta || t.hasta === t.desde) return 'idavuelta';
    return v.fecha === t.desde ? 'viaje' : v.fecha === t.hasta ? 'regreso' : 'otra';
  }
  const svcResumen = v => [v.cliente, v.equipo || v.modelo, v.tipo].filter(Boolean).join(' – ');
  const svcMotivo = svs => [...new Set(svs.map(v => [v.cliente, v.equipo || v.modelo].filter(Boolean).join(' ')).filter(Boolean))].join(' + ');
  async function editDay(tipo) {
    const s = S.day;
    const rec = (await DB.get('days', s)) || {};
    const cl = await clients();
    const svs = (await DB.all('services')).filter(v => v.fecha === s);
    const opts = clientOptions(cl);
    const trAll = await trips();
    const openTrips = tripsPara(trAll, s, rec.tripId);
    const r = Object.assign({ inicio: S.cfg.inicio, fin: S.cfg.fin }, rec);
    // si ya hay órdenes de service de ese día, el día se completa con ellas (no se carga dos veces)
    const locCl = x => cl.find(c => simp(c.localidad) === simp(x));
    let fuera = false;
    if (svs.length) {
      const conLoc = svs.find(v => v.localidad);
      if (!r.localidad && conLoc) { const c = locCl(conLoc.localidad); r.localidad = c ? c.localidad : conLoc.localidad; if (c && c.km != null && r.km == null) r.km = c.km; }
      if (!r.cliente) r.cliente = svs.map(v => v.cliente).filter(Boolean).filter((x, i, a) => a.findIndex(y => mismoCliente(x, y)) === i).join(', ');
      if (!r.tripId) { const v = svs.find(x => x.tripId); if (v) r.tripId = v.tripId; }
      if (!r.traslado) { const v = svs.find(x => U.TRASLADO_VIAJE.includes(x.traslado)); if (v) r.traslado = v.traslado; }
      const c = r.localidad && locCl(r.localidad); fuera = !!(c && U.num(c.km) > 0);
    }
    // si viene de otro tipo, sugerimos la localidad del día anterior (útil para "otra localidad" y "regreso")
    if (!r.localidad) { const prev = await DB.get('days', U.addDays(s, -1)); if (prev && prev.localidad) { r.localidad = prev.localidad; r.km = prev.km; r.cliente = r.cliente || prev.cliente; r.tripId = r.tripId || prev.tripId; r.traslado = r.traslado || prev.traslado; } }
    if (!r.tripId) { const tf = tripDeFecha(trAll, s); if (tf) r.tripId = tf.id; }
    const t = tipo || rec.tipo || (fuera ? await tipoViajeDe({ fecha: s, tripId: r.tripId }) : 'normal');
    currentRefId = 'day:' + s;
    const ph = await photosOf(currentRefId);
    pendingPhotos = [];
    openSheet(U.largo(s), `
      <label>Tipo de día</label>
      <select id="dTipo">${Object.entries(U.TIPOS).map(([k, v]) => `<option value="${k}" ${k === t ? 'selected' : ''}>${v.label}</option>`).join('')}</select>
      <div id="dViaje">
        <label>Viaje (para la rendición)</label><select id="dTrip">${tripOpts(openTrips, s, r.tripId)}</select>
        <button class="btn ghost" data-act="dayNewTrip" style="margin-top:6px">➕ Crear viaje con estos datos</button>
        <div class="mute small">Las órdenes de service y los gastos de este día van a ese viaje: no hace falta cargarlos de nuevo en la pestaña Viajes.</div>
        <label>Medio de traslado</label><select id="dTras"><option value="">— elegir —</option>${U.TRASLADO_VIAJE.map(x => `<option ${x === (r.traslado || (openTrips.find(y => y.id === r.tripId) || {}).traslado) ? 'selected' : ''}>${x}</option>`).join('')}</select>
        <label id="dLocLbl">Localidad</label><select id="dLoc"><option value="">— elegir —</option>${cl.map(c => `<option value="${E(c.localidad)}" data-km="${c.km ?? ''}" ${c.localidad === r.localidad ? 'selected' : ''}>${E(c.localidad)} (${c.km ?? '?'} km)</option>`).join('')}
          ${r.localidad && !cl.some(c => c.localidad === r.localidad) ? `<option selected>${E(r.localidad)}</option>` : ''}</select>
        <div id="dKmBox"><label id="dKmLbl">Km</label><input inputmode="numeric" id="dKm" value="${E(r.km ?? '')}"></div>
        <div id="dKmHint" class="banner ok small" style="margin:8px 0 0;display:none"></div>
        <label>Cliente / lugar</label><input id="dCli" value="${E(r.cliente || '')}" placeholder="Tocá para ver los clientes de la localidad">
        <div class="mute small">Si fuiste a más de uno, tocá cada cliente de la lista.</div>
      </div>
      <div id="dViajaBox"><div class="grid2"><div><label>Hora de salida</label><input type="time" id="dSal" value="${E(r.salida || S.cfg.inicio)}"></div>
        <div><label>Hora de llegada</label><input type="time" id="dLle" value="${E(r.llegada || '')}"></div></div>
        <div class="mute small" style="margin-top:6px">La jornada de un día de viaje va de la hora de salida a la de llegada.</div>
        <div class="mute small" id="dIdaHint" style="margin-top:4px">Si vas y volvés el mismo día, elegí "Viaje de ida y vuelta".</div></div>
      <div id="dTimes"><div class="grid2"><div><label>Inicio jornada</label><input type="time" id="dIni" value="${E(r.inicio || '')}"></div>
        <div><label>Fin jornada</label><input type="time" id="dFin" value="${E(r.fin || '')}"></div></div></div>
      <div id="dEstudio"><label>Comprobante de la universidad</label>
        <div class="btns two"><button class="btn pri" data-act="addPhoto" data-cam="1">📷 Sacar foto</button><button class="btn" data-act="addPhoto">🖼️ Galería</button></div>
        <div class="thumbs" id="thumbs">${thumbsHTML(ph, [])}</div></div>
      ${svs.length ? `<div class="banner ok small" style="margin-top:14px">🔧 <b>Services de este día:</b> ${svs.map(v => E(svcResumen(v))).join(' · ')}<br>Ya quedan en el día y en el viaje: no hace falta repetirlos.</div>` : ''}
      <label>Observaciones</label><textarea id="dObs" placeholder="${svs.length ? 'Solo si hay algo más para agregar' : 'Ej: cambio de jeringas AU700, mapeo de aguja DxH900'}">${E(rec.obs || '')}</textarea>
      <div id="dCalc" class="mute small" style="margin-top:6px"></div>
      <div class="btns"><button class="btn pri big" data-act="saveDay">Guardar</button></div>`, box => {
      const show = (id, on) => { box.querySelector(id).style.display = on ? '' : 'none'; };
      const locKm = () => { const o = box.querySelector('#dLoc').selectedOptions[0]; return o && o.dataset.km !== undefined && o.dataset.km !== '' ? U.num(o.dataset.km) : null; };
      let prevTipo = null;
      const upd = () => {
        const tp = val('dTipo');
        const T = U.TIPOS[tp];
        show('#dViaje', T.viaje); show('#dKmBox', U.VIAJA.includes(tp)); show('#dViajaBox', U.VIAJA.includes(tp));
        show('#dTimes', !U.VIAJA.includes(tp) && !U.SIN_TRABAJO.includes(tp)); show('#dEstudio', tp === 'estudio');
        box.querySelector('#dLocLbl').textContent = tp === 'regreso' ? 'Volviendo desde' : (tp === 'viaje' || tp === 'idavuelta') ? 'Destino' : 'Localidad';
        show('#dIdaHint', tp === 'viaje');
        // ida y vuelta: km por dos, con la cuenta a la vista
        const iv = tp === 'idavuelta', base = locKm();
        box.querySelector('#dKmLbl').textContent = iv ? 'Km totales (ida + vuelta)' : 'Km';
        if (prevTipo !== tp && base != null) { const k = U.num(val('dKm')); if (k == null || k === base || k === base * 2) box.querySelector('#dKm').value = iv ? base * 2 : base; }
        prevTipo = tp;
        const hint = box.querySelector('#dKmHint');
        hint.style.display = iv ? '' : 'none';
        hint.textContent = base != null ? `🔁 ${base} km × 2 (ida y vuelta) = ${base * 2} km` : 'Poné el total de km sumando la ida y la vuelta.';
        const c = U.calcDay({ tipo: tp, inicio: val('dIni'), fin: val('dFin'), salida: val('dSal'), llegada: val('dLle') }, s, S.cfg);
        box.querySelector('#dCalc').textContent = c.dur ? `Total ${U.fmtHs(c.dur)} hs${c.extra ? ` · ${U.fmtHs(c.extra)} hs extra` : ''}` : '';
      };
      box.querySelector('#dTipo').onchange = upd;
      clientPicker(box, 'dCli', { loc: 'dLoc', multi: true });
      for (const id of ['#dIni', '#dFin', '#dSal', '#dLle']) box.querySelector(id).oninput = upd;
      box.querySelector('#dLoc').onchange = e => {
        const o = e.target.selectedOptions[0]; if (o && o.dataset.km) box.querySelector('#dKm').value = val('dTipo') === 'idavuelta' ? U.num(o.dataset.km) * 2 : o.dataset.km;
        upd();
        const c = cl.find(x => x.localidad === e.target.value);
        if (c && !val('dCli')) box.querySelector('#dCli').value = String(c.clientes || '').split(',')[0].trim();
      };
      const tr = box.querySelector('#dTrip');
      if (tr) tr.onchange = async () => {
        const x = await DB.get('trips', tr.value); if (!x) return;
        if (x.localidad) { box.querySelector('#dLoc').value = x.localidad; box.querySelector('#dLoc').dispatchEvent(new Event('change')); }
        if (x.cliente) box.querySelector('#dCli').value = x.cliente;
        if (x.traslado) box.querySelector('#dTras').value = x.traslado;
      };
      upd();
    });
  }
  async function saveDay() {
    const tipo = val('dTipo');
    const T = U.TIPOS[tipo];
    const rec = { date: S.day, tipo, updated: Date.now(), obs: val('dObs') };
    if (U.VIAJA.includes(tipo)) {
      Object.assign(rec, { salida: val('dSal'), llegada: val('dLle'), km: U.num(val('dKm')) });
      if (tipo === 'idavuelta') { const o = document.querySelector('#dLoc').selectedOptions[0]; const b = o && o.dataset.km ? U.num(o.dataset.km) : null; if (b != null && rec.km === b * 2) rec.kmBase = b; }
      if (!rec.salida || !rec.llegada) return toast('Completá hora de salida y de llegada');
    } else if (!U.SIN_TRABAJO.includes(tipo)) {
      Object.assign(rec, { inicio: val('dIni'), fin: val('dFin') });
      if (!rec.inicio || !rec.fin) return toast('Completá inicio y fin de jornada');
    }
    if (T.viaje) {
      Object.assign(rec, { localidad: val('dLoc'), cliente: val('dCli'), tripId: val('dTrip') || null, traslado: val('dTras') });
      if (!rec.localidad) return toast('Elegí la localidad');
    }
    await DB.put('days', rec);
    // las órdenes de ese día que no tenían viaje quedan en el viaje del día (así no se cargan dos veces)
    if (rec.tripId) for (const v of (await DB.all('services')).filter(x => x.fecha === S.day && !x.tripId)) { v.tripId = rec.tripId; await DB.put('services', v); }
    if (tipo === 'estudio') await storePhotos('estudio', 'day:' + S.day);
    const sinFoto = tipo === 'estudio' && !(await photosOf('day:' + S.day)).length;
    closeSheet(); toast(sinFoto ? '⚠️ Guardado. Falta la foto del comprobante' : 'Día guardado ✓', 3500); render();
  }

  // =====================================================================
  // PESTAÑA VIAJES Y GASTOS
  // =====================================================================
  async function viewViajes() {
    if (S.tripId) return viewTrip(S.tripId);
    const list = await trips();
    const ex = await DB.all('expenses');
    const st = await visaEstado(), sinR = ex.filter(e => !e.rendido);
    let h = `<h2>Viajes</h2>
      <div class="banner warn">💳 Antes de salir: <b>anotá el saldo de la VISA</b> al crear el viaje.</div>
      <div class="btns"><button class="btn pri big" data-act="newTrip">➕ Nuevo viaje</button></div>
      <div class="card" data-act="goGastos" style="cursor:pointer"><div class="grow">💳 Saldo VISA: <b>${st ? U.money(st.saldo) : '—'}</b> · sin rendir: <b>${U.money(suma(sinR))}</b></div><div class="mute small">Gastos, saldo y rendiciones en la pestaña Gastos ›</div></div>`;
    if (!list.length) return h + '<div class="empty">Todavía no cargaste viajes.</div>';
    const row = t => {
      const tot = ex.filter(e => e.tripId === t.id).reduce((a, e) => a + (Number(e.monto) || 0), 0);
      return `<li data-act="openTrip" data-id="${t.id}"><div class="grow"><div class="t">${E(tripName(t))}</div>
        <div class="s">${U.ddmmyy(t.desde)}${t.hasta && t.hasta !== t.desde ? ' al ' + U.ddmm(t.hasta) : ''}${t.fechaAprox ? ' (aprox.)' : ''}${t.traslado ? ' · ' + E(t.traslado) : ''} · ${t.importado ? '📥 importado' : t.estado === 'cerrado' ? 'terminado' : 'en curso'}${t.saldoIda == null && !t.importado ? ' · ⚠️ falta saldo' : ''}${t.rendido && t.rendido.visa ? ' · ✅ rendido ' + U.ddmm(t.rendido.visa) : ''}</div></div>
        <span class="amount">${U.money(tot)}</span></li>`;
    };
    const open = list.filter(t => t.estado !== 'cerrado'), done = list.filter(t => t.estado === 'cerrado');
    if (open.length) h += `<h3>En curso</h3><div class="card"><ul class="list">${open.map(row).join('')}</ul></div>`;
    if (done.length) h += `<h3>Terminados</h3><div class="card"><ul class="list">${done.map(row).join('')}</ul></div>`;
    return h;
  }
  async function tripForm(t) {
    const cl = await clients();
    const opts = clientOptions(cl);
    const st = t ? null : await visaEstado();
    t = t || { desde: U.today(), hasta: U.today(), saldoIda: st ? st.saldo : null };
    openSheet(t.id ? 'Editar viaje' : 'Nuevo viaje', `
      ${t.id ? '' : '<div class="banner warn">⏰ <b>Recordatorio:</b> antes de salir, fijate el saldo disponible de la VISA de la empresa y anotalo acá abajo.</div>'}
      <label>Motivo (equipo / cliente)</label><input id="tMot" placeholder="Ej: AU700 Cura" value="${E(t.motivo || '')}">
      <label>Lugar de viaje</label><select id="tLoc"><option value="">— elegir —</option>${cl.map(c => `<option ${c.localidad === t.localidad ? 'selected' : ''}>${E(c.localidad)}</option>`).join('')}
        ${t.localidad && !cl.some(c => c.localidad === t.localidad) ? `<option selected>${E(t.localidad)}</option>` : ''}</select>
      <label>Medio de traslado</label><select id="tTras"><option value="">— elegir —</option>${U.TRASLADO_VIAJE.map(x => `<option ${x === t.traslado ? 'selected' : ''}>${x}</option>`).join('')}</select>
      <label>Cliente</label><input id="tCli" value="${E(t.cliente || '')}" placeholder="Tocá para ver los clientes del lugar">
      <div class="grid2"><div><label>Desde</label><input type="date" id="tDes" value="${E(t.desde)}"></div><div><label>Hasta</label><input type="date" id="tHas" value="${E(t.hasta || t.desde)}"></div></div>
      <label>💳 Saldo VISA al salir ($)</label><input inputmode="decimal" id="tSal" placeholder="Ej: 333969,17" value="${t.saldoIda ?? ''}">
      ${st ? `<div class="mute small">Completado con el saldo calculado (${E(st.A.txt)} menos los gastos con la VISA). Si en la tarjeta ves otro número, poné el real.</div>` : ''}
      <div class="btns"><button class="btn pri big" data-act="saveTrip" data-id="${t.id || ''}">Guardar viaje</button></div>`, box => {
      clientPicker(box, 'tCli', { loc: 'tLoc', multi: true });
      box.querySelector('#tLoc').onchange = e => { const c = cl.find(x => x.localidad === e.target.value); if (c && !val('tCli')) box.querySelector('#tCli').value = String(c.clientes || '').split(',')[0].trim(); };
    });
  }
  async function saveTrip(id) {
    const t = (id && await DB.get('trips', id)) || { id: DB.id(), estado: 'abierto', created: Date.now() };
    const sal = U.num(val('tSal'));
    if (sal !== t.saldoIda) t.saldoIdaTs = Date.now();
    Object.assign(t, { motivo: val('tMot'), localidad: val('tLoc'), traslado: val('tTras'), cliente: val('tCli'), desde: val('tDes'), hasta: val('tHas') || val('tDes'), saldoIda: sal });
    if (!t.desde) return toast('Poné la fecha del viaje');
    if (t.hasta < t.desde) t.hasta = t.desde;
    await DB.put('trips', t); closeSheet();
    toast(t.saldoIda == null ? '⚠️ Guardado. Acordate de anotar el saldo de la VISA' : 'Viaje guardado ✓', 3500);
    S.tab = 'viajes'; S.tripId = t.id; render();
  }
  async function viewTrip(id) {
    const t = await DB.get('trips', id);
    if (!t) { S.tripId = null; return viewViajes(); }
    const ex = (await DB.byIndex('expenses', 'tripId', id)).sort((a, b) => (a.fecha + a.created).localeCompare(b.fecha + b.created));
    const photos = (await DB.all('photos'));
    const svcs = (await DB.all('services')).filter(v => v.tripId === id);
    const visa = ex.filter(e => e.medio === 'visa').reduce((a, e) => a + (Number(e.monto) || 0), 0);
    const pers = ex.filter(e => e.medio !== 'visa').reduce((a, e) => a + (Number(e.monto) || 0), 0);
    const ajenos = await visaAjenos(t), ajTot = ajenos.reduce((a, e) => a + (Number(e.monto) || 0), 0);
    const esperado = t.saldoIda != null ? t.saldoIda - visa - ajTot : null;
    let h = `<button class="btn ghost" data-act="backTrips" style="width:auto;min-height:36px;padding:6px 12px">‹ Viajes</button>
      <h2>${E(tripName(t))}</h2><div class="mute">${U.ddmmyy(t.desde)}${t.hasta && t.hasta !== t.desde ? ' al ' + U.ddmmyy(t.hasta) : ''}${t.cliente ? ' · ' + E(t.cliente) : ''}${t.traslado ? ' · 🚘 ' + E(t.traslado) : ''} · <a href="#" data-act="editTrip" data-id="${id}">editar</a></div>`;
    if (t.importado) h += `<div class="banner ok" style="margin-top:10px">📥 Importado del resumen de viajes de BASE COMUN${t.fechaAprox ? ' (fecha aproximada)' : ''}. No se cargaron días, horas ni km.${t.historial ? `<div class="small">Casos del HISTORIAL: ${E(t.historial)}</div>` : ''}</div>`;
    else if (t.saldoIda == null) h += `<div class="banner warn" style="margin-top:10px">💳 <b>Falta el saldo de la VISA al salir.</b> Anotalo antes de gastar. <button class="btn pri" style="margin-top:8px" data-act="editTrip" data-id="${id}">Anotar saldo</button></div>`;
    h += `<div class="card" style="margin-top:10px"><div class="grid2">
      <div><div class="mute small">Saldo al ir</div><b>${t.saldoIda != null ? U.money(t.saldoIda) : '—'}</b></div>
      <div><div class="mute small">Gastos VISA</div><b>${U.money(visa)}</b></div>
      <div><div class="mute small">Saldo esperado</div><b>${esperado != null ? U.money(esperado) : '—'}</b></div>
      <div><div class="mute small">Saldo al volver</div><b>${t.saldoVuelta != null ? U.money(t.saldoVuelta) : '—'}</b></div>
      <div><div class="mute small">Gastos personales</div><b>${U.money(pers)}</b></div></div>
      ${ajenos.length ? `<div class="mute small" style="margin-top:6px">El saldo esperado también descuenta ${ajenos.length} gasto(s) con la VISA fuera de este viaje: ${U.money(ajTot)}.</div>` : ''}
      ${t.saldoVuelta != null && esperado != null && Math.abs(t.saldoVuelta - esperado) > 0.5 ? `<div class="banner bad" style="margin:10px 0 0">No coincide: falta cargar ${U.money(esperado - t.saldoVuelta)} en gastos VISA (o sobra).</div>` : ''}</div>
      <div class="btns"><button class="btn pri big" data-act="newExpense" data-trip="${id}">📸 Agregar gasto / ticket</button></div>
      ${ex.length ? (ex.every(e => e.rendido) ? '<div class="banner ok">✅ Todos los gastos del viaje están rendidos. Para volver a rendir alguno, abrilo y tocá "Desmarcar".</div>' : `<div class="banner warn">⏳ ${ex.filter(e => !e.rendido).length} gasto(s) del viaje sin rendir.</div>`) : ''}`;
    h += `<h3>Gastos (${ex.length})</h3><div class="card">${ex.length ? `<ul class="list">${ex.map(e => {
      const c = (U.CONCEPTOS.find(x => x[0] === e.concepto) || [, 'Otros'])[1];
      const ph = photos.filter(p => p.refId === e.id);
      return `<li data-act="editExpense" data-id="${e.id}"><div class="grow"><div class="t">${E(c)} ${ph.length ? '📷' : ''}</div><div class="s">${U.ddmm(e.fecha)} · ${e.medio === 'visa' ? 'VISA empresa' : 'Personal'}${e.nota ? ' · ' + E(e.nota) : ''} · ${e.rendido ? '✅ rendido ' + U.ddmm(e.rendido) : '⏳ sin rendir'}</div></div><span class="amount">${U.money(e.monto)}</span></li>`;
    }).join('')}</ul>` : '<div class="mute">Sin gastos todavía.</div>'}</div>`;
    h += `<h3>Órdenes de service del viaje</h3><div class="card">${svcs.length ? `<ul class="list">${svcs.map(v => `<li data-act="editService" data-id="${v.id}"><div class="grow"><div class="t">${E(v.cliente || '')} · ${E(v.equipo || '')}</div><div class="s">${U.ddmm(v.fecha)} · ${E(v.tipo || '')}</div></div>›</li>`).join('')}</ul>` : '<div class="mute">Ninguna todavía.</div>'}
      <div class="btns"><button class="btn" data-act="newService" data-trip="${id}">🛠️ Agregar hoja de service</button></div></div>`;
    h += `<h3>Al terminar el viaje</h3><div class="btns">
      ${t.estado !== 'cerrado' ? `<button class="btn ok big" data-act="finishTrip" data-id="${id}">🏁 Terminar viaje (anotar saldo al volver)</button>` : ''}
      <button class="btn" data-act="tripDays" data-id="${id}">📅 Cargar los días del viaje en la planilla de horas</button>
      ${ex.some(e => !e.rendido) ? `<button class="btn pri" data-act="rendirTrip" data-id="${id}">📊 Rendir los gastos de este viaje</button>` : ''}
      <button class="btn" data-act="zipTrip" data-id="${id}">🗂️ Carpeta del viaje con fotos (.zip)</button>
      ${t.estado === 'cerrado' ? `<button class="btn ghost" data-act="reopenTrip" data-id="${id}">Reabrir viaje</button>` : ''}
      <button class="btn bad" data-act="delTrip" data-id="${id}">Borrar viaje</button></div>`;
    return h;
  }
  async function expenseForm(tripId, e) {
    const tid = tripId || (e && e.tripId) || '';
    const t = tid ? await DB.get('trips', tid) : null;
    e = e || { tripId: tid || null, fecha: !t || (U.today() >= t.desde && U.today() <= (t.hasta || t.desde)) ? U.today() : t.desde, medio: 'visa', concepto: '' };
    const existing = e.id ? await photosOf(e.id) : [];
    pendingPhotos = [];
    openSheet(e.id ? 'Editar gasto' : (t ? 'Nuevo gasto' : 'Gasto sin viaje'), `
      ${t ? '' : `<div class="banner ok">💳 Gasto sin viaje (ej: compra de un insumo en ${E(S.cfg.sucursal || 'Bahía Blanca')}). Lo rendís cuando quieras desde la pestaña Gastos.</div>`}
      <div class="btns two"><button class="btn pri" data-act="addPhoto" data-cam="1">📷 Sacar foto del ticket</button><button class="btn" data-act="addPhoto">🖼️ Galería</button></div>
      <div class="thumbs" id="thumbs">${thumbsHTML(existing, [])}</div>
      <label>Concepto</label><div class="chips" id="xConc">${U.CONCEPTOS.map(c => `<button class="chip ${c[0] === e.concepto ? 'on' : ''}" data-act="pickChip" data-v="${c[0]}">${c[1]}</button>`).join('')}</div>
      <label>Monto ($)</label><input inputmode="decimal" id="xMonto" placeholder="0,00" value="${e.monto != null ? String(e.monto).replace('.', ',') : ''}">
      <label>Medio de pago</label><div class="seg" id="xMedio"><button data-act="pickSeg" data-v="visa" class="${e.medio === 'visa' ? 'on' : ''}">💳 VISA empresa</button><button data-act="pickSeg" data-v="personal" class="${e.medio !== 'visa' ? 'on' : ''}">👛 Personal</button></div>
      <label>Fecha</label><input type="date" id="xFecha" value="${E(e.fecha)}">
      <label>Nota (opcional)</label><input id="xNota" value="${E(e.nota || '')}" placeholder="Ej: YPF Azul">
      ${e.rendido ? `<div class="banner ok" style="margin-top:12px">✅ Rendido el ${U.ddmmyy(e.rendido)}${e.rendicion ? ' (rendición N° ' + E(String(e.rendicion).replace('R-', '')) + ')' : ''}. <a href="#" data-act="desmarcarGasto" data-id="${e.id}">Desmarcar para volver a rendirlo</a></div>` : ''}
      <div class="btns"><button class="btn pri big" data-act="saveExpense" data-id="${e.id || ''}" data-trip="${t ? t.id : ''}">Guardar gasto</button>
      ${!t && !e.rendido ? `<button class="btn" data-act="saveExpense" data-id="${e.id || ''}" data-trip="" data-rendir="1">📊 Guardar y rendir este gasto ahora</button>` : ''}
      ${e.id ? `<button class="btn bad" data-act="delExpense" data-id="${e.id}">Borrar gasto</button>` : ''}</div>`);
    expenseForm.existing = existing;
  }
  async function saveExpense(id, tripId, rendir) {
    const conc = document.querySelector('#xConc .chip.on');
    const medio = document.querySelector('#xMedio .on');
    const monto = U.num(val('xMonto'));
    if (!conc) return toast('Elegí el concepto');
    if (monto == null) return toast('Poné el monto');
    const e = (id && await DB.get('expenses', id)) || { id: DB.id(), tripId: tripId || null, created: Date.now() };
    Object.assign(e, { concepto: conc.dataset.v, monto, medio: medio ? medio.dataset.v : 'visa', fecha: val('xFecha'), nota: val('xNota') });
    if (!e.fecha) return toast('Poné la fecha');
    await DB.put('expenses', e);
    await storePhotos('ticket', e.id);
    closeSheet(); toast('Gasto guardado ✓'); render();
    if (rendir) { await rendirForm(); document.querySelectorAll('.rlChk').forEach(i => { i.checked = i.dataset.id === e.id; }); }
  }
  // saldo corrido de la VISA: en visa.js
  const { kx, cuentaDesde, visaAnclas, visaGastos, r2, visaEstado, visaSaldoAntes, visaAntesDe, visaAjenos, visaDetalle, detalleLocal, detalleTrip } = Visa;
  async function visaCard() {
    const st = await visaEstado();
    if (!st) return `<div class="card"><b>💳 Saldo VISA</b><div class="mute small">Todavía no hay ningún saldo anotado. Anotalo al crear un viaje o tocá "Corregir saldo".</div>
      <div class="btns"><button class="btn ghost" data-act="visaAjuste">✏️ Anotar saldo actual</button></div></div>`;
    return `<div class="card"><div class="mute small">💳 Saldo VISA actual (calculado)</div><div style="font-size:26px;font-weight:700">${U.money(st.saldo)}</div>
      <div class="mute small">${E(st.A.txt)}: ${U.money(st.A.saldo)}${st.deb.length ? ` − ${st.deb.length} gasto(s) con la VISA desde entonces: ${U.money(st.gastado)}` : ''}</div>
      ${st.deb.length ? `<details><summary class="mute small">Ver gastos restados</summary><ul class="list">${st.deb.map(e => `<li data-act="editExpense" data-id="${e.id}"><div class="grow"><div class="t">${E((U.CONCEPTOS.find(x => x[0] === e.concepto) || [, 'Otros'])[1])}${e.nota ? ' · ' + E(e.nota) : ''}</div><div class="s">${U.ddmm(e.fecha)} · ${e.tripId ? 'en viaje' : 'sin viaje'}</div></div><span class="amount">${U.money(e.monto)}</span></li>`).join('')}</ul></details>` : ''}
      <div class="btns"><button class="btn ghost" data-act="visaAjuste">✏️ Corregir saldo (recarga o diferencia)</button></div></div>`;
  }
  function visaAjusteForm() {
    openSheet('Corregir saldo de la VISA', `
      <div class="mute">Anotá el saldo real que ves ahora (por ejemplo después de una recarga). Desde acá la app sigue restando los gastos nuevos con la VISA.</div>
      <label>Saldo real ($)</label><input inputmode="decimal" id="vaSal" placeholder="Ej: 333969,17">
      <label>Fecha</label><input type="date" id="vaFec" value="${U.today()}">
      <label>Nota (opcional)</label><input id="vaNota" placeholder="Ej: recarga de la empresa">
      <div class="btns"><button class="btn pri big" data-act="visaAjusteSave">Guardar saldo</button></div>`);
  }
  // ---------- rendición de gastos sin viaje ----------
  function tripLocal(list, saldoAntes) {
    const f = list.map(e => e.fecha).sort();
    return { motivo: list.length === 1 && list[0].nota ? list[0].nota : 'Gastos sin viaje', localidad: S.cfg.sucursal || 'Bahia Blanca', desde: f[0] || U.today(), hasta: f[f.length - 1] || U.today(), presentacion: U.today(), saldoIda: saldoAntes ?? null };
  }
  function rlAplicar() {
    const d = val('rlDes'), h = val('rlHas');
    document.querySelectorAll('.rlChk').forEach(i => { i.checked = (!d || i.dataset.f >= d) && (!h || i.dataset.f <= h); });
  }

  // =====================================================================
  // PESTAÑA GASTOS: saldo de la VISA, lo gastado, lo rendido y "Rendir ahora"
  // =====================================================================
  const concNom = e => (U.CONCEPTOS.find(x => x[0] === e.concepto) || [, 'Otros'])[1];
  const suma = l => Math.round(l.reduce((a, e) => a + (Number(e.monto) || 0), 0) * 100) / 100;
  async function rendiciones() { return (((await DB.get('settings', 'rendiciones')) || {}).value || []).slice().sort((a, b) => b.n - a.n); }
  async function saveRendiciones(l) { await DB.put('settings', { key: 'rendiciones', value: l }); }
  async function viewGastos() {
    const ex = await DB.all('expenses'), tr = await DB.all('trips'), rs = await rendiciones();
    const tName = id => { const t = tr.find(x => x.id === id); return t ? tripName(t) : 'viaje borrado'; };
    const hoy = U.today(), sem = U.addDays(hoy, -6), P = U.periodRange(U.periodOf(hoy, S.cfg.cierre), S.cfg.cierre);
    const pend = ex.filter(e => !e.rendido), rendidos = ex.filter(e => e.rendido);
    const hasta = rendidos.map(e => e.fecha).sort().pop();
    const F = S.gF = S.gF || { estado: 'pend', medio: 'todos', desde: '', hasta: '' };
    const L = ex.filter(e => (F.estado === 'todos' || (F.estado === 'pend' ? !e.rendido : e.rendido)) && (F.medio === 'todos' || (F.medio === 'visa' ? e.medio === 'visa' : e.medio !== 'visa'))
      && (!F.desde || e.fecha >= F.desde) && (!F.hasta || e.fecha <= F.hasta)).sort((a, b) => (b.fecha + (b.created || 0)).localeCompare(a.fecha + (a.created || 0)));
    let h = `<h2>Gastos y rendiciones</h2>${await visaCard()}
      <div class="kpis k4"><div class="kpi"><b>${U.money(suma(ex.filter(e => e.fecha >= sem && e.fecha <= hoy)))}</b><span>gastado en 7 días</span></div>
      <div class="kpi"><b>${U.money(suma(ex.filter(e => e.fecha >= P.start && e.fecha <= P.end)))}</b><span>gastado en ${E(P.mesFin)}</span></div>
      <div class="kpi"><b>${U.money(suma(pend.filter(e => e.medio === 'visa')))}</b><span>VISA sin rendir</span></div>
      <div class="kpi"><b>${U.money(suma(pend.filter(e => e.medio !== 'visa')))}</b><span>personal sin rendir</span></div></div>
      <div class="banner ${pend.length ? 'warn' : 'ok'}">${hasta ? `✅ Rendido hasta el <b>${U.ddmmyy(hasta)}</b>.` : 'Todavía no rendiste nada desde la app.'} ${pend.length ? `Faltan rendir ${pend.length} gasto(s), desde el ${U.ddmm(pend.map(e => e.fecha).sort()[0])}.` : 'No hay nada pendiente.'}</div>
      <div class="btns two"><button class="btn pri big" data-act="rendirForm">📊 Rendir ahora</button><button class="btn big" data-act="newExpense" data-trip="">➕ Gasto sin viaje</button></div>
      <div class="seg" style="margin-top:12px">${[['pend', 'Sin rendir'], ['rend', 'Rendidos'], ['todos', 'Todos']].map(([k, l]) => `<button data-act="gFiltro" data-k="estado" data-v="${k}" class="${F.estado === k ? 'on' : ''}">${l}</button>`).join('')}</div>
      <div class="seg" style="margin-top:6px">${[['todos', 'Todo'], ['visa', '💳 VISA'], ['personal', '👛 Personal']].map(([k, l]) => `<button data-act="gFiltro" data-k="medio" data-v="${k}" class="${F.medio === k ? 'on' : ''}">${l}</button>`).join('')}</div>
      <div class="grid2"><div><label>Desde</label><input type="date" id="gDes" value="${E(F.desde)}"></div><div><label>Hasta</label><input type="date" id="gHas" value="${E(F.hasta)}"></div></div>`;
    h += `<h3>${L.length} gasto(s) · ${U.money(suma(L))}</h3><div class="card">${L.length ? `<ul class="list">${L.map(e => `<li data-act="editExpense" data-id="${e.id}"><div class="grow"><div class="t">${E(concNom(e))}${e.nota ? ' · ' + E(e.nota) : ''}</div>
      <div class="s">${U.ddmm(e.fecha)} · ${e.medio === 'visa' ? '💳 VISA' : '👛 Personal'} · ${e.tripId ? '🚗 ' + E(tName(e.tripId)) : 'sin viaje'} · ${e.rendido ? `✅ rendido ${U.ddmm(e.rendido)}${e.rendicion ? ' (N° ' + E(String(e.rendicion).replace('R-', '')) + ')' : ''}` : '⏳ sin rendir'}</div></div><span class="amount">${U.money(e.monto)}</span></li>`).join('')}</ul>` : '<div class="mute">No hay gastos con este filtro.</div>'}</div>`;
    if (L.length) {
      const por = {}; for (const e of L) por[concNom(e)] = (por[concNom(e)] || 0) + (Number(e.monto) || 0);
      h += `<details class="card"><summary><b>Resumen por concepto</b> <span class="mute small">(de la lista de arriba)</span></summary><ul class="list">${Object.entries(por).sort((a, b) => b[1] - a[1]).map(([k, v]) => `<li><div class="grow">${E(k)}</div><span class="amount">${U.money(v)}</span></li>`).join('')}</ul></details>`;
    }
    h += `<h3>Rendiciones hechas</h3><div class="card">${rs.length ? `<ul class="list">${rs.map(r => `<li data-act="verRendicion" data-id="${r.id}"><div class="grow"><div class="t">N° ${r.n} · ${U.ddmmyy(r.fecha)}</div>
      <div class="s">del ${U.ddmm(r.desde)} al ${U.ddmm(r.hasta)} · ${r.ids.length} gasto(s) · ${r.archivos.length} planilla(s)</div></div><span class="amount">${U.money(r.total)}</span></li>`).join('')}</ul>` : '<div class="mute">Todavía ninguna. Tocá "Rendir ahora" cuando quieras.</div>'}</div>`;
    return h;
  }
  // formulario "Rendir ahora": período + gastos sin rendir, agrupados por viaje
  async function rendirForm(opt = {}) {
    const ex = (await DB.all('expenses')).filter(e => !e.rendido && (!opt.tripId || e.tripId === opt.tripId)).sort((a, b) => a.fecha.localeCompare(b.fecha));
    if (!ex.length) return toast(opt.tripId ? 'Los gastos de este viaje ya están rendidos' : 'No hay gastos sin rendir');
    const tr = await DB.all('trips'), rs = await rendiciones();
    const tName = id => { const t = tr.find(x => x.id === id); return t ? tripName(t) + ' · ' + U.ddmm(t.desde) : 'Viaje'; };
    const grupos = {}; for (const e of ex) (grupos[e.tripId || ''] = grupos[e.tripId || ''] || []).push(e);
    const ult = rs.length ? rs[0].hasta : '';
    openSheet(opt.tripId ? 'Rendir este viaje' : 'Rendir gastos', `
      <div class="mute">Sale <b>una planilla oficial por viaje</b> y <b>una aparte para los gastos sin viaje</b>, separadas por medio de pago (VISA empresa o personal). Destildá lo que no quieras incluir.</div>
      <div class="grid2"><div><label>Desde</label><input type="date" id="rlDes" value="${ex[0].fecha}"></div><div><label>Hasta</label><input type="date" id="rlHas" value="${U.today()}"></div></div>
      <div class="chips" style="margin-top:8px">${ult ? `<button class="chip" data-act="rlRango" data-desde="${U.addDays(ult, 1)}">Desde la última rendición</button>` : ''}<button class="chip" data-act="rlRango" data-d="7">Última semana</button><button class="chip" data-act="rlRango" data-d="15">Últimos 15 días</button><button class="chip" data-act="rlRango" data-d="0">Todo lo pendiente</button></div>
      <label style="display:flex;gap:10px;align-items:center;color:var(--ink)"><input type="checkbox" id="rlVisa" style="width:22px;height:22px" checked> 💳 VISA empresa</label>
      <label style="display:flex;gap:10px;align-items:center;color:var(--ink);margin-top:4px"><input type="checkbox" id="rlPers" style="width:22px;height:22px" checked> 👛 Gastos personales (reintegro)</label>
      ${Object.entries(grupos).map(([tid, l]) => `<h3 style="margin:14px 0 4px">${tid ? '🚗 ' + E(tName(tid)) : '🏠 Sin viaje'}</h3><div class="card"><ul class="list">${l.map(e => `<li><label style="display:flex;gap:10px;align-items:center;margin:0;color:var(--ink);font-size:15px;width:100%">
        <input type="checkbox" class="rlChk" data-id="${e.id}" data-m="${e.medio === 'visa' ? 'visa' : 'personal'}" data-f="${e.fecha}" style="width:22px;height:22px;flex:none" checked>
        <span class="grow">${U.ddmm(e.fecha)} · ${E(concNom(e))}${e.nota ? ' · ' + E(e.nota) : ''}<div class="mute small">${e.medio === 'visa' ? 'VISA empresa' : 'Personal'}</div></span>
        <span class="amount">${U.money(e.monto)}</span></label></li>`).join('')}</ul></div>`).join('')}
      <div class="btns"><button class="btn pri big" data-act="rendirGo">📊 Armar las planillas</button></div>`, box => {
      box.querySelector('#rlDes').onchange = rlAplicar; box.querySelector('#rlHas').onchange = rlAplicar;
    });
  }
  // detalle del saldo para una parte de los gastos de un viaje (los demás del viaje cuentan para el saldo pero no salen en esta rendición)
  async function detalleTripParte(t, todos, parte) {
    if (t.saldoIda == null) return null;
    const own = todos.filter(e => e.medio === 'visa' && Number(e.monto));
    return visaDetalle({ saldo: t.saldoIda, fecha: t.desde, txt: `saldo al salir a ${t.localidad || t.motivo || 'viaje'} (${U.ddmm(t.desde)})` }, own.concat(await visaAjenos(t)), parte);
  }
  // arma una planilla por viaje (y una para los sin viaje) por medio de pago
  async function armarRendicion(list) {
    const files = [], tr = await DB.all('trips');
    const grupos = {}; for (const e of list) (grupos[e.tripId || ''] = grupos[e.tripId || ''] || []).push(e);
    for (const [tid, l] of Object.entries(grupos)) for (const medio of ['visa', 'personal']) {
      const m = l.filter(e => (e.medio === 'visa') === (medio === 'visa')).map(e => Object.assign({}, e, { medio: medio === 'visa' ? 'visa' : e.medio }));
      if (!m.length) continue;
      if (tid) {
        const t = tr.find(x => x.id === tid); if (!t) continue;
        const todos = await DB.byIndex('expenses', 'tripId', tid);
        const det = medio === 'visa' ? await detalleTripParte(t, todos, m) : null;
        const completo = todos.filter(e => (e.medio === 'visa') === (medio === 'visa')).length === m.length;
        const first = det && det.rows.find(r => r.enEsta);
        const tt = completo ? t : Object.assign({}, t, { saldoIda: first ? first.antes : t.saldoIda, saldoVuelta: null, motivo: (t.motivo || '') + ' (parcial)' });
        const r = await XL.buildRendicion({ trip: Object.assign({}, tt, { presentacion: U.today() }), expenses: m.map(e => Object.assign({}, e, { medio })), medio, cfg: S.cfg, detalle: det });
        files.push({ r, carpeta: U.safe(`${t.desde} ${t.localidad || ''} - ${t.motivo || 'viaje'}`), ids: m.map(e => e.id), tid, medio, sinSaldo: medio === 'visa' && (tt.saldoIda == null || tt.saldoIda === '') ? tripName(t) : '' });
      } else {
        const sal = medio === 'visa' ? await visaAntesDe(m) : null;
        const r = await XL.buildRendicion({ trip: tripLocal(m, sal), expenses: m.map(e => Object.assign({}, e, { medio })), medio, cfg: S.cfg, detalle: medio === 'visa' ? await detalleLocal(m) : null });
        files.push({ r, carpeta: 'Gastos sin viaje', ids: m.map(e => e.id), tid: '', medio, sinSaldo: medio === 'visa' && sal == null ? 'gastos sin viaje' : '' });
      }
    }
    return files;
  }
  async function rendirGo() {
    const ids = [...document.querySelectorAll('.rlChk')].filter(i => i.checked && ((i.dataset.m === 'visa' && $('#rlVisa').checked) || (i.dataset.m !== 'visa' && $('#rlPers').checked))).map(i => i.dataset.id);
    if (!ids.length) return toast('No hay gastos tildados');
    if (!S.cfg.empleado) toast('Tip: poné tu nombre en Más → Ajustes');
    const list = []; for (const id of ids) { const e = await DB.get('expenses', id); if (e) list.push(e); }
    const files = await armarRendicion(list);
    if (!files.length) return toast('No se pudo armar ninguna planilla');
    const faltan = files.filter(x => x.sinSaldo).map(x => x.sinSaldo);
    if (faltan.length && !ask(`⚠️ No hay ningún saldo de la VISA anotado para calcular el "saldo antes" (E31) de: ${faltan.join(', ')}.\n\nAnotá el saldo en Gastos → Corregir saldo (o en el viaje) y volvé a armarla.\n\n¿Querés armarla igual con E31 vacío?`)) return;
    const rs = await rendiciones(), n = (rs.length ? rs[0].n : 0) + 1, f = list.map(e => e.fecha).sort();
    const nombre = U.safe(`Rendicion ${n} - ${U.ddmm(f[0]).replace('/', '-')} al ${U.ddmm(f[f.length - 1]).replace('/', '-')}`);
    let blob, filename;
    if (files.length === 1) { blob = xblob(files[0].r.buffer); filename = files[0].r.filename; }
    else {
      const zip = new JSZip(), z = zip.folder(nombre);
      for (const x of files) z.folder(x.carpeta).file(x.r.filename, x.r.buffer);
      for (const e of list) for (const p of await photosOf(e.id)) { const d = await describePhoto(p); z.folder(e.tripId ? files.find(x => x.tid === e.tripId).carpeta : 'Gastos sin viaje').folder('Tickets').file(d ? d.name : p.id + '.jpg', p.blob); }
      blob = await zip.generateAsync({ type: 'blob' }); filename = nombre + '.zip';
    }
    const total = suma(list);
    if (ask(`Rendición N° ${n} lista: ${files.length} planilla(s), ${list.length} gasto(s), ${U.money(total)}.\n\n¿Marco estos gastos como rendidos? (después se puede deshacer)`)) {
      const hoy = U.today(), rid = 'R-' + n;
      for (const e of list) { e.rendido = hoy; e.rendicion = rid; await DB.put('expenses', e); }
      for (const x of files) if (x.tid) {
        const t = await DB.get('trips', x.tid), todos = await DB.byIndex('expenses', 'tripId', x.tid);
        if (t && todos.filter(e => (e.medio === 'visa') === (x.medio === 'visa')).every(e => e.rendido)) { t.rendido = Object.assign({}, t.rendido, { [x.medio]: hoy }); await DB.put('trips', t); }
      }
      rs.push({ id: rid, n, fecha: hoy, desde: f[0], hasta: f[f.length - 1], ids: list.map(e => e.id), total, archivos: files.map(x => x.r.filename) });
      await saveRendiciones(rs);
    }
    closeSheet(); await render();
    const P = U.periodRange(U.periodOf(f[f.length - 1], S.cfg.cierre), S.cfg.cierre);
    offerFile(blob, filename, `${P.key} ${P.mesFin}/Rendiciones`);
  }
  async function verRendicion(id) {
    const r = (await rendiciones()).find(x => x.id === id); if (!r) return;
    const ex = []; for (const i of r.ids) { const e = await DB.get('expenses', i); if (e) ex.push(e); }
    openSheet(`Rendición N° ${r.n}`, `<div class="mute">Hecha el ${U.ddmmyy(r.fecha)} · gastos del ${U.ddmmyy(r.desde)} al ${U.ddmmyy(r.hasta)} · ${U.money(r.total)}</div>
      <div class="card" style="margin-top:8px"><ul class="list">${ex.map(e => `<li data-act="editExpense" data-id="${e.id}"><div class="grow"><div class="t">${E(concNom(e))}${e.nota ? ' · ' + E(e.nota) : ''}</div><div class="s">${U.ddmm(e.fecha)} · ${e.medio === 'visa' ? 'VISA' : 'Personal'}${e.rendicion === r.id ? '' : ' · ⚠️ ya no está en esta rendición'}</div></div><span class="amount">${U.money(e.monto)}</span></li>`).join('')}</ul></div>
      <div class="mute small">Planillas: ${r.archivos.map(E).join(' · ')}</div>
      <div class="btns"><button class="btn pri" data-act="rendRebajar" data-id="${r.id}">⬇️ Volver a armar las planillas</button>
      <button class="btn bad" data-act="rendDeshacer" data-id="${r.id}">↩️ Deshacer rendición (vuelven a "sin rendir")</button></div>`);
  }
  async function rendDeshacer(id) {
    const rs = await rendiciones(), r = rs.find(x => x.id === id); if (!r) return;
    if (!ask(`¿Deshacer la rendición N° ${r.n}?\n\nLos ${r.ids.length} gastos vuelven a "sin rendir" y la podés hacer de nuevo.`)) return;
    for (const i of r.ids) { const e = await DB.get('expenses', i); if (e && e.rendicion === id) { delete e.rendido; delete e.rendicion; await DB.put('expenses', e); if (e.tripId) { const t = await DB.get('trips', e.tripId); if (t && t.rendido) { delete t.rendido[e.medio === 'visa' ? 'visa' : 'personal']; if (!Object.keys(t.rendido).length) delete t.rendido; await DB.put('trips', t); } } } }
    await saveRendiciones(rs.filter(x => x.id !== id));
    closeSheet(); toast(`Rendición N° ${r.n} deshecha`); render();
  }
  async function rendRebajar(id) {
    const r = (await rendiciones()).find(x => x.id === id); if (!r) return;
    const list = []; for (const i of r.ids) { const e = await DB.get('expenses', i); if (e) list.push(e); }
    const files = await armarRendicion(list); if (!files.length) return toast('No hay gastos');
    let blob, filename;
    if (files.length === 1) { blob = xblob(files[0].r.buffer); filename = files[0].r.filename; }
    else { const zip = new JSZip(), z = zip.folder(`Rendicion ${r.n}`); for (const x of files) z.folder(x.carpeta).file(x.r.filename, x.r.buffer); blob = await zip.generateAsync({ type: 'blob' }); filename = `Rendicion ${r.n}.zip`; }
    offerFile(blob, filename);
  }
  async function finishTrip(id) {
    const t = await DB.get('trips', id);
    const ex = await DB.byIndex('expenses', 'tripId', id);
    const visa = ex.filter(e => e.medio === 'visa').reduce((a, e) => a + (Number(e.monto) || 0), 0);
    const aj = (await visaAjenos(Object.assign({}, t, { hasta: U.today() > (t.hasta || '') ? U.today() : t.hasta }))).reduce((a, e) => a + (Number(e.monto) || 0), 0);
    openSheet('Terminar viaje', `
      <div class="banner warn">💳 Fijate el saldo de la VISA ahora y anotalo.</div>
      ${t.saldoIda != null ? `<div class="mute">Saldo al ir ${U.money(t.saldoIda)} − gastos VISA ${U.money(visa)}${aj ? ` − otros gastos VISA ${U.money(aj)}` : ''} = <b>${U.money(t.saldoIda - visa - aj)}</b> esperado</div>` : ''}
      <label>Saldo VISA al volver ($)</label><input inputmode="decimal" id="fSal" value="${t.saldoVuelta ?? ''}">
      <label>Fecha de vuelta</label><input type="date" id="fHas" value="${E(t.hasta || U.today())}">
      <div class="btns"><button class="btn ok big" data-act="saveFinish" data-id="${id}">Terminar viaje</button></div>`);
  }
  async function tripDays(id) {
    const t = await DB.get('trips', id);
    const cl = (await clients()).find(c => c.localidad === t.localidad);
    const fin = t.hasta || t.desde;
    let n = 0;
    for (let s = t.desde; s <= fin; s = U.addDays(s, 1)) {
      const old = await DB.get('days', s);
      if (old && old.tipo !== 'normal') continue; // no pisamos lo que ya cargaste a mano
      const tipo = t.desde === fin ? 'idavuelta' : s === t.desde ? 'viaje' : (s === fin ? 'regreso' : 'otra');
      const rec = { date: s, tipo, localidad: t.localidad, cliente: t.cliente || '', tripId: id, traslado: t.traslado || '', obs: old ? old.obs || '' : '', updated: Date.now() };
      if (tipo === 'otra') Object.assign(rec, { inicio: S.cfg.inicio, fin: S.cfg.fin });
      else if (tipo === 'idavuelta') Object.assign(rec, { km: cl && cl.km != null ? cl.km * 2 : null, kmBase: cl ? cl.km : null, salida: S.cfg.inicio, llegada: '' });
      else Object.assign(rec, { km: cl ? cl.km : null, salida: tipo === 'viaje' ? S.cfg.inicio : '', llegada: tipo === 'viaje' ? S.cfg.fin : '' });
      await DB.put('days', rec);
      n++;
    }
    toast(n ? `${n} día(s) cargados: ida, días en ${t.localidad || 'la localidad'} y vuelta. Completá las horas de salida y llegada en la pestaña Día.` : 'Esos días ya estaban cargados', 5000);
  }
  async function tripZip(id) {
    const t = await DB.get('trips', id);
    const ex = await DB.byIndex('expenses', 'tripId', id);
    const zip = new JSZip();
    const base = U.safe(`${t.desde} ${t.localidad || ''} - ${t.motivo || 'viaje'}`);
    const f = zip.folder(base);
    for (const medio of ['visa', 'personal']) {
      if (medio === 'personal' && !ex.some(e => e.medio === 'personal')) continue;
      const r = await XL.buildRendicion({ trip: t, expenses: ex, medio, cfg: S.cfg, detalle: medio === 'visa' ? await detalleTrip(t, ex) : null });
      f.file(r.filename, r.buffer);
    }
    const tk = f.folder('Tickets');
    for (const e of ex) for (const p of await photosOf(e.id)) { const d = await describePhoto(p); tk.file(d ? d.name : p.id + '.jpg', p.blob); }
    const svcs = (await DB.all('services')).filter(v => v.tripId === id);
    if (svcs.length) await addServicesToZip(f.folder('Services'), svcs, `Services del viaje ${tripName(t)}`);
    return { blob: await zip.generateAsync({ type: 'blob' }), filename: base + '.zip' };
  }

  // =====================================================================
  // PESTAÑA SERVICES
  // =====================================================================
  async function viewServices() {
    const list = (await DB.all('services')).sort((a, b) => (b.fecha + b.created).localeCompare(a.fecha + a.created));
    const photos = await DB.all('photos');
    let h = `<h2>Órdenes de service</h2><div class="btns"><button class="btn pri big" data-act="newService">➕ Nueva orden de service</button></div>`;
    if (!list.length) return h + '<div class="empty">Todavía no cargaste órdenes.<br>Cada vez que visites un cliente, cargá la orden y sacale foto a la hoja firmada.</div>';
    const abiertas = list.filter(v => U.estadoDe(v) !== 'Resuelto' && v.problema);
    if (abiertas.length) h += `<h3>🟡 Sin terminar <span class="mute small">(${abiertas.length})</span></h3><div class="card"><ul class="list">${abiertas.map(v => `<li data-act="editService" data-id="${v.id}"><div class="grow"><div class="t">${E(v.cliente || 'Sin cliente')} · ${E(v.modelo || v.equipo || '')}</div>
      <div class="s">${U.ddmm(v.fecha)} · ${E(U.estadoDe(v))} · ${E(String(v.problema).slice(0, 70))}</div></div>›</li>`).join('')}</ul></div>
      <div class="mute small">Si volvés por el mismo problema otro día, hacé la orden nueva (es otra hoja firmada) y tocá "🔗 Es la continuación": quedan juntas como un solo problema.</div>`;
    const groups = {};
    for (const v of list) (groups[U.periodOf(v.fecha, S.cfg.cierre)] = groups[U.periodOf(v.fecha, S.cfg.cierre)] || []).push(v);
    for (const [k, vs] of Object.entries(groups)) {
      const P = U.periodRange(k, S.cfg.cierre);
      h += `<h3>${P.mesFin} ${P.year} <span class="mute small">(${vs.length})</span></h3><div class="card"><ul class="list">${vs.map(v => {
        const ph = photos.filter(p => p.refId === v.id), rm = photos.filter(p => p.refId === 'rem:' + v.id);
        return `<li data-act="editService" data-id="${v.id}"><div class="grow"><div class="t">${E(v.cliente || 'Sin cliente')} · ${E(v.equipo || '')}</div>
          <div class="s">${U.ddmm(v.fecha)} · ${E(v.tipo || '')}${v.traslado ? ' · ' + E(v.traslado) : ''} · ${baseIcon(v)} ${ph.length ? `📷 ${ph.length} ${ph.every(p => p.synced) ? '☁️' : '⏳'}` : '⚠️ sin foto firmada'}${rm.length ? ` · 🧾 ${rm.length}` : ''}</div></div>›</li>`;
      }).join('')}</ul></div>`;
    }
    return h;
  }
  // ---------- registro técnico en BASE COMUN ----------
  // campos que, si cambian, se vuelven a mandar (en NOTAS queda una entrada nueva de "actualización")
  const BASE_KEYS = ['fecha', 'cliente', 'localidad', 'marca', 'modelo', 'serie', 'tipo', 'codigoError', 'problema', 'causa', 'tareas', 'piezas', 'estado', 'etiquetas', 'tiempoTrabajo', 'traslado'];
  const baseSig = v => JSON.stringify(BASE_KEYS.map(k => v[k] || ''));
  // qué cambió desde lo último que se mandó a BASE COMUN (para "Modificación N" en NOTAS)
  const BASE_LBL = { fecha: 'Fecha', cliente: 'Cliente', localidad: 'Localidad', marca: 'Marca', modelo: 'Modelo', serie: 'N° de serie', tipo: 'Tipo', codigoError: 'Código de error',
    problema: 'Síntoma', causa: 'Causa', tareas: 'Solución', piezas: 'Repuestos', estado: 'Estado', etiquetas: 'Etiquetas', tiempoTrabajo: 'Tiempo de trabajo', traslado: 'Traslado' };
  function cambiosBase(v) {
    let prev; try { prev = JSON.parse(v.baseSig || 'null'); } catch (e) { prev = null; }
    if (!Array.isArray(prev)) return [];
    const now = JSON.parse(baseSig(v));
    return BASE_KEYS.map((k, i) => ({ campo: BASE_LBL[k] || k, antes: String(prev[i] || ''), ahora: String(now[i] || '') })).filter(c => c.antes !== c.ahora);
  }
  const baseIcon = v => v.baseOff ? '' : v.basePend ? '⏳📚' : v.baseAt ? '📚' : '';
  // clientes, equipos y modelos: en datos.js
  Datos.init({ indice: () => S.indice, equipos: () => S.equipos });
  const { norm, oficial, simp, toks, mismoCliente, codCliente, mismoCli, nombreCli, modeloOf, nsx, nsz, serieParecida, mismoEquipo } = Datos;
  async function loadIndice() {
    const x = await DB.get('settings', 'indice'); S.indice = x ? x.value : [];
    const y = await DB.get('settings', 'equipos'); S.equipos = y ? y.value : [];
  }
  async function refreshIndice(force) {
    if (!Drive.configured(S.cfg) || !navigator.onLine) return;
    if (!force && Date.now() - (S.cfg.lastIndice || 0) < 864e5 && (S.equipos.length || S.eqTried)) return;
    S.eqTried = true;
    try {
      S.indice = await Drive.indice(S.cfg);
      await DB.put('settings', { key: 'indice', value: S.indice });
      S.cfg.lastIndice = Date.now(); await saveCfg();
      let eqMsg = '';
      try { S.equipos = await Drive.equipos(S.cfg); await DB.put('settings', { key: 'equipos', value: S.equipos }); eqMsg = ` · ${S.equipos.length} equipo(s) en clientes`; }
      catch (e) { eqMsg = ` · equipos en clientes: ${e.message}`; }
      if (force) toast(`Lista de equipos actualizada: ${S.indice.length} modelo(s) en el INDICE${eqMsg}`, 5000);
    } catch (e) { if (force) toast('No se pudo leer el INDICE: ' + e.message, 6000); }
  }

  // ---------- equipos por cliente (app "Equipos en clientes" + lo ya cargado) ----------
  const retirado = e => /retirad|baja/i.test(e.estado || '');
  async function equiposLista() {
    const raw = [];
    const add = (e, src) => {
      if (!e.modelo) return;
      const marca = e.proveedor || e.marca || '';
      raw.push({ cliente: src === 'app' ? nombreCli(e) : (e.cliente || ''), localidad: e.localidad || '', marca, modelo: modeloOf(marca, e.modelo), serie: e.serie || '', estado: e.estado || '', src });
    };
    const ret = [];
    for (const e of S.equipos) if (retirado(e)) add(e, 'ret'); else add(e, 'app');
    for (const v of await DB.all('services')) add(v, 'service');
    for (const p of await DB.all('problemas')) add(p, 'problema');
    for (const h of S.hist) if (!anulada(h)) add(h, 'hist');
    for (let i = raw.length - 1; i >= 0; i--) if (raw[i].src === 'ret') ret.push(raw.splice(i, 1)[0]);
    // sin repetidos: misma serie (sin signos ni ceros adelante) = uno; serie acortada (final o principio de otra) del mismo cliente y modelo = uno, gana la completa;
    // sin N° de serie se junta con el del mismo modelo y mismo cliente (aunque esté escrito distinto)
    const mismoCM = (x, e) => nsx(x.modelo) === nsx(e.modelo) && (!e.cliente || !x.cliente || mismoCli(x.cliente, e.cliente));
    const out = [];
    for (const e of raw.filter(x => x.serie).concat(raw.filter(x => !x.serie))) {
      const igual = e.serie ? (out.find(x => x.serie && nsz(x.serie) === nsz(e.serie)) || out.find(x => x.serie && serieParecida(x.serie, e.serie) && mismoCM(x, e)))
        : out.find(x => mismoCM(x, e));
      if (igual) {
        if (e.serie && igual.src !== 'app' && nsz(e.serie).length > nsz(igual.serie).length) igual.serie = e.serie;
        for (const k of ['localidad', 'marca', 'cliente']) if (!igual[k] && e[k]) igual[k] = e[k];
        continue;
      }
      out.push(e);
    }
    // los retirados (estado "Retirado" en Equipos en clientes) no se ofrecen, ni lo cargado con esa serie
    const esRet = e => ret.some(r => mismoCM(r, e) && (!r.serie || !e.serie || serieParecida(r.serie, e.serie)));
    return out.filter(e => !esRet(e));
  }
  // serie acortada o mal escrita → la completa (la de Equipos en clientes, o la más larga conocida del mismo cliente y modelo)
  async function serieOficial(v, all) {
    if (!v.serie || !v.cliente) return v.serie || '';
    all = all || await equiposLista();
    const mod = nsx(modeloOf(v.marca || v.proveedor, v.modelo));
    const m = all.find(e => e.serie && nsx(e.serie) !== nsx(v.serie) && serieParecida(e.serie, v.serie) && nsx(e.modelo) === mod && mismoCli(e.cliente, v.cliente));
    return m && nsx(m.serie).length >= nsx(v.serie).length ? m.serie : v.serie;
  }
  // al abrir la app: corrige las series cortas de órdenes y problemas guardados (y si ya estaban en BASE COMUN, manda la corrección)
  async function corregirSeries() {
    const all = await equiposLista(); let n = 0;
    for (const st of ['services', 'problemas']) for (const v of await DB.all(st)) {
      const s = await serieOficial(v, all); if (!v.serie || s === v.serie) continue;
      v.serie = s; n++;
      if ((v.baseAt || v.basePend) && !v.baseOff && baseSig(v) !== v.baseSig) { v.basePend = true; v.baseSigPend = baseSig(v); }
      await DB.put(st, v);
    }
    return n;
  }
  async function equiposDe(cli, loc) {
    const all = await equiposLista();
    const porCli = cli ? all.filter(e => mismoCli(cli, e.cliente)) : [];
    if (porCli.length) return { list: porCli, how: 'cliente' };
    const sl = simp(loc);
    const porLoc = sl ? all.filter(e => e.localidad && (simp(e.localidad).includes(sl) || sl.includes(simp(e.localidad)))) : [];
    return { list: porLoc, how: porLoc.length ? 'localidad' : '' };
  }
  // nombres de clientes de "Equipos en clientes" para sugerir al escribir
  // todos los clientes conocidos, sin repetidos (mismo cliente escrito distinto = uno), con su localidad
  async function clientesTodos() {
    const out = [];
    const add = (n, loc, fijo = false) => {
      n = String(n || '').trim(); loc = String(loc || '').trim(); if (!n) return;
      const x = out.find(o => mismoCli(o.nombre, n) && (!o.localidad || !loc || simp(o.localidad) === simp(loc) || (codCliente(o.nombre) && codCliente(o.nombre) === codCliente(n))));
      if (x) { if (!x.localidad && loc) x.localidad = loc; if (!x.fijo && /[()]/.test(x.nombre) && !/[()]/.test(n)) x.nombre = n; return; }
      out.push({ nombre: n, localidad: loc, fijo });
    };
    for (const o of clientOptions(await clients())) add(o.nombre, o.localidad, true); // los de Pharmapp mandan
    for (const e of S.equipos) add(nombreCli(e), e.localidad);
    for (const v of await DB.all('services')) add(v.cliente, v.localidad);
    for (const p of await DB.all('problemas')) add(p.cliente, p.localidad);
    for (const h of S.hist) if (!anulada(h)) add(h.cliente, h.localidad);
    return out;
  }
  // campo cliente con buscador: al tocarlo muestra los clientes de la localidad; al tipear busca entre todos
  function clientPicker(box, id, o = {}) {
    const inp = box.querySelector('#' + id); if (!inp) return;
    inp.removeAttribute('list'); inp.setAttribute('autocomplete', 'off');
    const wrap = document.createElement('div'); wrap.className = 'cpick';
    inp.parentNode.insertBefore(wrap, inp); wrap.appendChild(inp);
    const dd = document.createElement('div'); dd.className = 'cpick-dd'; dd.hidden = true; wrap.appendChild(dd);
    let lista = [], res = [], typed = false, abierto = false;
    clientesTodos().then(l => { lista = l; if (abierto) show(); });
    const partes = () => inp.value.split(',').map(x => x.trim()).filter(Boolean);
    const enLoc = (c, L) => !!(L && c.localidad && simp(c.localidad) === simp(L));
    const show = () => {
      abierto = true;
      const L = o.loc ? val(o.loc) : '';
      const q = typed ? (o.multi ? inp.value.split(',').pop() : inp.value) : '';
      const qt = simp(q).split(' ').filter(Boolean);
      res = lista.filter(c => qt.every(t => simp(c.nombre + ' ' + c.localidad).includes(t)));
      let soloLoc = false;
      if (!qt.length && L) { const r = res.filter(c => enLoc(c, L)); if (r.length) { res = r; soloLoc = true; } }
      res.sort((a, b) => (enLoc(b, L) - enLoc(a, L)) || a.nombre.localeCompare(b.nombre));
      res = res.slice(0, 40);
      const ya = partes().map(simp);
      dd.innerHTML = (soloLoc ? `<div class="cpick-h">Clientes de ${E(L)} · tipeá para buscar otros</div>` : '') +
        (o.multi && !qt.length && partes().length ? '<div class="cpick-h">Tocá para sumar o sacar un cliente</div>' : '') +
        (res.length ? res.map((c, i) => `<div class="cpick-i" data-i="${i}">${o.multi && ya.includes(simp(c.nombre)) ? '✓ ' : ''}<b>${E(c.nombre)}</b>${c.localidad ? `<span>${E(c.localidad)}</span>` : ''}</div>`).join('')
          : `<div class="cpick-h">${lista.length ? 'No hay coincidencias: queda como lo escribiste' : 'Todavía no hay clientes cargados'}</div>`);
      dd.hidden = false;
    };
    const hide = () => { abierto = false; dd.hidden = true; };
    const pick = c => {
      if (o.multi) {
        let p = partes(); if (typed && p.length) p.pop();
        const k = simp(c.nombre);
        p = p.some(x => simp(x) === k) ? p.filter(x => simp(x) !== k) : p.concat(c.nombre);
        inp.value = p.join(', ');
      } else inp.value = c.nombre;
      typed = false;
      if (o.loc && c.localidad && !val(o.loc)) {
        const le = box.querySelector('#' + o.loc);
        if (le.tagName === 'SELECT') { const op = [...le.options].find(x => x.value && simp(x.value) === simp(c.localidad)); if (op) le.value = op.value; }
        else le.value = c.localidad;
        le.dispatchEvent(new Event('change'));
      }
      inp.dispatchEvent(new Event('change'));
      if (o.multi) show(); else { hide(); inp.blur(); }
    };
    inp.addEventListener('focus', () => { typed = false; show(); });
    inp.addEventListener('input', () => { typed = true; show(); });
    inp.addEventListener('blur', () => setTimeout(() => { if (document.activeElement !== inp) hide(); }, 200));
    dd.addEventListener('mousedown', e => e.preventDefault());
    dd.addEventListener('click', e => { const it = e.target.closest('.cpick-i'); if (it) pick(res[Number(it.dataset.i)]); });
  }
  // arma la lista "Equipo del cliente" y completa marca, modelo, serie y localidad al elegir uno
  function wireEquipos(box, ids, onPick) {
    const sel = box.querySelector('#' + ids.sel), hint = box.querySelector('#' + ids.hint);
    let cur = [];
    const lbl = e => `${e.modelo}${e.serie ? ' · NS ' + e.serie : ' · sin NS'}${e.cliente ? ' · ' + e.cliente.slice(0, 28) : ''}${/inactiv/i.test(e.estado) ? ' (inactivo)' : ''}`;
    const fill = async () => {
      const cli = val(ids.cli), loc = val(ids.loc);
      const r = await equiposDe(cli, loc); cur = r.list;
      const serie = simp(val(ids.serie)).replace(/ /g, '');
      const pre = serie ? cur.findIndex(e => simp(e.serie).replace(/ /g, '') === serie) : -1;
      sel.innerHTML = `<option value="">${cur.length ? `— elegir (${cur.length}) —` : (cli || loc ? '— no hay equipos cargados para este cliente —' : '— primero elegí el cliente —')}</option>` +
        cur.map((e, i) => `<option value="${i}" ${i === pre ? 'selected' : ''}>${E(lbl(e))}</option>`).join('') + '<option value="otro">✏️ Otro equipo (no está en la lista)</option>';
      hint.textContent = r.how === 'localidad' ? 'No encontré el cliente por nombre: muestro los equipos de la localidad.' : '';
    };
    sel.onchange = () => {
      if (sel.value === 'otro') { hint.textContent = 'Completá modelo y N° de serie a mano.'; const m = box.querySelector('#' + ids.modelo); m.value = ''; box.querySelector('#' + ids.serie).value = ''; m.focus(); return; }
      const e = cur[Number(sel.value)]; if (!e) return;
      box.querySelector('#' + ids.marca).value = e.marca || '';
      box.querySelector('#' + ids.modelo).value = e.modelo || '';
      box.querySelector('#' + ids.serie).value = e.serie || '';
      if (!val(ids.loc) && e.localidad) box.querySelector('#' + ids.loc).value = e.localidad;
      if (!val(ids.cli) && e.cliente) box.querySelector('#' + ids.cli).value = e.cliente;
      hint.textContent = e.serie ? '' : '⚠️ Este equipo no tiene N° de serie cargado: si lo ves en la placa, escribilo.';
      if (onPick) onPick(e);
    };
    box.querySelector('#' + ids.cli).addEventListener('change', fill);
    box.querySelector('#' + ids.loc).addEventListener('change', fill);
    fill();
    return fill;
  }
  // ---------- Compartir → Pharmapp (v28): mensajes, audios y fotos de WhatsApp pegados a un cliente/equipo/orden ----------
  const INBOX = 'pharmapp-compartido';
  const SCRIPT_V = 9; // versión del Apps Script que genera esta app (drive.js, acción ping)
  async function leerCompartido(id) {
    if (!('caches' in window)) return null;
    const c = await caches.open(INBOX);
    const m = await c.match(`./__compartido/${id}/meta`); if (!m) return null;
    const meta = await m.json(); meta.blobs = [];
    for (const f of meta.files || []) { const r = await c.match(`./__compartido/${id}/${f.i}`); if (r) meta.blobs.push({ blob: await r.blob(), name: f.name || `archivo ${f.i + 1}`, type: f.type }); }
    return meta;
  }
  async function borrarCompartido(id) {
    const c = await caches.open(INBOX);
    for (const k of await c.keys()) if (!id || k.url.includes(`/__compartido/${id}/`)) await c.delete(k);
  }
  async function compartidosPendientes() {
    if (!('caches' in window)) return [];
    const c = await caches.open(INBOX);
    return (await c.keys()).map(k => (k.url.match(/__compartido\/([^/]+)\/meta$/) || [])[1]).filter(Boolean);
  }
  const ahoraLocal = () => { const d = new Date(); d.setMinutes(d.getMinutes() - d.getTimezoneOffset()); return d.toISOString().slice(0, 16); };
  const kb = n => n > 1048576 ? (n / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(n / 1024)) + ' KB';
  async function abrirCompartido(id) {
    const meta = typeof id === 'object' ? id : await leerCompartido(id);
    if (!meta) return toast('No encontré lo compartido (probá compartirlo de nuevo)', 4000);
    S.waId = id; S.waMeta = meta;
    const texto = [meta.title, meta.text, meta.url].filter(Boolean).join('\n');
    openSheet('💬 Guardar lo compartido', `
      <div class="mute small">WhatsApp no manda la fecha, la hora ni quién lo escribió: completalo si lo sabés. Se guarda en tu Drive (carpeta del mes → WhatsApp → cliente).</div>
      ${meta.blobs.length ? `<div class="card">${meta.blobs.map(b => `<div>📎 ${E(b.name)} <span class="mute small">${kb(b.blob.size)}</span></div>`).join('')}</div>` : ''}
      <label>Texto</label><textarea id="wTxt" placeholder="(sin texto)">${E(texto)}</textarea>
      <div class="grid2"><div><label>Fecha y hora del mensaje</label><input type="datetime-local" id="wFecha" value="${ahoraLocal()}"></div>
      <div><label>¿Quién lo mandó?</label><input id="wQuien" placeholder="Ej.: Walter"></div></div>
      <label>Cliente</label><input id="wCli" placeholder="Tocá o tipeá para buscar">
      <input type="hidden" id="wLoc"><input type="hidden" id="wMarca">
      <label>Equipo</label><select id="wEqSel"></select><div class="mute small" id="wEqHint"></div>
      <div class="grid2"><div><label>Modelo</label><input id="wModelo"></div><div><label>Nº de serie</label><input id="wSerie"></div></div>
      <label>Pegarlo a una orden o problema (opcional)</label><select id="wRef"><option value="">— ninguno: solo cliente y equipo —</option></select>
      <div class="btns two"><button class="btn pri big" data-act="waSave">Guardar</button><button class="btn" data-act="waDiscard">Descartar</button></div>`, box => {
      clientPicker(box, 'wCli', { loc: 'wLoc' });
      wireEquipos(box, { sel: 'wEqSel', hint: 'wEqHint', cli: 'wCli', loc: 'wLoc', marca: 'wMarca', modelo: 'wModelo', serie: 'wSerie' });
      const refs = async () => {
        const cli = val('wCli'), sel = box.querySelector('#wRef'); if (!cli) return;
        const L = (await DB.all('services')).map(v => ({ id: v.id, fecha: v.fecha, txt: `Orden ${U.ddmm(v.fecha)} · ${v.modelo || v.equipo || ''} · ${(v.problema || v.tareas || '').slice(0, 40)}`, cliente: v.cliente }))
          .concat((await DB.all('problemas')).map(p => ({ id: p.id, fecha: p.fecha, txt: `Problema ${U.ddmm(p.fecha)} · ${p.modelo || ''} · ${(p.problema || '').slice(0, 40)}`, cliente: p.cliente })))
          .filter(x => x.cliente && mismoCli(x.cliente, cli)).sort((a, b) => (b.fecha || '').localeCompare(a.fecha || '')).slice(0, 15);
        const ant = sel.value;
        sel.innerHTML = '<option value="">— ninguno: solo cliente y equipo —</option>' + L.map(x => `<option value="${E(x.id)}" ${x.id === ant ? 'selected' : ''}>${E(x.txt)}</option>`).join('');
      };
      box.querySelector('#wCli').addEventListener('change', refs);
    });
  }
  async function guardarCompartido() {
    const meta = S.waMeta; if (!meta) return;
    if (!val('wCli') && !ask('No elegiste cliente. ¿Guardar igual en "Sin cliente"?')) return;
    const w = { cliente: val('wCli'), localidad: val('wLoc'), marca: val('wMarca'), modelo: val('wModelo'), serie: val('wSerie'), fechaMsg: val('wFecha'), quien: val('wQuien'), ref: val('wRef'), origen: 'whatsapp' };
    w.serie = await serieOficial(w);
    const txt = document.getElementById('wTxt').value.trim();
    const items = meta.blobs.map(b => ({ blob: b.blob, nombre: b.name }));
    if (txt) {
      const cab = `Compartido a Pharmapp · ${w.fechaMsg.replace('T', ' ')}${w.quien ? ' · de ' + w.quien : ''}\nCliente: ${w.cliente || '-'}${w.modelo ? ' · Equipo: ' + w.modelo : ''}${w.serie ? ' NS ' + w.serie : ''}${w.ref ? ' · Ref: ' + w.ref : ''}\n\n`;
      items.unshift({ blob: new Blob([cab + txt], { type: 'text/plain;charset=utf-8' }), nombre: 'mensaje.txt' });
    }
    if (!items.length) return toast('No hay nada para guardar');
    for (const it of items) await DB.put('photos', { id: DB.id(), kind: 'wa', refId: 'wa:' + (w.ref || ''), blob: it.blob, nombre: it.nombre, wa: w, texto: it.nombre === 'mensaje.txt' ? txt : '', created: Date.now(), synced: false });
    if (meta.id) await borrarCompartido(meta.id); S.waMeta = null;
    closeSheet(); toast(`💬 Guardado (${items.length})${Drive.configured(S.cfg) ? ': se sube a Drive' : ''}`); syncSoon(500);
    const otros = await compartidosPendientes(); if (otros.length) setTimeout(() => abrirCompartido(otros[0]), 800);
  }
  let baseBusy = false;
  // anota para anular en BASE COMUN algo que ya se había mandado
  async function anularEnBase(id, motivo) {
    const x = ((await DB.get('settings', 'anular')) || {}).value || [];
    if (!x.some(a => a.id === id)) x.push({ id, motivo, ts: Date.now() });
    await DB.put('settings', { key: 'anular', value: x });
    S.hist = S.hist.filter(h => h.id !== id);
    syncBase();
  }
  const anulada = h => /anulad/i.test(h.estado || '');
  async function syncBase() {
    const pend = (await DB.all('services')).filter(v => v.basePend && !v.baseOff).map(v => Object.assign(v, { _store: 'services' }))
      .concat((await DB.all('problemas')).filter(v => v.basePend).map(v => Object.assign(v, { _store: 'problemas' })))
      .sort((a, b) => a.fecha.localeCompare(b.fecha));
    const anul = ((await DB.get('settings', 'anular')) || {}).value || [];
    S.base.pend = pend.length + anul.length; paintPill();
    if (baseBusy || !(pend.length + anul.length) || !Drive.configured(S.cfg) || !navigator.onLine) return;
    baseBusy = true; S.base.err = ''; paintPill();
    try {
      // órdenes o problemas borrados en el celu: su fila del HISTORIAL queda "Anulada" (no se borra)
      for (const a of anul.slice()) {
        await Drive.anular(S.cfg, a.id, a.motivo);
        anul.splice(anul.indexOf(a), 1); await DB.put('settings', { key: 'anular', value: anul });
        S.hist = S.hist.filter(h => h.id !== a.id); S.base.pend = Math.max(0, S.base.pend - 1); paintPill();
      }
      for (const v of pend) {
        const of = oficial(v.marca, v.modelo); // nombre oficial del INDICE (ej. "Cm260" → "CM 260")
        const payload = { id: v.id, fecha: v.fecha, tecnico: S.cfg.empleado || '', sucursal: S.cfg.sucursal || '', cliente: v.cliente || '', localidad: v.localidad || '',
          proveedor: of ? of.proveedor : (v.marca || ''), modelo: of ? of.modelo : (v.modelo || ''), serie: v.serie || '', tipo: v.tipo || (v._store === 'problemas' ? 'Problema reportado' : ''), codigoError: v.codigoError || '', problema: v.problema || '',
          causa: v.causa || '', tareas: v.tareas || '', piezas: v.piezas || '', tiempoTrabajo: v.tiempoTrabajo || '', traslado: v.traslado || '',
          estado: U.estadoDe(v), etiquetas: v.etiquetas || '', observaciones: v.observaciones || '', anotar: true, actualizacion: !!v.baseNota,
          cambios: cambiosBase(v) };
        if (v.sigueDe) await comoVisita(v, payload); // otra visita de un problema: actualiza la fila y la nota del original
        const r = await Drive.registro(S.cfg, payload);
        const cur = await DB.get(v._store, v.id); if (!cur) continue;
        if (baseSig(cur) === v.baseSigPend) cur.basePend = false; // si la editaste mientras subía, queda para la próxima
        Object.assign(cur, { baseSig: v.baseSigPend, baseAt: Date.now(), baseFila: r.fila, baseNota: r.nota || cur.baseNota || '' });
        delete cur._store; await DB.put(v._store, cur);
        S.base.pend = Math.max(0, S.base.pend - 1); paintPill();
        if (r.indice) S.cfg.lastIndice = 0; // se agregó un equipo al INDICE: refrescar la lista
        if (r.notaError) S.base.err = 'Se guardó en el HISTORIAL pero no la nota del equipo: ' + r.notaError;
      }
      S.base.ok = new Date();
      if (pend.length || anul.length) S.histAt = 0; // hubo cambios: refrescar la lista de Problemas
    } catch (e) { S.base.err = e.message || String(e); }
    finally { baseBusy = false; paintPill(); }
  }

  // la visita nueva se manda con el ID del problema original: misma fila del HISTORIAL y "Modificación N" en su nota
  async function comoVisita(v, payload) {
    const sd = v.sigueDe, r = sd.src === 'hist' ? Object.assign({}, sd.snap || {}) : Object.assign({}, sd.snap || {}, await raizDe(sd) || {});
    if (sd.snap && sd.snap.estado) r.estado = sd.snap.estado; // estado antes de esta visita
    const junta = k => [r[k], v[k] && v[k] !== r[k] ? `Visita ${U.ddmm(v.fecha)}: ${v[k]}` : ''].filter(Boolean).join(' | ');
    const nuevo = { causa: junta('causa'), tareas: junta('tareas'), piezas: junta('piezas'), estado: U.estadoDe(v) };
    const lbl = { causa: 'Causa', tareas: 'Solución', piezas: 'Repuestos', estado: 'Estado' };
    Object.assign(payload, nuevo, { id: sd.id, fecha: r.fecha || payload.fecha, problema: r.problema || payload.problema, actualizacion: true,
      cambios: [{ campo: 'Visita', antes: '', ahora: `${U.ddmm(v.fecha)} (orden ${v.id})` }]
        .concat(Object.keys(nuevo).map(k => ({ campo: lbl[k], antes: String(r[k] || ''), ahora: String(nuevo[k] || '') })).filter(c => c.antes !== c.ahora)) });
  }
  async function serviceForm(v, preset = {}) {
    const cl = await clients();
    const opts = clientOptions(cl);
    const all = await DB.all('services');
    const uniq = k => [...new Set(all.map(x => x[k]).filter(Boolean))];
    const tr = await trips();
    v = v || Object.assign({ fecha: U.today(), tipo: '', estado: 'Resuelto' }, preset);
    const waN = v.id ? (await photosOf('wa:' + v.id)).length : 0;
    if (!v.id && !v.tripId) { const tf = tripDeFecha(tr, v.fecha); if (tf) v.tripId = tf.id; }
    if (!v.id && v.tripId) { const t = tr.find(x => x.id === v.tripId); if (t) { v.cliente = v.cliente || t.cliente || ''; v.localidad = v.localidad || t.localidad || ''; } }
    const existing = v.id ? await photosOf(v.id) : [];
    const remitos = v.id ? await photosOf('rem:' + v.id) : [];
    const est = U.estadoDe(v);
    const provs = [...new Set(S.indice.map(e => e.proveedor).concat(uniq('marca')))];
    const mods = [...new Set(S.indice.map(e => e.modelo).concat(uniq('modelo')))];
    const baseOn = !v.baseOff;
    pendingPhotos = []; pendingRemitos = [];
    openSheet(v.id ? 'Orden de service' : 'Nueva orden de service', `
      <div class="grid2"><div><label>Fecha</label><input type="date" id="sFecha" value="${E(v.fecha)}"></div>
      <div><label>Viaje (para la rendición)</label><select id="sTrip">${tripOpts(tripsPara(tr, v.fecha, v.tripId), v.fecha, v.tripId)}</select></div></div>
      <div class="mute small" id="sTripHint"></div>
      <button class="btn ghost" data-act="svcNewTrip" id="sNewTrip" style="margin-top:6px">➕ Crear viaje para esta fecha</button>
      <button class="btn ghost" data-act="svcDay" data-id="${v.id || ''}" id="sDayBtn" style="margin-top:6px">🗓️ Guardar y cargar el día como viaje</button>
      <div class="mute small" id="sDayHint"></div>
      ${v.id ? '' : `<div class="card" id="sCheck" style="margin-top:12px"><b>🧰 Antes de ir</b><div id="sCheckList"></div></div>`}
      <label>Medio de traslado</label><div class="seg" id="sTras">${U.TRASLADO_SERVICE.map(x => `<button data-act="pickTras" data-v="${x}" class="${x === v.traslado ? 'on' : ''}">${x}</button>`).join('')}</div>
      <label>Cliente</label><input id="sCli" value="${E(v.cliente || '')}" placeholder="Tocá o tipeá para buscar">
      <label>Localidad</label><input id="sLoc" list="slLoc" value="${E(v.localidad || '')}"><datalist id="slLoc">${cl.map(c => `<option value="${E(c.localidad)}">`).join('')}</datalist>
      <label>Equipo del cliente</label><select id="sEqSel"></select><div class="mute small" id="sEqHint"></div><div id="sDupBox"></div><div id="sSigueBox"></div>${waN ? `<div class="mute small">💬 ${waN} mensaje(s)/archivo(s) de WhatsApp pegados a esta orden</div>` : ''}
      <div class="grid2"><div><label>Equipo</label><input id="sEq" list="slEq" value="${E(v.equipo || '')}" placeholder="AU700"></div>
      <div><label>Marca / proveedor</label><input id="sMarca" list="slMarca" value="${E(v.marca || '')}"></div>
      <div><label>Modelo</label><input id="sModelo" list="slModelo" value="${E(v.modelo || '')}"></div>
      <div><label>Nº de Serie</label><input id="sSerie" list="slSerie" value="${E(v.serie || '')}"></div></div>
      <div id="sIdxHint" class="mute small" style="margin-top:4px"></div>
      <datalist id="slEq">${uniq('equipo').map(x => `<option value="${E(x)}">`).join('')}</datalist><datalist id="slMarca">${provs.map(x => `<option value="${E(x)}">`).join('')}</datalist>
      <datalist id="slModelo">${mods.map(x => `<option value="${E(x)}">`).join('')}</datalist><datalist id="slSerie">${uniq('serie').map(x => `<option value="${E(x)}">`).join('')}</datalist>
      <label>Tipo de servicio</label><select id="sTipo"><option value="">— elegir —</option>${U.TIPOS_SERVICE.map(x => `<option ${x === v.tipo ? 'selected' : ''}>${x}</option>`).join('')}</select>
      <h3 style="margin:18px 0 4px">🔧 Error y solución</h3>
      <div class="mute small">Queda en el historial de BASE COMUN para buscar después qué se hizo en cada equipo. Sin datos de pacientes.</div>
      <label>Código de error / mensaje</label><input id="sCod" value="${E(v.codigoError || '')}" placeholder="Ej: E14, 'Presión baja reactivo'">
      <label>Síntoma / descripción del problema</label><textarea id="sProb">${E(v.problema || '')}</textarea>
      <label>Causa encontrada</label><textarea id="sCausa" style="min-height:50px">${E(v.causa || '')}</textarea>
      <label>Tareas realizadas / solución aplicada</label><textarea id="sTar">${E(v.tareas || '')}</textarea>
      <label>Piezas reemplazadas / repuestos</label><textarea id="sPie" style="min-height:50px">${E(v.piezas || '')}</textarea>
      <label>Estado del problema</label><div class="seg" id="sEst">${U.ESTADOS.map(x => `<button data-act="pickSeg" data-v="${x}" class="${x === est ? 'on' : ''}">${x}</button>`).join('')}</div>
      <label>Etiquetas (opcional)</label><input id="sEtq" value="${E(v.etiquetas || '')}" placeholder="#E14 #optica #fluidica #electronica #software #calibracion">
      <label>Observaciones</label><textarea id="sObs" style="min-height:50px">${E(v.observaciones || '')}</textarea>
      <div class="grid2"><div><label>Tiempo trabajo</label><input id="sTT" value="${E(v.tiempoTrabajo || '')}" placeholder="7,5 hs"></div>
      <div id="sTVBox"><label>Tiempo viaje</label><input id="sTV" value="${E(v.tiempoViaje || '')}" placeholder="4 hs"></div></div>
      <label style="display:flex;gap:10px;align-items:center;color:var(--ink);margin-top:14px"><input type="checkbox" id="sBase" style="width:22px;height:22px;flex:none" ${baseOn ? 'checked' : ''}> Guardar en BASE COMUN (historial de services y notas del equipo)</label>
      ${v.baseAt ? `<div class="mute small">📚 Guardado en BASE COMUN el ${new Date(v.baseAt).toLocaleString('es-AR')}${v.basePend ? ' · ⏳ hay cambios para mandar' : ''}${v.baseNota ? ` · <a href="${E(v.baseNota)}" target="_blank" rel="noopener">ver nota</a>` : ''}</div>` : (v.basePend ? '<div class="mute small">⏳ Se manda a BASE COMUN cuando haya internet.</div>' : '')}
      ${v.id ? `<div class="btns"><button class="btn" data-act="avisoYaz" data-id="${v.id}">📲 Avisar a Yazmin que terminé${v.avisoYaz ? ' (avisado ' + U.ddmm(v.avisoYaz) + ')' : ''}</button></div>` : ''}
      <label>Foto de la hoja firmada</label>
      <div class="btns two"><button class="btn pri" data-act="addPhoto" data-cam="1">📷 Sacar foto</button><button class="btn" data-act="addPhoto">🖼️ Galería</button></div>
      <div class="thumbs" id="thumbs">${thumbsHTML(existing, [])}</div>
      <label>🧾 Foto del remito (opcional)</label>
      <div class="mute small">A fin de mes, en la pestaña Mes, se leen y se arma la lista de remitos con fecha, número y artículos. Sacale a la hoja entera, plana y con buena luz.</div>
      <div class="btns two"><button class="btn" data-act="addPhoto" data-cam="1" data-r="1">📷 Foto del remito</button><button class="btn" data-act="addPhoto" data-r="1">🖼️ Galería</button></div>
      <div class="thumbs" id="thumbsR">${thumbsHTML(remitos, [], true)}</div>
      <div class="btns"><button class="btn pri big" data-act="saveService" data-id="${v.id || ''}">Guardar orden</button>
      ${v.id ? `<button class="btn bad" data-act="delService" data-id="${v.id}">Borrar orden</button>` : ''}</div>`, box => {
      const tras = () => { const on = box.querySelector('#sTras .on'); box.querySelector('#sTVBox').style.display = on && on.dataset.v === 'Asistencia virtual' ? 'none' : ''; };
      serviceForm.tras = tras; tras();
      const idx = () => {
        const h = box.querySelector('#sIdxHint');
        const ma = val('sMarca'), mo = val('sModelo');
        const o = oficial(ma, mo);
        if (o) { if (o.proveedor !== ma) box.querySelector('#sMarca').value = o.proveedor; if (o.modelo !== mo) box.querySelector('#sModelo').value = o.modelo; h.textContent = `✓ ${o.proveedor} / ${o.modelo} (INDICE DE EQUIPOS)${o.tipo ? ' · ' + o.tipo : ''}`; }
        else h.textContent = ma && mo ? (S.indice.length ? '⚠️ Este modelo no está en el INDICE DE EQUIPOS: se agrega como nuevo. Revisá que esté bien escrito (como en la placa del equipo).' : '') : (mo && !ma ? 'Completá la marca / proveedor para que quede en las notas del equipo.' : '');
      };
      box.querySelector('#sMarca').onchange = idx; box.querySelector('#sModelo').onchange = idx; idx();
      box.querySelector('#sSerie').onchange = e => {
        const prev = all.find(x => x.serie && x.serie === e.target.value);
        if (prev) for (const [id, k] of [['sEq', 'equipo'], ['sMarca', 'marca'], ['sModelo', 'modelo'], ['sCli', 'cliente'], ['sLoc', 'localidad']]) { const el = box.querySelector('#' + id); if (!el.value) el.value = prev[k] || ''; }
        idx();
      };
      clientPicker(box, 'sCli', { loc: 'sLoc' });
      box.querySelector('#sCli').addEventListener('change', e => { const o = opts.find(x => x.nombre === e.target.value); if (o && !val('sLoc')) box.querySelector('#sLoc').value = o.localidad; }, true);
      const refill = wireEquipos(box, { sel: 'sEqSel', hint: 'sEqHint', cli: 'sCli', loc: 'sLoc', marca: 'sMarca', modelo: 'sModelo', serie: 'sSerie' },
        e => { if (!val('sEq')) box.querySelector('#sEq').value = e.modelo; idx(); check(); });
      box.querySelector('#sTrip').onchange = e => { const t = tr.find(x => x.id === e.target.value); if (t) { if (!val('sCli')) box.querySelector('#sCli').value = t.cliente || ''; if (!val('sLoc')) box.querySelector('#sLoc').value = t.localidad || ''; refill(); } tripHint(); };
      // viaje según la fecha
      const tripHint = () => {
        const f = val('sFecha'), t = tr.find(x => x.id === val('sTrip'));
        box.querySelector('#sTripHint').textContent = t ? (tripCubre(t, f) ? '' : '⚠️ Ese viaje no incluye la fecha de la orden.') : (tripDeFecha(tr, f) ? '' : 'No hay viaje para esta fecha. Si viajaste, crealo acá abajo.');
        box.querySelector('#sNewTrip').style.display = t ? 'none' : '';
        dayHint();
      };
      // ¿el día de la orden ya está cargado como viaje?
      const dayHint = async () => {
        const f = val('sFecha'), d = f ? await DB.get('days', f) : null, T = d && U.TIPOS[d.tipo];
        const btn = box.querySelector('#sDayBtn'), h = box.querySelector('#sDayHint');
        if (T && T.viaje) { btn.style.display = 'none'; h.textContent = `✓ El ${U.ddmm(f)} ya está cargado como "${T.label}".`; }
        else { btn.style.display = ''; h.textContent = 'Si viajaste, guarda la orden y abre el día ya completo (localidad, km, cliente y viaje): solo ponés la hora de llegada.'; }
      };
      box.querySelector('#sLoc').addEventListener('change', () => dayHint());
      // aviso de orden parecida (solo en orden nueva)
      const dupHint = async () => {
        const b = box.querySelector('#sDupBox'); if (v.id || !b) return;
        if (serviceForm.sigue) { b.innerHTML = ''; return; }
        const d = await ordenParecida({ fecha: val('sFecha'), cliente: val('sCli'), modelo: val('sModelo'), serie: val('sSerie') });
        b.innerHTML = d ? `<div class="banner warn small" style="margin-top:8px">⚠️ Ya tenés una orden de <b>${E(d.cliente)}${d.modelo ? ' · ' + E(d.modelo) : ''}</b> del ${U.ddmm(d.fecha)}${U.estadoDe(d) !== 'Resuelto' ? ' sin terminar' : ''}. <a href="#" data-act="editService" data-id="${d.id}">Abrir esa</a> para completarla en vez de crear otra.</div>` : '';
      };
      // ¿es otra visita de un problema abierto? (v26)
      serviceForm.sigue = v.sigueDe || null;
      const sigueHint = async () => {
        const b = box.querySelector('#sSigueBox'); if (!b) return;
        const sd = serviceForm.sigue;
        if (sd) {
          const r = await raizDe(sd) || {};
          b.innerHTML = `<div class="banner ok small" style="margin-top:8px">🔗 Es otra visita del problema del ${E(r.fecha ? U.ddmm(r.fecha) : '')}${r.problema ? ': "' + E(String(r.problema).slice(0, 70)) + '"' : ''}. En Problemas y en BASE COMUN queda todo junto, como un solo problema. <a href="#" data-act="sigueQuitar">Quitar</a></div>`;
          dupHint(); return;
        }
        const L = await abiertosDe({ id: v.id, cliente: val('sCli'), marca: val('sMarca'), modelo: val('sModelo'), serie: val('sSerie'), equipo: val('sEq') });
        b.innerHTML = L.length ? `<div class="card" style="margin-top:8px"><b>🟡 Problemas abiertos de este equipo</b><div class="mute small">Si volviste por uno de estos, tocá "Es la continuación": esta orden queda como otra visita del mismo problema (no se abre otro).</div>
          ${L.slice(0, 5).map(p => `<div style="margin-top:8px"><div class="small">${E(p.fecha ? U.ddmm(p.fecha) : '')} · ${E(p.estado || '')} · ${E(String(p.problema || '').slice(0, 80))}</div>
          <button class="btn ghost" style="margin-top:4px" data-act="sigueSet" data-id="${E(p.id)}" data-src="${p.src}">🔗 Es la continuación de este</button></div>`).join('')}</div>` : '';
      };
      serviceForm.sigueHint = sigueHint;
      for (const id of ['sCli', 'sModelo', 'sSerie', 'sFecha', 'sEqSel']) { box.querySelector('#' + id).addEventListener('change', dupHint); box.querySelector('#' + id).addEventListener('change', sigueHint); }
      dupHint(); sigueHint();
      box.querySelector('#sFecha').onchange = () => {
        const f = val('sFecha'), sel = box.querySelector('#sTrip'), keep = val('sTrip'), t = tr.find(x => x.id === keep);
        const nuevo = t && tripCubre(t, f) ? keep : ((tripDeFecha(tr, f) || {}).id || (v.id ? keep : ''));
        sel.innerHTML = tripOpts(tripsPara(tr, f, nuevo), f, nuevo); tripHint();
      };
      tripHint();
      // recordatorios para tildar antes de ir (según tipo de service y marca)
      const prev = v.check || {};
      const check = () => {
        const L = box.querySelector('#sCheckList'); if (!L) return;
        const was = {}; L.querySelectorAll('input').forEach(i => { was[i.dataset.k] = i.checked; });
        const pv = /preventivo/i.test(val('sTipo')), wi = /wiener/i.test(val('sMarca'));
        const items = [['rep', 'Llevar repuestos'], ['plan', 'Llevar planilla de orden de service']]
          .concat(pv ? [['cub', 'Cubetas (consumible) si corresponde'], ['limp', 'Elementos de limpieza']] : [])
          .concat(wi ? [['wmp', `Imprimir planillas Wiener: MP${val('sModelo') ? ' del ' + val('sModelo') : ' del modelo'} y RDS-OC`]] : [])
          .concat([['yaz', 'Al terminar: avisar a Yazmin']]);
        L.innerHTML = items.map(([k, t]) => `<label style="display:flex;gap:10px;align-items:center;margin:6px 0 0;color:var(--ink);font-size:15px"><input type="checkbox" data-k="${k}" style="width:22px;height:22px;flex:none" ${(was[k] ?? prev[k]) ? 'checked' : ''}> ${E(t)}</label>`).join('');
      };
      serviceForm.check = check;
      box.querySelector('#sTipo').addEventListener('change', check); box.querySelector('#sMarca').addEventListener('change', check); box.querySelector('#sModelo').addEventListener('change', check);
      check();
    });
    serviceForm.existing = existing;
  }
  // ---------- visitas de un mismo problema (v26) ----------
  // mismo equipo: por N° de serie si los dos lo tienen; si no, por modelo oficial
  // problemas abiertos (cualquier fecha) del mismo cliente y equipo, para enganchar la visita nueva
  async function abiertosDe(f) {
    if (!f.cliente) return [];
    return (await problemItems()).filter(p => p.id !== f.id && !p.sigueDe && !resuelto(p) && mismoCli(p.cliente, f.cliente) && mismoEquipo(p, f))
      .sort((a, b) => (b.fecha || '').localeCompare(a.fecha || ''));
  }
  // problema original (raíz) al que se engancha una visita
  async function raizDe(sd) {
    if (!sd) return null;
    if (sd.src === 'service') return await DB.get('services', sd.id);
    if (sd.src === 'problema') return await DB.get('problemas', sd.id);
    return S.hist.find(h => h.id === sd.id) || sd.snap || null;
  }
  // al resolver en la visita nueva, el original queda igual en el celu (sin volver a mandarse: la visita actualiza su fila)
  async function cerrarRaiz(v) {
    const sd = v.sigueDe; if (!sd || sd.src === 'hist') return;
    const store = sd.src === 'service' ? 'services' : 'problemas', r = await DB.get(store, sd.id); if (!r) return;
    const est = U.estadoDe(v);
    if (est === r.estado && r.ultimaVisita === v.id) return;
    const sinPend = !r.basePend;
    Object.assign(r, { estado: est, solucion: est === 'Resuelto' ? 'SI' : 'NO', ultimaVisita: v.id, ultimaVisitaFecha: v.fecha });
    if (sinPend && r.baseSig) { r.baseSig = baseSig(r); r.basePend = false; }
    await DB.put(store, r);
  }
  // ¿ya hay una orden del mismo cliente y equipo esa fecha o en la semana anterior sin terminar?
  async function ordenParecida(f) {
    if (!f.cliente || !f.fecha) return null;
    const ns = x => simp(x).replace(/ /g, ''), desde = U.addDays(f.fecha, -7);
    return (await DB.all('services')).filter(x => x.id !== f.id && mismoCli(x.cliente, f.cliente) &&
      (f.serie && x.serie ? ns(x.serie) === ns(f.serie) : (!f.modelo || !x.modelo || ns(modeloOf(x.marca, x.modelo)) === ns(modeloOf(f.marca, f.modelo)))) &&
      (x.fecha === f.fecha || (x.fecha >= desde && x.fecha <= f.fecha && U.estadoDe(x) !== 'Resuelto')))
      .sort((a, b) => b.fecha.localeCompare(a.fecha))[0] || null;
  }
  async function saveService(id, opt = {}) {
    const v = (id && await DB.get('services', id)) || { id: DB.id(), created: Date.now() };
    const est = document.querySelector('#sEst .on'), tr = document.querySelector('#sTras .on');
    const estado = est ? est.dataset.v : 'Resuelto';
    const traslado = tr ? tr.dataset.v : '';
    Object.assign(v, { fecha: val('sFecha'), tripId: val('sTrip') || null, traslado, cliente: val('sCli'), localidad: val('sLoc'), equipo: val('sEq'), marca: val('sMarca'),
      modelo: val('sModelo'), serie: val('sSerie'), tipo: val('sTipo'), codigoError: val('sCod'), problema: val('sProb'), causa: val('sCausa'), tareas: val('sTar'),
      observaciones: val('sObs'), estado, solucion: estado === 'Resuelto' ? 'SI' : 'NO', piezas: val('sPie'), etiquetas: val('sEtq'),
      tiempoTrabajo: val('sTT'), tiempoViaje: traslado === 'Asistencia virtual' ? '' : val('sTV') });
    if (!v.fecha) return toast('Poné la fecha');
    if (serviceForm.sigue) {
      const sd = serviceForm.sigue, r = (v.sigueDe && v.sigueDe.id === sd.id && v.sigueDe.snap) || await raizDe(sd) || {};
      v.sigueDe = { id: sd.id, src: sd.src, fecha: r.fecha || sd.fecha || '', snap: { id: r.id, fecha: r.fecha, problema: r.problema, cliente: r.cliente, proveedor: r.proveedor || r.marca, modelo: r.modelo, serie: r.serie, causa: r.causa, tareas: r.tareas, piezas: r.piezas, estado: r.estado } };
      if (!v.problema && r.problema) v.problema = r.problema; // el síntoma es el del problema original
    } else delete v.sigueDe;
    if (!id && !v.sigueDe) {
      const d = await ordenParecida(v);
      if (d && !ask(`Ya tenés una orden de ${d.cliente}${d.modelo || d.equipo ? ' · ' + (d.modelo || d.equipo) : ''} del ${U.ddmm(d.fecha)}${d.problema ? ' ("' + String(d.problema).slice(0, 50) + '")' : ''}.\n\nAceptar = guardar esta como orden NUEVA.\nCancelar = no guardar (abrí la otra desde el aviso amarillo y completala).`)) return;
    }
    const quiere = document.getElementById('sBase').checked;
    const conSol = v.tareas || estado !== 'Resuelto'; // un problema pendiente se puede mandar sin solución
    if (quiere && (!v.problema || !conSol)) {
      if (!ask('Para guardarlo en BASE COMUN hace falta al menos el síntoma (y la solución si está resuelto).\n\n¿Guardar la orden igual, sin mandarla a BASE COMUN por ahora?')) return;
    }
    v.serie = await serieOficial(v);
    v.baseOff = !quiere;
    const listo = quiere && v.problema && conSol;
    if (listo && baseSig(v) !== v.baseSig) { v.basePend = true; v.baseSigPend = baseSig(v); }
    if (!listo) v.basePend = false;
    const ck = document.querySelectorAll('#sCheckList input');
    if (ck.length) { v.check = {}; ck.forEach(i => { v.check[i.dataset.k] = i.checked; }); }
    const hadPhotos = (serviceForm.existing || []).length + pendingPhotos.length > 0;
    await DB.put('services', v);
    await cerrarRaiz(v);
    await storePhotos('service', v.id);
    closeSheet(); toast(hadPhotos ? 'Orden guardada ✓' : '⚠️ Guardada sin foto de la hoja firmada', 3500);
    if (opt.thenDay && !v.tripId) { // viaje para la rendición, armado con la orden
      const t = await quickTrip({ fecha: v.fecha, localidad: v.localidad, cliente: v.cliente, motivo: svcMotivo([v]) || v.localidad, traslado: U.TRASLADO_VIAJE.includes(v.traslado) ? v.traslado : '' });
      v.tripId = t.id; await DB.put('services', v);
    }
    if (opt.thenDay) { S.tab = 'dia'; S.tripId = null; S.day = v.fecha; await render(); window.scrollTo(0, 0); return editDay(await tipoViajeDe(v)); }
    render();
    // terminó un mantenimiento: ofrecer el aviso a Yazmin
    if (/mantenimiento/i.test(v.tipo) && estado === 'Resuelto' && v.tareas && !v.avisoYaz) avisoYazSheet(v);
  }
  function yazTexto(v) {
    return `Hola Yazmin, terminé el ${String(v.tipo || 'mantenimiento').toLowerCase()} del ${[v.modelo || v.equipo, v.serie ? 'NS ' + v.serie : ''].filter(Boolean).join(' ')} en ${v.cliente || 'el cliente'}${v.localidad ? ' (' + v.localidad + ')' : ''} el ${U.ddmmyy(v.fecha)}.${S.cfg.empleado ? '\n' + S.cfg.empleado : ''}`;
  }
  function avisoYazSheet(v) {
    openSheet('Avisar a Yazmin', `
      <div class="mute">Terminaste el ${E(String(v.tipo || 'mantenimiento').toLowerCase())}. ¿Le avisás a Yazmin?</div>
      <div class="card" style="white-space:pre-wrap;margin-top:10px">${E(yazTexto(v))}</div>
      <div class="btns"><button class="btn pri big" data-act="avisoYazGo" data-id="${v.id}">📲 Mandar por WhatsApp</button>
      <button class="btn ghost" data-act="closeSheet">Ahora no</button></div>
      ${S.cfg.yazTel ? '' : '<div class="mute small">Tip: cargá el WhatsApp de Yazmin en Más → Ajustes y el mensaje le llega directo.</div>'}`);
  }
  async function addServicesToZip(folder, svcs, title, rems) {
    const names = {};
    for (const { p } of rems || []) { const d = await describePhoto(p); folder.folder('Remitos').file(d ? d.name : p.id + '.jpg', p.blob); }
    const trs = await DB.all('trips');
    for (const v of svcs) {
      v.tripName = (trs.find(t => t.id === v.tripId) || {}).motivo || '';
      names[v.id] = [];
      for (const p of await photosOf(v.id)) { const d = await describePhoto(p); const n = d ? d.name : p.id + '.jpg'; folder.file(n, p.blob); names[v.id].push(n); }
    }
    folder.file(U.safe(title) + '.xlsx', await XL.buildServices({ services: svcs, title, photoNames: names, remitos: remitoRows(rems || []) }));
  }

  // =====================================================================
  // PESTAÑA PROBLEMAS: todos los problemas (órdenes + cargados a mano + HISTORIAL de BASE COMUN)
  // =====================================================================
  const resuelto = p => norm(p.estado) === 'resuelto';
  async function loadHist() { const x = await DB.get('settings', 'historial'); S.hist = x ? x.value : []; }
  async function refreshHist(force) {
    if (!Drive.configured(S.cfg) || !navigator.onLine) return false;
    if (!force && Date.now() - S.histAt < 10 * 60e3) return false;
    try {
      S.hist = await Drive.historial(S.cfg); S.histAt = Date.now(); S.histErr = '';
      await DB.put('settings', { key: 'historial', value: S.hist });
      return true;
    } catch (e) {
      S.histErr = /fetch|network|json|load failed|internet/i.test(e.message) ? 'No se pudo actualizar la lista (sin conexión con Drive). Tus cambios están guardados en el celular y se mandan solos cuando vuelva la conexión.' : 'No se pudo actualizar la lista de BASE COMUN: ' + e.message + '. Tus cambios están guardados en el celular.';
      S.histAt = Date.now(); return true;
    }
  }
  async function problemItems() {
    const out = new Map();
    for (const h of S.hist) if (h.problema && !anulada(h)) out.set(h.id, Object.assign({ src: 'hist', marca: h.proveedor }, h));
    for (const v of await DB.all('services')) if (v.problema) out.set(v.id, Object.assign({}, v, { src: 'service', estado: U.estadoDe(v) }));
    for (const p of await DB.all('problemas')) out.set(p.id, Object.assign({}, p, { src: 'problema' }));
    // otras visitas del mismo problema: van dentro del original (una sola fila)
    for (const p of [...out.values()].filter(x => x.sigueDe).sort((a, b) => (a.fecha || '').localeCompare(b.fecha || ''))) {
      const r = out.get(p.sigueDe.id); if (!r) continue;
      r.visitas = (r.visitas || []).concat([{ id: p.id, fecha: p.fecha, estado: p.estado }]);
      r.estado = p.estado; out.delete(p.id);
    }
    return [...out.values()].sort((a, b) => (b.fecha || '').localeCompare(a.fecha || ''));
  }
  function problemListHTML() {
    const q = norm(S.pQuery).split(/\s+/).filter(Boolean);
    const L = (S.pItems || []).filter(p => (S.pFiltro === 'todos' || (S.pFiltro === 'pend' ? !resuelto(p) : resuelto(p))) &&
      (!q.length || q.every(w => norm([p.cliente, p.localidad, p.marca, p.modelo, p.serie, p.codigoError, p.problema, p.causa, p.tareas, p.etiquetas].join(' ')).includes(w))));
    if (!L.length) return '<div class="empty">No hay problemas para mostrar con este filtro.</div>';
    return `<div class="card"><ul class="list">${L.map(p => `<li class="${resuelto(p) ? 'pok' : 'ppend'}" data-act="openProblema" data-src="${p.src}" data-id="${E(p.id)}">
      <div class="grow"><div class="t">${resuelto(p) ? '🟢' : '🟡'} ${E([p.modelo || p.equipo, p.cliente].filter(Boolean).join(' · ') || 'Sin equipo')}</div>
      <div class="s">${E(/^\d{4}-\d\d-\d\d$/.test(p.fecha || '') ? U.ddmm(p.fecha) : (p.fecha || ''))} · ${E(p.estado || '')}${p.visitas ? ` · 🔗 ${p.visitas.length + 1} visitas (última ${E(U.ddmm(p.visitas[p.visitas.length - 1].fecha))})` : ''}${p.codigoError ? ' · ' + E(p.codigoError) : ''} · ${E(String(p.problema).slice(0, 90))}</div></div>›</li>`).join('')}</ul></div>`;
  }
  async function viewProblemas() {
    S.pItems = await problemItems();
    const nP = S.pItems.filter(p => !resuelto(p)).length, nR = S.pItems.length - nP;
    let h = `<h2>Problemas</h2>
      <div class="kpis"><div class="kpi"><b>🟡 ${nP}</b><span>pendientes</span></div><div class="kpi"><b>🟢 ${nR}</b><span>resueltos</span></div><div class="kpi"><b>${S.pItems.length}</b><span>en total</span></div></div>
      <div class="btns"><button class="btn pri big" data-act="newProblema">➕ Nuevo problema</button></div>
      <div class="seg" style="margin-top:12px">${[['pend', '🟡 Pendientes'], ['res', '🟢 Resueltos'], ['todos', 'Todos']].map(([k, l]) => `<button data-act="pFiltro" data-v="${k}" class="${S.pFiltro === k ? 'on' : ''}">${l}</button>`).join('')}</div>
      <input id="pSearch" type="search" value="${E(S.pQuery)}" placeholder="Buscar: cliente, equipo, error, glucosa…" style="margin-top:10px">`;
    if (S.histErr) h += `<div class="banner warn" style="margin-top:10px">⚠️ ${E(S.histErr)}</div>`;
    else if (!Drive.configured(S.cfg)) h += '<div class="mute small" style="margin-top:8px">Conectá Drive (pestaña Más) para ver también los problemas de BASE COMUN.</div>';
    h += `<div id="pList" style="margin-top:10px">${problemListHTML()}</div>
      <div class="mute small" style="text-align:center">${S.histAt ? 'Lista de BASE COMUN actualizada ' + new Date(S.histAt).toLocaleTimeString('es-AR', { hour: '2-digit', minute: '2-digit' }) : 'Sin datos de BASE COMUN todavía'} · <a href="#" data-act="histNow">actualizar</a></div>`;
    return h;
  }
  async function problemaForm(p, src) {
    p = p || { fecha: U.today(), estado: 'Pendiente' };
    const cl = await clients(); const opts = clientOptions(cl);
    const provs = [...new Set(S.indice.map(e => e.proveedor))], mods = [...new Set(S.indice.map(e => e.modelo))];
    const est = p.estado && U.ESTADOS.includes(p.estado) ? p.estado : 'Pendiente';
    openSheet(p.id ? 'Problema' : 'Nuevo problema', `
      ${src === 'hist' ? '<div class="banner ok">📚 Está en BASE COMUN. Si lo editás, se actualiza la fila del historial y en NOTAS queda una entrada nueva de "actualización".</div>' : ''}
      <label>Fecha</label><input type="date" id="pFecha" value="${E(p.fecha || U.today())}">
      <label>Cliente</label><input id="pCli" value="${E(p.cliente || '')}" placeholder="Tocá o tipeá para buscar">
      <label>Localidad</label><input id="pLoc" list="plLoc" value="${E(p.localidad || '')}"><datalist id="plLoc">${cl.map(c => `<option value="${E(c.localidad)}">`).join('')}</datalist>
      <label>Equipo del cliente</label><select id="pEqSel"></select><div class="mute small" id="pEqHint"></div>
      <div class="grid2"><div><label>Marca / proveedor</label><input id="pMarca" list="plMarca" value="${E(p.marca || p.proveedor || '')}"></div>
      <div><label>Modelo</label><input id="pModelo" list="plModelo" value="${E(p.modelo || '')}"></div></div>
      <datalist id="plMarca">${provs.map(x => `<option value="${E(x)}">`).join('')}</datalist><datalist id="plModelo">${mods.map(x => `<option value="${E(x)}">`).join('')}</datalist>
      <label>Nº de serie</label><input id="pSerie" value="${E(p.serie || '')}">
      <label>Código de error / mensaje</label><input id="pCod" value="${E(p.codigoError || '')}">
      <label>Síntoma / problema</label><textarea id="pProb">${E(p.problema || '')}</textarea>
      <label>Causa encontrada</label><textarea id="pCausa" style="min-height:50px">${E(p.causa || '')}</textarea>
      <label>Solución aplicada</label><textarea id="pTar">${E(p.tareas || '')}</textarea>
      <label>Repuestos / consumibles</label><input id="pPie" value="${E(p.piezas || '')}">
      <label>Estado</label><div class="seg" id="pEst">${U.ESTADOS.map(x => `<button data-act="pickSeg" data-v="${x}" class="${x === est ? 'on' : ''}">${x}</button>`).join('')}</div>
      <label>Etiquetas</label><input id="pEtq" value="${E(p.etiquetas || '')}" placeholder="#E14 #fluidica">
      ${p.nota || p.baseNota ? `<div class="mute small" style="margin-top:8px">📚 <a href="${E(p.nota || p.baseNota)}" target="_blank" rel="noopener">Ver notas del equipo</a></div>` : ''}
      <div class="btns"><button class="btn pri big" data-act="saveProblema" data-id="${E(p.id || '')}" data-src="${src || ''}">${p.id ? 'Guardar cambios' : 'Guardar problema'}</button>
      ${src === 'problema' ? `<button class="btn bad" data-act="delProblema" data-id="${E(p.id)}">Borrar</button>` : ''}
      ${src === 'hist' ? `<button class="btn bad" data-act="anularHist" data-id="${E(p.id)}">Anular (repetido o cargado por error)</button>` : ''}</div>`, box => {
      clientPicker(box, 'pCli', { loc: 'pLoc' });
      box.querySelector('#pCli').addEventListener('change', e => { const o = opts.find(x => x.nombre === e.target.value); if (o && !val('pLoc')) box.querySelector('#pLoc').value = o.localidad; }, true);
      wireEquipos(box, { sel: 'pEqSel', hint: 'pEqHint', cli: 'pCli', loc: 'pLoc', marca: 'pMarca', modelo: 'pModelo', serie: 'pSerie' });
    });
  }
  async function saveProblema(id, src) {
    const est = document.querySelector('#pEst .on');
    let p = (id && await DB.get('problemas', id)) || null;
    if (!p && id && src === 'hist') { const h = S.hist.find(x => x.id === id) || {}; p = { id, baseNota: h.nota || '', baseAt: Date.now(), created: Date.now() }; }
    if (!p) p = { id: 'P-' + DB.id(), created: Date.now() };
    Object.assign(p, { fecha: val('pFecha'), cliente: val('pCli'), localidad: val('pLoc'), marca: val('pMarca'), modelo: val('pModelo'), serie: val('pSerie'),
      codigoError: val('pCod'), problema: val('pProb'), causa: val('pCausa'), tareas: val('pTar'), piezas: val('pPie'), etiquetas: val('pEtq'),
      estado: est ? est.dataset.v : 'Pendiente' });
    if (!p.problema) return toast('Escribí el síntoma o problema');
    if (p.estado === 'Resuelto' && !p.tareas) return toast('Para marcarlo resuelto, escribí la solución');
    const o = oficial(p.marca, p.modelo); if (o) { p.marca = o.proveedor; p.modelo = o.modelo; }
    p.serie = await serieOficial(p);
    if (baseSig(p) !== p.baseSig) { p.basePend = true; p.baseSigPend = baseSig(p); }
    await DB.put('problemas', p);
    closeSheet(); toast(p.estado === 'Resuelto' ? '🟢 Guardado como resuelto' : '🟡 Guardado como pendiente'); syncSoon(300); render();
  }

  // =====================================================================
  // REMITOS (fotos en las órdenes de service, se leen con el OCR de Drive)
  // =====================================================================
  async function remitosDe(P) {
    const by = {}; for (const v of await DB.all('services')) if (v.fecha >= P.start && v.fecha <= P.end) by[v.id] = v;
    return (await DB.all('photos')).filter(p => p.kind === 'remito' && by[String(p.refId).slice(4)])
      .map(p => ({ p, v: by[p.refId.slice(4)] })).sort((a, b) => (a.v.fecha + a.p.created).localeCompare(b.v.fecha + b.p.created));
  }
  // lee los remitos que faltan; devuelve cuántos leyó (o tira error)
  async function leerRemitos(P) {
    const list = (await remitosDe(P)).filter(x => !x.p.remito);
    if (!list.length) return 0;
    if (!Drive.configured(S.cfg)) throw new Error('Para leer los remitos primero conectá Google Drive (Más → Configurar Drive).');
    if (!navigator.onLine) throw new Error('Sin internet: los remitos se leen cuando tengas señal.');
    let n = 0;
    for (const { p } of list) {
      try { p.ocrTexto = await Drive.ocr(S.cfg, p); p.remito = U.parseRemito(p.ocrTexto); p.ocrErr = ''; n++; }
      catch (e) { p.ocrErr = e.message; await DB.put('photos', p); throw e; }
      await DB.put('photos', p);
      toast(`Leyendo remitos… ${n} de ${list.length}`, 20000);
    }
    return n;
  }
  const svLabel = v => `${U.ddmm(v.fecha)} · ${v.cliente || 'Sin cliente'}${v.equipo ? ' · ' + v.equipo : ''}`;
  async function revisarRemitos() {
    const P = U.periodRange(S.period, S.cfg.cierre);
    const list = await remitosDe(P);
    openSheet('Remitos del mes', `
      <div class="mute small">Revisá lo que se leyó. <b>Destildá los renglones tachados</b> o que no correspondan y corregí lo que esté mal. Lo que quede tildado sale en la hoja "Remitos" del resumen de services.</div>
      ${list.map(({ p, v }, i) => {
        const r = p.remito;
        return `<div class="card rem" data-i="${i}" data-id="${p.id}" style="margin-top:12px">
          <div class="t"><b>${E(svLabel(v))}</b> ${r && r.revisado ? '<span class="mute small">✓ revisado</span>' : ''}</div>
          <img src="${objURL(p.blob)}" alt="" style="width:100%;max-height:260px;object-fit:contain;margin:8px 0;border-radius:8px;background:#eee">
          ${!r ? `<div class="banner warn">${p.ocrErr ? '⚠️ ' + E(p.ocrErr) : 'Todavía no se leyó.'}</div>` : `
          <div class="grid2"><div><label>N° de remito</label><input class="rNum" value="${E(r.numero)}" placeholder="0012-00000000"></div>
          <div><label>Fecha</label><input type="date" class="rFec" value="${E(r.fecha)}"></div></div>
          <label>Cliente</label><input class="rCli" value="${E([r.codCliente, r.cliente].filter(Boolean).join(' - '))}">
          <label>Artículos</label><div class="rItems">${(r.items || []).map(it => remItemHTML(it)).join('')}</div>
          <button class="btn ghost" data-act="remAddItem" style="min-height:36px">➕ Agregar renglón</button>
          <details style="margin-top:6px"><summary class="mute small">Texto leído</summary><pre class="code">${E(p.ocrTexto || '')}</pre></details>`}
        </div>`;
      }).join('') || '<div class="empty">No hay fotos de remitos en este período.</div>'}
      <div class="btns"><button class="btn pri big" data-act="remSave">Guardar revisión</button></div>`);
  }
  const remItemHTML = it => `<div class="rIt" style="display:grid;grid-template-columns:28px 70px 44px 1fr;gap:6px;align-items:center;margin:4px 0">
    <input type="checkbox" class="iOk" style="width:22px;height:22px" ${it.ok !== false ? 'checked' : ''}>
    <input class="iCod" value="${E(it.codigo || '')}" inputmode="numeric" placeholder="Cód.">
    <input class="iCant" value="${E(it.cant ?? 1)}" inputmode="decimal">
    <input class="iDesc" value="${E([it.catalogo, it.desc].filter(Boolean).join(' · '))}" placeholder="Descripción"${it.duda ? ' style="border-color:#d97706"' : ''}></div>`;
  async function saveRemitos() {
    for (const box of document.querySelectorAll('.card.rem')) {
      const p = await DB.get('photos', box.dataset.id); if (!p || !p.remito) continue;
      const q = c => box.querySelector(c).value.trim();
      const cli = q('.rCli'), m = cli.match(/^(\d{2,6})\s*-\s*(.+)$/);
      Object.assign(p.remito, { numero: q('.rNum'), fecha: q('.rFec'), codCliente: m ? m[1] : '', cliente: m ? m[2] : cli, revisado: true,
        items: [...box.querySelectorAll('.rIt')].map(x => {
          const d = x.querySelector('.iDesc').value.trim(), k = d.indexOf(' · ');
          return { ok: x.querySelector('.iOk').checked, codigo: x.querySelector('.iCod').value.trim(), cant: U.num(x.querySelector('.iCant').value) ?? 1,
            catalogo: k > 0 ? d.slice(0, k) : '', desc: k > 0 ? d.slice(k + 3) : d };
        }).filter(x => x.codigo || x.desc) });
      await DB.put('photos', p);
    }
    closeSheet(); toast('Remitos revisados ✓'); render();
  }
  // filas para la hoja "Remitos" del resumen de services
  function remitoRows(list) {
    const out = [];
    for (const { p, v } of list) {
      const r = p.remito, sv = svLabel(v);
      if (!r) { out.push({ sv, estado: 'Sin leer', foto: p.driveName || '' }); continue; }
      const its = (r.items || []).filter(x => x.ok !== false);
      const base = { sv, fecha: r.fecha, numero: r.numero, cliente: [r.codCliente, r.cliente].filter(Boolean).join(' - '), np: r.np || '', estado: r.revisado ? 'Revisado' : 'Sin revisar', foto: p.driveName || '' };
      if (!its.length) out.push(base);
      for (const it of its) out.push(Object.assign({}, base, { codigo: it.codigo, cant: it.cant, catalogo: it.catalogo, desc: it.desc }));
    }
    return out;
  }
  // antes de exportar: lee lo que falte (si se puede) y arma las filas
  async function remitosParaExportar(P) {
    try { const n = await leerRemitos(P); if (n) toast(`${n} remito(s) leídos ✓`); }
    catch (e) { toast('Remitos: ' + e.message, 6000); }
    return await remitosDe(P);
  }

  // =====================================================================
  // PESTAÑA MES (cierre mensual)
  // =====================================================================
  async function viewMes() {
    const key = S.period || U.periodOf(U.today(), S.cfg.cierre);
    S.period = key;
    const P = U.periodRange(key, S.cfg.cierre);
    const dm = await daysMap();
    const svcs = (await DB.all('services')).filter(v => v.fecha >= P.start && v.fecha <= P.end);
    const trs = (await trips()).filter(t => t.desde <= P.end && (t.hasta || t.desde) >= P.start);
    const photos = await DB.all('photos');
    let extra = 0, km = 0, trab = 0;
    const svcBy = {}; for (const v of svcs) (svcBy[v.fecha] = svcBy[v.fecha] || []).push(v);
    const tById = {}; for (const t of await trips()) tById[t.id] = t;
    const rows = P.days.map(s => XL.resolveDay(s, dm[s], S.cfg, S.fillMissing, svcBy[s], tById));
    for (const r of rows) { extra += r.extra; if (r.inicio) trab++; if (r.viaje === 'SI' && r.km) km += r.km; }
    const sinCargar = P.days.filter(s => !dm[s] && !U.isWeekend(s));
    const pendFotos = photos.filter(p => !p.synced).length;
    const sinFoto = svcs.filter(v => !photos.some(p => p.refId === v.id)).length;
    let h = `<div class="daynav"><button data-act="perPrev">‹</button><div class="d"><b>${P.mesFin} ${P.year}</b><span class="mute small">del ${U.ddmmyy(P.start)} al ${U.ddmmyy(P.end)}</span></div><button data-act="perNext">›</button></div>
      <div class="kpis"><div class="kpi"><b>${trab}</b><span>días trabajados</span></div><div class="kpi"><b>${U.fmtHs(extra)}</b><span>hs extra</span></div><div class="kpi"><b>${trs.length}</b><span>viajes</span></div>
      <div class="kpi"><b>${svcs.length}</b><span>services</span></div><div class="kpi"><b>${km}</b><span>km recorridos</span></div><div class="kpi"><b>${pendFotos}</b><span>fotos sin subir</span></div></div>`;
    if (sinFoto) h += `<div class="banner warn">${sinFoto} orden(es) de service sin foto de la hoja firmada.</div>`;
    const exPend = (await DB.all('expenses')).filter(e => !e.rendido && e.fecha >= P.start && e.fecha <= P.end);
    if (exPend.length) h += `<div class="banner warn">💳 ${exPend.length} gasto(s) del período sin rendir (${U.money(suma(exPend))}). La rendición se hace aparte, desde la pestaña Gastos. <a href="#" data-act="goGastos">Ir a Gastos</a></div>`;
    const rems = await remitosDe(P);
    if (rems.length) {
      const leidos = rems.filter(x => x.p.remito).length, rev = rems.filter(x => x.p.remito && x.p.remito.revisado).length;
      h += `<div class="card"><b>🧾 Remitos: ${rems.length}</b><div class="mute small">Leídos ${leidos} · revisados ${rev}. Al armar la carpeta del mes o guardar el cierre en Drive se leen los que falten.</div>
        <div class="btns two">${leidos < rems.length ? '<button class="btn pri" data-act="remLeer">Leer remitos</button>' : ''}<button class="btn" data-act="remRevisar">Revisar remitos</button></div></div>`;
    }
    if (sinCargar.length) h += `<div class="card"><label style="margin:0;display:flex;gap:10px;align-items:center;color:var(--ink);font-size:15px"><input type="checkbox" id="fillMissing" style="width:22px;height:22px" ${S.fillMissing ? 'checked' : ''}>
      Completar los ${sinCargar.length} días hábiles sin cargar como jornada normal (${S.cfg.inicio} a ${S.cfg.fin})</label>
      <div class="mute small" style="margin-top:6px">${sinCargar.map(U.ddmm).join(', ')}</div></div>`;
    h += `<div class="btns"><button class="btn pri big" data-act="genHoras">📊 Generar reporte (planilla de horas)</button>
      <button class="btn" data-act="zipMes">🗂️ Carpeta de cierre del mes (.zip)</button>
      ${Drive.configured(S.cfg) ? '<button class="btn" data-act="driveMes">☁️ Guardar cierre en Drive</button>' : ''}</div>`;
    h += `<h3>Vista previa</h3><div class="card"><ul class="list">${rows.map(r => `<li class="${dayClass(dm[r.date], r.date)}" data-act="goDay" data-d="${r.date}"><div class="grow"><div class="t">${U.DIAS[U.dow(r.date)]} ${U.ddmm(r.date)} ${r.viaje === 'SI' ? '🚗' : (r.tipo === 'otra' ? '📍' : '')}</div>
      <div class="s">${r.inicio ? `${r.inicio}–${r.fin}` : ''}${r.localidad ? ' · ' + E(r.localidad) : ''}${r.traslado ? ' · ' + E(r.traslado) : ''}${r.obs ? ' · ' + E(r.obs) : ''}${r.auto ? ' · (auto)' : ''}</div></div>
      ${r.extra ? `<span class="status ${U.TIPOS[r.tipo] && U.TIPOS[r.tipo].viaje ? 'viaje' : 'extra'}">+${U.fmtHs(r.extra)}</span>` : (r.missing && !r.auto ? '<span class="status falta">vacío</span>' : '')}</li>`).join('')}</ul></div>`;
    return h;
  }
  async function genHoras() {
    if (!S.cfg.empleado) { toast('Primero poné tu nombre en Más → Ajustes'); S.tab = 'mas'; return render(); }
    const P = U.periodRange(S.period, S.cfg.cierre);
    const svcs = (await DB.all('services')).filter(v => v.fecha >= P.start && v.fecha <= P.end);
    return XL.buildHoras({ periodKey: S.period, days: await daysMap(), services: svcs, clients: await clients(), cfg: S.cfg, fillMissing: S.fillMissing, trips: await trips() });
  }
  async function zipMes() {
    const P = U.periodRange(S.period, S.cfg.cierre);
    const zip = new JSZip();
    const base = U.safe(`Cierre ${P.key} ${P.mesFin} ${P.year}`);
    const f = zip.folder(base);
    const h = await genHoras(); if (!h) return null;
    f.file(h.filename, h.buffer);
    const svcs = (await DB.all('services')).filter(v => v.fecha >= P.start && v.fecha <= P.end).sort((a, b) => a.fecha.localeCompare(b.fecha));
    await addServicesToZip(f.folder('Services'), svcs, `Resumen services ${P.mesFin} ${P.year}`, await remitosParaExportar(P));
    for (const d of P.days) for (const p of await photosOf('day:' + d)) { const x = await describePhoto(p); f.folder('Licencias por estudio').file(x ? x.name : p.id + '.jpg', p.blob); }
    // las rendiciones de gastos ya no van en el cierre del mes: se hacen desde la pestaña Gastos
    return { blob: await zip.generateAsync({ type: 'blob' }), filename: base + '.zip', P, horas: h };
  }

  // =====================================================================
  // PESTAÑA MÁS (clientes, ajustes, Drive, copia de seguridad)
  // =====================================================================
  async function viewMas() {
    const cl = await clients();
    const st = Drive.state();
    const c = S.cfg;
    // localidades (con sus km) y, en cada una, todos los clientes de la base única (Equipos en clientes, services, problemas, HISTORIAL)
    const todos = await clientesTodos(), deLoc = L => todos.filter(x => x.localidad && simp(x.localidad) === simp(L)).map(x => x.nombre).sort((p, q) => p.localeCompare(q));
    const sinKm = [...new Map(todos.filter(x => x.localidad && !cl.some(c => simp(c.localidad) === simp(x.localidad))).map(x => [simp(x.localidad), x.localidad])).values()].sort();
    let h = `<h2>Localidades y clientes</h2><div class="mute small" style="margin:-4px 0 8px">Los clientes salen solos de "Equipos en clientes" y de tus services. Acá solo se cargan los km de cada localidad.</div>
      <div class="card"><ul class="list">${cl.map(x => { const n = deLoc(x.localidad); return `<li data-act="editClient" data-id="${x.id}"><div class="grow"><div class="t">${E(x.localidad)}</div><div class="s">${n.length ? E(n.join(' · ')) : '<span class="mute">sin clientes todavía</span>'}</div></div><span class="amount">${x.km ?? '?'} km</span></li>`; }).join('')}
      ${sinKm.map(L => `<li data-act="editClient" data-loc="${E(L)}"><div class="grow"><div class="t">${E(L)}</div><div class="s">${E(deLoc(L).join(' · '))}</div></div><span class="amount" style="color:var(--bad,#c00)">¿km?</span></li>`).join('')}</ul>
      <div class="btns"><button class="btn" data-act="editClient">➕ Agregar localidad</button></div></div>`;
    h += `<h2>Ajustes</h2><div class="card">
      <label>Empleado/a (como figura en la planilla)</label><input id="cEmp" value="${E(c.empleado)}" placeholder="Apellido Nombre">
      <div class="grid2"><div><label>Sector</label><input id="cSec" value="${E(c.sector)}"></div><div><label>Sucursal</label><input id="cSuc" value="${E(c.sucursal)}"></div>
      <div><label>Jornada desde</label><input type="time" id="cIni" value="${E(c.inicio)}"></div><div><label>Jornada hasta</label><input type="time" id="cFin" value="${E(c.fin)}"></div>
      <div><label>Día de cierre del período</label><input inputmode="numeric" id="cCie" value="${E(c.cierre)}"></div><div><label>Sigla sucursal (archivo)</label><input id="cSig" value="${E(c.sucursalCorta)}"></div></div>
      <label>Mail para enviar los archivos</label><input type="email" id="cMail" value="${E(c.mailTo || '')}" placeholder="servicebb@pharmacorp.com.ar">
      <label>WhatsApp de Yazmin (para avisar los mantenimientos)</label><input type="tel" id="cYaz" value="${E(c.yazTel || '')}" placeholder="Ej: 549291…">
      <label style="display:flex;gap:10px;align-items:center;color:var(--ink)"><input type="checkbox" id="cPre" style="width:22px;height:22px" ${c.prefijoExtra ? 'checked' : ''}> Anteponer "X hs extra:" en observaciones</label>
      <div class="btns"><button class="btn pri" data-act="saveCfg">Guardar ajustes</button><button class="btn" data-act="checkFeriados">📅 Buscar feriados nacionales ahora</button></div></div>`;
    h += `<h2>Respaldo en Google Drive</h2><div class="card">
      ${Drive.configured(c) ? `<div class="banner ${st.lastError ? 'bad' : 'ok'}">${st.lastError ? '⚠️ ' + E(st.lastError) : '✅ Conectado.'} Fotos en cola: ${st.pending}.</div>
        <div class="btns two"><button class="btn pri" data-act="syncNow">Subir ahora</button><button class="btn" data-act="testDrive">Probar conexión</button></div>
        <div class="mute small" style="margin-top:8px">💬 Para guardar mensajes o audios de WhatsApp: en WhatsApp mantené apretado el mensaje → Compartir → Pharmapp. O cargalos acá:</div><div class="btns two"><button class="btn" data-act="waTexto">💬 Pegar un texto</button><button class="btn" data-act="waManual">📎 Elegir audio o archivo</button></div>`
        : `<div class="mute">Las fotos se guardan en el celu y, cuando hay internet, se suben solas a una carpeta "Pharmapp" de tu Drive, ordenadas por mes. Se configura una sola vez.</div>`}
      <div class="btns"><button class="btn" data-act="driveSetup">${Drive.configured(c) ? 'Ver configuración' : '⚙️ Configurar Drive'}</button></div></div>`;
    const bp = (await DB.all('services')).filter(v => v.basePend && !v.baseOff).length + (await DB.all('problemas')).filter(v => v.basePend).length;
    h += `<h2>BASE COMUN (historial de services)</h2><div class="card">
      <div class="mute small">Cada orden con síntoma y solución se guarda en la planilla <b>HISTORIAL DE SERVICES</b> y en las notas del equipo (<b>NOTAS/Proveedor/Notas - Modelo</b>) de la carpeta BASE COMUN de Drive, para que la lean CHATBOTCORP y SERVICEBOT.</div>
      ${!Drive.configured(c) ? '<div class="banner warn" style="margin-top:8px">Primero conectá Google Drive (abajo).</div>'
        : `<div class="banner ${S.base.err ? 'bad' : 'ok'}" style="margin-top:8px">${S.base.err ? '⚠️ ' + E(S.base.err) : '✅ Funcionando.'} Pendientes de mandar: ${bp}. Equipos en el INDICE: ${S.indice.length}.</div>`}
      <label>Carpeta BASE COMUN (link, opcional)</label><input id="cBase" value="${E(c.baseComun || '')}" placeholder="Si lo dejás vacío, la busca por nombre">
      <div class="btns"><button class="btn pri" data-act="saveBase">Guardar</button>
      ${Drive.configured(c) ? `<button class="btn" data-act="baseNow">📚 Mandar pendientes ahora</button><button class="btn" data-act="baseIndice">🔄 Actualizar lista de equipos (INDICE)</button>
      <button class="btn ghost" data-act="baseOld">Mandar también los services que cargué antes</button>
      <button class="btn" data-act="importViajes">🧳 Importar viajes de service (2025–2026)</button>` : ''}</div></div>`;
    h += `<h2>Copia de seguridad</h2><div class="card"><div class="mute small">Todo se guarda en este celu. Además de Drive, podés bajar una copia de tus datos (sin fotos) o restaurarla en otro celu.</div>
      <div class="btns two"><button class="btn" data-act="exportJson">⬇️ Exportar datos</button><button class="btn" data-act="importJson">⬆️ Restaurar</button></div></div>
      <div class="mute small" style="text-align:center;margin:16px 0">Pharmapp v28 · funciona sin internet</div>`;
    return h;
  }
  async function importViajes() {
    if (!Drive.configured(S.cfg)) return toast('Primero conectá Google Drive (más abajo).', 4000);
    if (!navigator.onLine) return toast('Sin internet: probá cuando tengas señal');
    toast('Buscando los viajes en BASE COMUN…', 15000);
    let j;
    try { j = await Drive.viajes(S.cfg); } catch (e) { return toast('No se pudo: ' + e.message, 7000); }
    const list = (j && j.viajes) || [];
    const ex = await DB.all('trips');
    const loc = x => norm(x).normalize('NFD').replace(/[^a-z]/g, '');
    const ya = v => ex.some(t => (v.importId && t.importId === v.importId) ||
      (loc(t.localidad) === loc(v.localidad) && t.desde <= (v.hasta || v.desde) && (t.hasta || t.desde) >= v.desde));
    const nuevos = list.filter(v => v.desde && !ya(v));
    if (!nuevos.length) return toast(`Ya tenías los ${list.length} viajes cargados ✓`, 4000);
    if (!ask(`Se van a agregar ${nuevos.length} viaje(s) a la pestaña Viajes${list.length > nuevos.length ? ` (${list.length - nuevos.length} ya estaban)` : ''}.\n\nSolo quedan anotados: no se cargan días ni horas, ni km, ni rendiciones.\n\n¿Seguir?`)) return;
    for (const v of nuevos) await DB.put('trips', { id: DB.id(), importId: v.importId, importado: true, motivo: v.motivo || '', localidad: v.localidad || '', cliente: v.cliente || '',
      desde: v.desde, hasta: v.hasta || v.desde, traslado: '', estado: 'cerrado', historial: v.historial || '', fechaAprox: !!v.fechaAprox, saldoIda: null, created: Date.now() });
    toast(`${nuevos.length} viaje(s) importados ✓`, 4000); render();
  }
  async function clientForm(id, loc) {
    const c = (id && await DB.get('clients', id)) || { localidad: loc || '' };
    const n = c.localidad ? (await clientesTodos()).filter(x => x.localidad && simp(x.localidad) === simp(c.localidad)).map(x => x.nombre).sort((p, q) => p.localeCompare(q)) : [];
    openSheet(id ? 'Editar localidad' : 'Nueva localidad', `
      <label>Localidad</label><input id="lLoc" value="${E(c.localidad || '')}" placeholder="Ej: TRES ARROYOS">
      <label>Km desde la base</label><input inputmode="numeric" id="lKm" value="${E(c.km ?? '')}">
      ${c.localidad ? `<label>Clientes de esta localidad</label><div class="card" style="margin:4px 0">${n.length ? `<ul class="list">${n.map(x => `<li><div class="grow">${E(x)}</div></li>`).join('')}</ul>` : '<div class="mute">Todavía ninguno.</div>'}</div>` : ''}
      <div class="mute small">Los clientes se cargan una sola vez en la app "Equipos en clientes" (o aparecen solos cuando cargás un service). Acá van solo los km.</div>
      <div class="btns"><button class="btn pri big" data-act="saveClient" data-id="${id || ''}">Guardar</button>${id ? `<button class="btn bad" data-act="delClient" data-id="${id}">Borrar</button>` : ''}</div>`);
  }
  function driveSetup() {
    if (!S.cfg.driveToken) { S.cfg.driveToken = Array.from(crypto.getRandomValues(new Uint8Array(12))).map(b => b.toString(16).padStart(2, '0')).join(''); saveCfg(); }
    const code = Drive.scriptCode(S.cfg.driveToken, S.cfg.driveRoot);
    openSheet('Configurar Google Drive', `
      ${Drive.configured(S.cfg) ? `<div class="banner ok"><b>¿Ya lo tenías configurado?</b> Para leer los remitos, importar los viajes y ver los equipos de cada cliente hay que actualizar el script (versión 9) una vez:
        <ol style="padding-left:20px;margin:6px 0">
          <li>Entrá a <b>script.google.com</b> y abrí tu proyecto de Pharmapp.</li>
          <li>Borrá todo el código, pegá el de abajo (botón Copiar) y guardá 💾.</li>
          <li><b>Implementar → Gestionar implementaciones → ✏️ editar</b>. En "Versión" elegí <b>Nueva versión</b> y tocá <b>Implementar</b>.</li>
          <li>Dar el permiso de mail: arriba, al lado de ▶ Ejecutar, elegí la función <b>probarMail</b> y tocá <b>▶ Ejecutar</b> → <b>Revisar permisos</b> → tu cuenta → (si dice "Google no verificó esta app": Configuración avanzada → Ir a …) → <b>Permitir</b>. Te llega un mail de prueba a tu casilla.</li>
          <li>Dar el permiso de BASE COMUN: elegí la función <b>probarBase</b> y tocá <b>▶ Ejecutar</b> → aceptá los permisos igual que antes. Crea la planilla HISTORIAL DE SERVICES si no existe.</li>
          <li>Dar el permiso para leer remitos: elegí la función <b>probarOcr</b> y tocá <b>▶ Ejecutar</b> → aceptá los permisos. En el registro tiene que decir "Lectura de remitos OK".</li></ol>
        Si ya tenías la versión 6, 7 u 8, alcanza con los pasos 1, 2 y 3. Después, en Más → BASE COMUN tocá "Actualizar lista de equipos".
        La URL no cambia, no hay que tocar nada más acá.</div>` : ''}
      <div class="mute">Se hace una sola vez, mejor desde la compu:</div>
      <ol style="padding-left:20px;margin:8px 0">
        <li>Entrá a <b>script.google.com</b> con tu cuenta de Google y tocá <b>Nuevo proyecto</b>.</li>
        <li>Borrá lo que hay y pegá el código de abajo (botón Copiar). Guardá.</li>
        <li>Arriba a la derecha: <b>Implementar → Nueva implementación → Aplicación web</b>. "Ejecutar como": <b>Yo</b>. "Quién tiene acceso": <b>Cualquier usuario</b> (ojo: no "con cuenta de Google"). Implementar y aceptar los permisos (si dice "Google no verificó esta app", tocá Configuración avanzada → Ir a … y Permitir).</li>
        <li>Copiá la <b>URL de la aplicación web</b> y pegala acá abajo.</li></ol>
      <pre class="code">${E(code)}</pre>
      <div class="btns two"><button class="btn" data-act="copyScript">📋 Copiar código</button><button class="btn" data-act="shareScript">📤 Enviarme el código</button></div>
      <label>URL de la aplicación web</label><input id="dUrl" value="${E(S.cfg.driveUrl)}" placeholder="https://script.google.com/macros/s/…/exec">
      <div class="btns"><button class="btn pri big" data-act="saveDrive">Guardar y probar</button></div>
      <div id="dErr" class="banner bad hidden" style="margin-top:10px"></div>
      <div class="mute small">El código lleva una clave secreta propia de este celu para que nadie más pueda subir archivos a tu Drive.</div>`);
  }

  // =====================================================================
  // FERIADOS NACIONALES (una vez por semana, con confirmación)
  // =====================================================================
  async function fetchFeriados(yr) {
    try {
      const r = await fetch(`https://api.argentinadatos.com/v1/feriados/${yr}`);
      if (r.ok) return (await r.json()).map(x => ({ fecha: x.fecha, nombre: x.nombre, tipo: x.tipo || '' }));
    } catch (e) { /* probamos la otra fuente */ }
    const r = await fetch(`https://date.nager.at/api/v3/PublicHolidays/${yr}/AR`);
    if (!r.ok) throw new Error('sin respuesta');
    return (await r.json()).map(x => ({ fecha: x.date, nombre: x.localName, tipo: '' }));
  }
  async function checkFeriados(force) {
    if (!navigator.onLine) { if (force) toast('Sin internet: probá cuando tengas señal'); return; }
    if (!force && Date.now() - (S.cfg.lastFeriados || 0) < 7 * 864e5) return;
    const y = new Date().getFullYear();
    let list = [];
    for (const yr of [y, y + 1]) { try { list = list.concat(await fetchFeriados(yr)); } catch (e) { /* año todavía no publicado */ } }
    if (!list.length) { if (force) toast('No pude consultar los feriados ahora'); return; }
    S.cfg.lastFeriados = Date.now(); await saveCfg();
    const desde = U.periodRange(U.periodOf(U.today(), S.cfg.cierre), S.cfg.cierre).start;
    const dm = await daysMap();
    const ign = S.cfg.feriadosIgnorados || [];
    list = list.filter((f, i) => list.findIndex(x => x.fecha === f.fecha) === i);
    S.feriadosNuevos = list.filter(f => f.fecha >= desde && !ign.includes(f.fecha) && !(dm[f.fecha] && (dm[f.fecha].tipo === 'feriado' || dm[f.fecha].feriado)))
      .sort((a, b) => a.fecha.localeCompare(b.fecha));
    if (force && !S.feriadosNuevos.length) toast('No hay feriados nuevos para marcar ✓');
    if (S.tab === 'dia' || force) render();
    if (force && S.feriadosNuevos.length) showFeriados();
  }
  async function showFeriados() {
    const dm = await daysMap();
    const list = S.feriadosNuevos || [];
    openSheet('Feriados nacionales', `
      <div class="mute">Marcá los que querés cargar. Los puentes turísticos vienen sin marcar porque dependen de la empresa.</div>
      <div class="card" style="margin-top:10px"><ul class="list">${list.map((f, i) => {
        const r = dm[f.fecha];
        const trab = r && !U.SIN_TRABAJO.includes(r.tipo);
        const puente = /puente/i.test(f.tipo);
        return `<li><label style="display:flex;gap:10px;align-items:center;margin:0;color:var(--ink);font-size:15px;width:100%">
          <input type="checkbox" class="ferChk" data-i="${i}" style="width:22px;height:22px;flex:none" ${puente ? '' : 'checked'}>
          <span class="grow"><b>${U.DIAS[U.dow(f.fecha)]} ${U.ddmmyy(f.fecha)}</b> · ${E(f.nombre)}${puente ? ' <span class="mute small">(puente)</span>' : ''}
          ${trab ? '<div class="mute small">Ya cargaste trabajo ese día: queda como feriado trabajado y todas las horas cuentan como extra.</div>' : ''}</span></label></li>`;
      }).join('')}</ul></div>
      <div class="btns two"><button class="btn ghost" data-act="ferLater">Ahora no</button><button class="btn pri" data-act="ferApply">Marcar seleccionados</button></div>`);
  }
  async function applyFeriados() {
    const list = S.feriadosNuevos || [];
    const ign = new Set(S.cfg.feriadosIgnorados || []);
    let n = 0;
    for (const el of document.querySelectorAll('.ferChk')) {
      const f = list[Number(el.dataset.i)];
      if (!el.checked) { ign.add(f.fecha); continue; }
      const r = await DB.get('days', f.fecha);
      if (r && !U.SIN_TRABAJO.includes(r.tipo)) { r.feriado = true; r.feriadoNombre = f.nombre; await DB.put('days', r); }
      else await DB.put('days', { date: f.fecha, tipo: 'feriado', obs: (f.nombre || '').toUpperCase(), updated: Date.now() });
      n++;
    }
    S.cfg.feriadosIgnorados = [...ign]; await saveCfg();
    S.feriadosNuevos = []; closeSheet(); toast(`${n} feriado(s) cargados ✓`); render();
  }

  // =====================================================================
  // RENDER Y EVENTOS
  // =====================================================================
  async function render() {
    freeURLs();
    S.compDays = new Set((await DB.all('photos')).filter(p => p.kind === 'estudio' && p.refId).map(p => p.refId.slice(4)));
    S.tripTras = {}; for (const t of await DB.all('trips')) if (t.traslado) S.tripTras[t.id] = t.traslado;
    document.querySelectorAll('.tabs button').forEach(b => b.classList.toggle('on', b.dataset.tab === S.tab));
    const v = { dia: viewDia, viajes: viewViajes, gastos: viewGastos, services: viewServices, problemas: viewProblemas, mes: viewMes, mas: viewMas }[S.tab];
    try { $('#view').innerHTML = await v(); } catch (e) { console.error(e); $('#view').innerHTML = `<div class="banner bad">Error: ${E(e.message)}</div>`; }
    const dp = $('#dayPick'); if (dp) dp.onchange = () => { if (dp.value) { S.day = dp.value; render(); } };
    const fm = $('#fillMissing'); if (fm) fm.onchange = () => { S.fillMissing = fm.checked; render(); };
    const ps = $('#pSearch'); if (ps) ps.oninput = () => { S.pQuery = ps.value; $('#pList').innerHTML = problemListHTML(); };
    if (S.tab === 'problemas') refreshHist(false).then(ch => { if (ch && S.tab === 'problemas') render(); });
    paintPill(Drive.state());
  }
  async function refreshThumbs(rem) {
    const box = $(rem ? '#thumbsR' : '#thumbs'); if (!box) return;
    const ref = currentRefId ? (rem ? 'rem:' + currentRefId : currentRefId) : null;
    box.innerHTML = thumbsHTML(ref ? await photosOf(ref) : [], rem ? pendingRemitos : pendingPhotos, !!rem);
  }
  let currentRefId = null;

  const actions = {
    closeSheet,
    showFeriados, ferApply: applyFeriados, ferLater: () => { S.feriadosNuevos = []; closeSheet(); render(); },
    checkFeriados: () => checkFeriados(true),
    tab: el => { S.tab = el.dataset.tab; S.tripId = null; render(); },
    install: async () => { if (S.installEvt) { S.installEvt.prompt(); await S.installEvt.userChoice; S.installEvt = null; render(); } },
    dayPrev: () => { S.day = U.addDays(S.day, -1); render(); },
    dayNext: () => { S.day = U.addDays(S.day, 1); render(); },
    goGastos: () => { S.tab = 'gastos'; render(); window.scrollTo(0, 0); },
    goDay: el => { S.day = el.dataset.d; S.tab = 'dia'; render(); window.scrollTo(0, 0); },
    quickNormal: async () => { await DB.put('days', { date: S.day, tipo: 'normal', inicio: S.cfg.inicio, fin: S.cfg.fin, obs: '', updated: Date.now() }); toast('Jornada normal cargada ✓'); render(); },
    quickTipo: async el => { await DB.put('days', { date: S.day, tipo: el.dataset.tipo, updated: Date.now() }); toast(U.TIPOS[el.dataset.tipo].label + ' ✓'); render(); },
    editDay: el => editDay(el.dataset.tipo),
    saveDay,
    delDay: async () => { if (ask('¿Borrar lo cargado en este día?')) { await DB.del('days', S.day); for (const p of await photosOf('day:' + S.day)) if (!p.synced) await DB.del('photos', p.id); render(); } },
    fillPending: async () => {
      const P = U.periodRange(U.periodOf(S.day, S.cfg.cierre), S.cfg.cierre); const dm = await daysMap(); let n = 0;
      for (const d of P.days) if (d <= U.today() && !dm[d] && !U.isWeekend(d)) { await DB.put('days', { date: d, tipo: 'normal', inicio: S.cfg.inicio, fin: S.cfg.fin, updated: Date.now() }); n++; }
      toast(`${n} días cargados ✓`); render();
    },
    newTrip: () => tripForm(),
    dayNewTrip: async () => {
      if (!val('dLoc')) return toast('Primero elegí la localidad');
      const svs = (await DB.all('services')).filter(v => v.fecha === S.day);
      const t = await quickTrip({ fecha: S.day, localidad: val('dLoc'), cliente: val('dCli'), traslado: val('dTras'), motivo: svcMotivo(svs) || val('dCli') || val('dLoc') });
      let n = 0; for (const v of svs.filter(x => !x.tripId)) { v.tripId = t.id; await DB.put('services', v); n++; }
      const sel = $('#dTrip'); sel.insertAdjacentHTML('beforeend', `<option value="${t.id}">✓ ${E(tripName(t))} ${U.ddmm(t.desde)}</option>`); sel.value = t.id;
      toast(`Viaje creado ✓${n ? ` con ${n} orden(es) de service` : ''}. Anotá el saldo de la VISA en la pestaña Viajes`, 4500);
    },
    svcNewTrip: async () => {
      const f = val('sFecha'); if (!f) return toast('Poné la fecha');
      const on = document.querySelector('#sTras .on');
      const t = await quickTrip({ fecha: f, localidad: val('sLoc'), cliente: val('sCli'), motivo: [val('sEq') || val('sModelo'), val('sCli')].filter(Boolean).join(' ') || val('sLoc'),
        traslado: on && U.TRASLADO_VIAJE.includes(on.dataset.v) ? on.dataset.v : '' });
      const sel = $('#sTrip'); sel.insertAdjacentHTML('beforeend', `<option value="${t.id}">✓ ${E(tripName(t))} ${U.ddmm(t.desde)}</option>`); sel.value = t.id;
      toast('Viaje creado ✓ Anotá el saldo de la VISA en la pestaña Viajes', 4500);
    },
    editTrip: async el => tripForm(await DB.get('trips', el.dataset.id)),
    saveTrip: el => saveTrip(el.dataset.id),
    openTrip: el => { S.tab = 'viajes'; S.tripId = el.dataset.id; render(); window.scrollTo(0, 0); },
    backTrips: () => { S.tripId = null; render(); },
    newExpense: el => { currentRefId = null; expenseForm(el.dataset.trip || ''); },
    rendirForm: () => rendirForm(),
    rendirTrip: el => rendirForm({ tripId: el.dataset.id }),
    rendirGo: () => rendirGo(),
    verRendicion: el => verRendicion(el.dataset.id),
    rendDeshacer: el => rendDeshacer(el.dataset.id),
    rendRebajar: el => rendRebajar(el.dataset.id),
    gFiltro: el => { S.gF = Object.assign(S.gF || {}, { [el.dataset.k]: el.dataset.v }); render(); },
    desmarcarGasto: async el => { const e = await DB.get('expenses', el.dataset.id); if (!e || !ask('¿Desmarcar este gasto? Vuelve a "sin rendir" y sale en la próxima rendición.')) return;
      delete e.rendido; delete e.rendicion; await DB.put('expenses', e);
      if (e.tripId) { const t = await DB.get('trips', e.tripId); if (t && t.rendido) { delete t.rendido[e.medio === 'visa' ? 'visa' : 'personal']; if (!Object.keys(t.rendido).length) delete t.rendido; await DB.put('trips', t); } }
      closeSheet(); toast('Gasto desmarcado ✓'); render(); },
    rlRango: el => {
      const des = $('#rlDes'), has = $('#rlHas');
      if (el.dataset.desde) { des.value = el.dataset.desde; has.value = U.today(); }
      else { const d = Number(el.dataset.d); des.value = d ? U.addDays(U.today(), -(d - 1)) : '2000-01-01'; has.value = U.today(); }
      rlAplicar();
    },
    visaAjuste: () => visaAjusteForm(),
    visaAjusteSave: async () => {
      const saldo = U.num(val('vaSal')); if (saldo == null) return toast('Poné el saldo');
      const x = (await DB.get('settings', 'visaAjustes')) || { key: 'visaAjustes', value: [] };
      x.value.push({ fecha: val('vaFec') || U.today(), ts: Date.now(), saldo, nota: val('vaNota') });
      await DB.put('settings', x); closeSheet(); toast('Saldo guardado ✓'); render();
    },
    editExpense: async el => { currentRefId = el.dataset.id; expenseForm(null, await DB.get('expenses', el.dataset.id)); },
    saveExpense: el => saveExpense(el.dataset.id, el.dataset.trip, !!el.dataset.rendir),
    delExpense: async el => { if (!ask('¿Borrar este gasto?')) return; await DB.del('expenses', el.dataset.id); for (const p of await photosOf(el.dataset.id)) if (!p.synced) await DB.del('photos', p.id); closeSheet(); render(); },
    finishTrip: el => finishTrip(el.dataset.id),
    saveFinish: async el => {
      const t = await DB.get('trips', el.dataset.id); t.saldoVuelta = U.num(val('fSal')); t.saldoVueltaTs = Date.now(); t.hasta = val('fHas') || t.hasta; t.estado = 'cerrado'; t.presentacion = U.today();
      if (t.saldoVuelta == null && !ask('No anotaste el saldo al volver. ¿Terminar igual?')) return;
      await DB.put('trips', t); closeSheet(); toast('Viaje terminado ✓ Ya podés bajar la rendición'); render();
    },
    reopenTrip: async el => { const t = await DB.get('trips', el.dataset.id); t.estado = 'abierto'; await DB.put('trips', t); render(); },
    delTrip: async el => {
      if (!ask('¿Borrar el viaje con todos sus gastos? Las fotos ya subidas a Drive quedan allá.')) return;
      for (const e of await DB.byIndex('expenses', 'tripId', el.dataset.id)) { await DB.del('expenses', e.id); for (const p of await photosOf(e.id)) await DB.del('photos', p.id); }
      await DB.del('trips', el.dataset.id); S.tripId = null; render();
    },
    tripDays: el => tripDays(el.dataset.id),
    zipTrip: async el => { toast('Armando carpeta…'); const r = await tripZip(el.dataset.id); offerFile(r.blob, r.filename, null); },
    newService: el => serviceForm(null, { fecha: el.dataset.fecha || U.today(), tripId: el.dataset.trip || null }),
    editService: async el => { currentRefId = el.dataset.id; serviceForm(await DB.get('services', el.dataset.id)); },
    saveService: el => saveService(el.dataset.id),
    sigueSet: async el => {
      serviceForm.sigue = { id: el.dataset.id, src: el.dataset.src };
      const r = await raizDe(serviceForm.sigue) || {};
      for (const [fid, k] of [['sProb', 'problema'], ['sCod', 'codigoError']]) { const f = document.getElementById(fid); if (f && !f.value && r[k]) f.value = r[k]; }
      serviceForm.sigueHint && serviceForm.sigueHint();
    },
    sigueQuitar: () => { serviceForm.sigue = null; serviceForm.sigueHint && serviceForm.sigueHint(); },
    svcDay: el => { if (!val('sLoc')) return toast('Poné la localidad'); return saveService(el.dataset.id, { thenDay: true }); },
    avisoYaz: async el => { const v = await DB.get('services', el.dataset.id); if (v) avisoYazSheet(v); },
    avisoYazGo: async el => {
      const v = await DB.get('services', el.dataset.id); if (!v) return;
      const tel = String(S.cfg.yazTel || '').replace(/\D/g, '');
      window.open(`https://wa.me/${tel}?text=${encodeURIComponent(yazTexto(v))}`, '_blank', 'noopener');
      v.avisoYaz = U.today(); await DB.put('services', v); closeSheet(); toast('Listo ✓ Quedó anotado que le avisaste'); render();
    },
    delService: async el => {
      const v = await DB.get('services', el.dataset.id); const enBase = v && !v.sigueDe && (v.baseAt || v.baseSig); // una visita enganchada no tiene fila propia
      if (!ask(enBase ? '¿Borrar esta orden de service?\n\nYa estaba en BASE COMUN: su fila del HISTORIAL queda marcada como "Anulada" y deja de aparecer en Problemas.' : '¿Borrar esta orden de service?')) return;
      await DB.del('services', el.dataset.id); if (enBase) await anularEnBase(el.dataset.id, 'orden borrada'); for (const p of (await photosOf(el.dataset.id)).concat(await photosOf('rem:' + el.dataset.id))) if (!p.synced) await DB.del('photos', p.id); closeSheet(); render(); },
    addPhoto: async el => { const got = await pickPhotos(!!el.dataset.cam); (el.dataset.r ? pendingRemitos : pendingPhotos).push(...got); refreshThumbs(el.dataset.r); },
    delPend: el => { (el.dataset.r ? pendingRemitos : pendingPhotos).splice(Number(el.dataset.i), 1); refreshThumbs(el.dataset.r); },
    delPhoto: async el => { if (!ask('¿Quitar esta foto? (si ya se subió, en Drive queda)')) return; await DB.del('photos', el.dataset.id); refreshThumbs(el.dataset.r); },
    pickChip: el => { el.parentElement.querySelectorAll('.chip').forEach(c => c.classList.remove('on')); el.classList.add('on'); },
    pickTras: el => { el.parentElement.querySelectorAll('button').forEach(c => c.classList.toggle('on', c === el && !el.classList.contains('on'))); if (serviceForm.tras) serviceForm.tras(); },
    saveBase: async () => { S.cfg.baseComun = val('cBase'); await saveCfg(); toast('Guardado ✓'); refreshIndice(true).then(render); },
    baseNow: async () => { if (!navigator.onLine) return toast('Sin internet'); toast('Mandando a BASE COMUN…', 8000); await syncBase(); toast(S.base.err ? 'Error: ' + S.base.err : '✅ BASE COMUN al día', 5000); render(); },
    baseIndice: async () => { await refreshIndice(true); render(); },
    baseOld: async () => {
      const list = (await DB.all('services')).filter(v => !v.baseAt && !v.basePend && !v.baseOff && v.problema && v.tareas);
      if (!list.length) return toast('No hay services anteriores con síntoma y solución para mandar');
      if (!ask(`Se van a mandar ${list.length} service(s) anteriores a BASE COMUN. ¿Seguir?`)) return;
      for (const v of list) { v.basePend = true; v.baseSigPend = baseSig(v); await DB.put('services', v); }
      syncBase().then(render); toast('Mandando…'); render();
    },
    newProblema: () => problemaForm(null, ''),
    openProblema: async el => {
      const id = el.dataset.id, src = el.dataset.src;
      if (src === 'service') { currentRefId = id; return serviceForm(await DB.get('services', id)); }
      const p = src === 'problema' ? await DB.get('problemas', id) : S.hist.find(x => x.id === id);
      problemaForm(p, src);
    },
    saveProblema: el => saveProblema(el.dataset.id, el.dataset.src),
    anularHist: async el => {
      if (!ask('¿Anular esta fila de BASE COMUN?\n\nNo se borra: queda marcada como "Anulada" en el HISTORIAL y deja de aparecer en Problemas.')) return;
      await anularEnBase(el.dataset.id, 'anulada desde Problemas'); closeSheet(); render(); toast('Anulada ✓ (se manda a Drive cuando haya internet)', 3500);
    },
    delProblema: async el => {
      const p = await DB.get('problemas', el.dataset.id); const enBase = p && (p.baseAt || p.baseSig);
      if (!ask(enBase ? '¿Borrar este problema?\n\nYa estaba en BASE COMUN: su fila del HISTORIAL queda marcada como "Anulada".' : '¿Borrar este problema del celu?')) return;
      await DB.del('problemas', el.dataset.id); if (enBase) await anularEnBase(el.dataset.id, 'problema borrado'); closeSheet(); render(); },
    pFiltro: el => { S.pFiltro = el.dataset.v; render(); },
    histNow: async () => { if (!navigator.onLine) return toast('Sin internet'); toast('Actualizando…'); await refreshHist(true); render(); },
    remLeer: async () => {
      try { toast('Leyendo remitos…', 20000); const n = await leerRemitos(U.periodRange(S.period, S.cfg.cierre)); toast(n ? `${n} remito(s) leídos ✓ Revisalos antes de exportar.` : 'No había remitos para leer', 4000); }
      catch (e) { toast(e.message, 7000); }
      render();
    },
    remRevisar: () => revisarRemitos(),
    remSave: () => saveRemitos(),
    remAddItem: el => { el.previousElementSibling.insertAdjacentHTML('beforeend', remItemHTML({ ok: true, cant: 1 })); },
    importViajes: () => importViajes(),
    pickSeg: el => { el.parentElement.querySelectorAll('button').forEach(c => c.classList.remove('on')); el.classList.add('on'); },
    perPrev: () => { S.period = U.shiftPeriod(S.period, -1); render(); },
    perNext: () => { S.period = U.shiftPeriod(S.period, 1); render(); },
    genHoras: async () => { toast('Generando planilla…'); const r = await genHoras(); if (r) { const P = r.period; offerFile(xblob(r.buffer), r.filename, `${P.key} ${P.mesFin}/Cierre`); } },
    zipMes: async () => { toast('Armando carpeta del mes…', 5000); const r = await zipMes(); if (r) offerFile(r.blob, r.filename, `${r.P.key} ${r.P.mesFin}/Cierre`); },
    driveMes: async () => {
      if (!navigator.onLine) return toast('Sin internet: probá cuando tengas señal');
      toast('Subiendo cierre a Drive…', 8000);
      try {
        const P = U.periodRange(S.period, S.cfg.cierre); const folder = `${P.key} ${P.mesFin}/Cierre`;
        const h = await genHoras(); if (!h) return;
        await Drive.upload(S.cfg, folder, h.filename, xblob(h.buffer), true);
        const svcs = (await DB.all('services')).filter(v => v.fecha >= P.start && v.fecha <= P.end);
        const trs = await DB.all('trips');
        svcs.forEach(v => { v.tripName = (trs.find(t => t.id === v.tripId) || {}).motivo || ''; });
        const names = {}; for (const v of svcs) names[v.id] = (await photosOf(v.id)).map(p => p.driveName || '').filter(Boolean);
        await Drive.sync(S.cfg, describePhoto, backupData); // primero se suben las fotos (así los remitos se leen desde Drive)
        const rems = await remitosParaExportar(P);
        await Drive.upload(S.cfg, folder, U.safe(`Resumen services ${P.mesFin} ${P.year}`) + '.xlsx', xblob(await XL.buildServices({ services: svcs, title: `Resumen services ${P.mesFin} ${P.year}`, photoNames: names, remitos: remitoRows(rems) })), true);
        toast(`✅ Cierre guardado en Drive: Pharmapp/${folder}`, 5000);
      } catch (e) { toast('Error: ' + e.message, 5000); }
    },
    fileDownload: () => { downloadBlob(lastFile.blob, lastFile.filename); },
    fileShare: async () => { try { await navigator.share({ files: [new File([lastFile.blob], lastFile.filename, { type: lastFile.blob.type })], title: lastFile.filename }); } catch (e) { /* cancelado */ } },
    fileMail: async () => {
      const to = S.cfg.mailTo;
      if (!Drive.configured(S.cfg)) return toast('Para mandar mails primero conectá Google Drive (Más → Configurar Drive).', 5000);
      if (!navigator.onLine) return toast('No hay internet. Probá de nuevo cuando tengas señal.', 4000);
      if (!ask(`¿Mandar "${lastFile.filename}" a ${to}?`)) return;
      const nombre = lastFile.filename.replace(/\.[^.]+$/, '');
      try {
        toast('Enviando mail…', 20000);
        await Drive.sendMail(S.cfg, to, `${nombre}${S.cfg.empleado ? ' – ' + S.cfg.empleado : ''}`,
          `Hola, envío adjunto: ${lastFile.filename}\n\n${S.cfg.empleado || ''}\n(Enviado desde Pharmapp)`, lastFile.filename, lastFile.blob);
        toast('✅ Mail enviado a ' + to, 4000);
      } catch (e) { toast('No se pudo enviar: ' + e.message, 7000); }
    },
    fileDrive: async () => { try { toast('Subiendo…'); await Drive.upload(S.cfg, lastFile.driveFolder, lastFile.filename, lastFile.blob, true); toast('✅ Guardado en Drive: Pharmapp/' + lastFile.driveFolder, 4000); } catch (e) { toast('Error: ' + e.message, 5000); } },
    editClient: el => clientForm(el.dataset.id, el.dataset.loc),
    saveClient: async el => {
      const c = (el.dataset.id && await DB.get('clients', el.dataset.id)) || { id: DB.id() };
      Object.assign(c, { localidad: val('lLoc').toUpperCase(), km: U.num(val('lKm')) });
      if (!c.localidad) return toast('Poné la localidad');
      await DB.put('clients', c); closeSheet(); render();
    },
    delClient: async el => { if (ask('¿Borrar esta localidad?')) { await DB.del('clients', el.dataset.id); closeSheet(); render(); } },
    saveCfg: async () => {
      Object.assign(S.cfg, { empleado: val('cEmp'), sector: val('cSec'), sucursal: val('cSuc'), inicio: val('cIni') || '08:00', fin: val('cFin') || '16:00',
        cierre: Math.min(28, Math.max(1, Number(val('cCie')) || 25)), sucursalCorta: val('cSig'), prefijoExtra: $('#cPre').checked, mailTo: val('cMail').trim(), yazTel: val('cYaz') });
      await saveCfg(); toast('Ajustes guardados ✓'); render();
    },
    driveSetup,
    copyScript: async () => { try { await navigator.clipboard.writeText(Drive.scriptCode(S.cfg.driveToken, S.cfg.driveRoot)); toast('Código copiado ✓'); } catch (e) { toast('No se pudo copiar; usá "Enviarme el código"'); } },
    shareScript: async () => { const t = Drive.scriptCode(S.cfg.driveToken, S.cfg.driveRoot); if (navigator.share) { try { await navigator.share({ title: 'Código Pharmapp Drive', text: t }); } catch (e) { } } else downloadBlob(new Blob([t], { type: 'text/plain' }), 'pharmapp-drive.gs.txt'); },
    saveDrive: async () => {
      const url = val('dUrl');
      if (!/^https:\/\/script\.google\.com\/.*\/exec$/.test(url)) {
        return toast(/\/dev$/.test(url) ? 'Esa es la URL de prueba (/dev). Usá la de "Nueva implementación", que termina en /exec' : 'La URL tiene que empezar con https://script.google.com/ y terminar en /exec', 6000);
      }
      S.cfg.driveUrl = url; await saveCfg();
      try { await Drive.call(S.cfg, { action: 'ping' }); closeSheet(); toast('✅ Drive conectado'); syncSoon(100); render(); }
      catch (e) {
        const box = document.getElementById('dErr');
        const msg = /fetch|network|json/i.test(e.message)
          ? `<b>Google no dejó conectar.</b> Casi siempre es por la configuración de la implementación:<ol style="padding-left:20px;margin:6px 0">
             <li>En el script: <b>Implementar → Gestionar implementaciones → ✏️ editar</b>.</li>
             <li>"Ejecutar como": <b>Yo</b>. "Quién tiene acceso": <b>Cualquier usuario</b> (no "Cualquier usuario con cuenta de Google").</li>
             <li>En "Versión" elegí <b>Nueva versión</b> e Implementar.</li></ol>
             Para revisarlo, abrí la URL en el navegador: si ves <code>{"ok":true,"app":"pharmapp"}</code> está bien; si te pide iniciar sesión o permisos, falta el paso 2.
             <a class="btn" style="margin-top:8px" href="${E(url)}" target="_blank" rel="noopener">Abrir la URL para revisar</a>`
          : E(e.message);
        if (box) { box.innerHTML = msg; box.classList.remove('hidden'); } else toast('No se pudo conectar: ' + e.message, 6000);
      }
    },
    syncNow: () => { if (!navigator.onLine) return toast('Sin internet'); Drive.sync(S.cfg, describePhoto, backupData).then(render); },
    testDrive: async () => {
      try {
        const r = await Drive.call(S.cfg, { action: 'ping' }); const v = Number(r && r.v) || 0;
        toast(v >= SCRIPT_V ? `✅ Conexión OK · script v${v} (al día)` : `✅ Conexión OK, pero el script es v${v || '?'} y hay una v${SCRIPT_V}: actualizalo en Más → Configurar Drive`, 6000);
      } catch (e) { toast('Error: ' + e.message, 5000); }
    },
    waSave: () => guardarCompartido(),
    waManual: () => {
      const inp = document.createElement('input'); inp.type = 'file'; inp.multiple = true; inp.accept = 'audio/*,image/*,video/*,text/*,application/pdf,.opus,.ogg,.m4a';
      inp.onchange = () => abrirCompartido({ id: null, title: '', text: '', url: '', files: [], blobs: [...inp.files].map(f => ({ blob: f, name: f.name, type: f.type })) });
      inp.click();
    },
    waTexto: () => abrirCompartido({ id: null, title: '', text: '', url: '', files: [], blobs: [] }),
    waDiscard: async () => { if (!ask('¿Descartar lo compartido?')) return; if (S.waMeta && S.waMeta.id) await borrarCompartido(S.waMeta.id); S.waMeta = null; closeSheet(); toast('Descartado'); },
    exportJson: async () => downloadBlob(new Blob([JSON.stringify(await backupData(), null, 1)], { type: 'application/json' }), `pharmapp-datos-${U.today()}.json`),
    importJson: () => {
      const inp = $('#fileJson'); inp.value = '';
      inp.onchange = async () => {
        try {
          const data = JSON.parse(await inp.files[0].text());
          if (data.app !== 'pharmapp') throw new Error('No es una copia de Pharmapp');
          if (!ask('Se van a agregar/reemplazar los datos con los de la copia. ¿Seguir?')) return;
          for (const s of DB.stores) if (s !== 'photos' && Array.isArray(data[s])) for (const r of data[s]) await DB.put(s, r);
          S.cfg = Object.assign({}, DEF_CFG, (await DB.get('settings', 'cfg') || {}).value);
          toast('Datos restaurados ✓'); render();
        } catch (e) { toast('Error: ' + e.message, 5000); }
      };
      inp.click();
    }
  };

  document.addEventListener('click', ev => {
    const el = ev.target.closest('[data-act]');
    if (el) {
      ev.preventDefault();
      const f = actions[el.dataset.act];
      if (f) Promise.resolve(f(el)).catch(e => { console.error(e); toast('Error: ' + e.message, 5000); });
      return;
    }
    const tb = ev.target.closest('.tabs button');
    if (tb) { S.tab = tb.dataset.tab; S.tripId = null; currentRefId = null; render(); window.scrollTo(0, 0); }
  });
  $('#sheet').addEventListener('click', ev => { if (ev.target.id === 'sheet') closeSheet(); });
  $('#syncPill').addEventListener('click', () => { S.tab = 'mas'; S.tripId = null; render(); });
  // al cerrar el formulario se olvida a qué registro pertenecían las fotos
  const _close = actions.closeSheet; actions.closeSheet = () => { currentRefId = null; _close(); };

  window.addEventListener('beforeinstallprompt', e => { e.preventDefault(); S.installEvt = e; if (S.tab === 'dia') render(); });
  window.addEventListener('online', () => { paintPill(Drive.state()); syncSoon(500); });
  window.addEventListener('offline', () => paintPill(Drive.state()));
  document.addEventListener('visibilitychange', () => { if (!document.hidden) syncSoon(800); });

  async function init() {
    const c = await DB.get('settings', 'cfg');
    S.cfg = Object.assign({}, DEF_CFG, c ? c.value : {});
    if (!c) await saveCfg();
    if (!(await DB.all('clients')).length) for (const [localidad, km, clientes] of SEED_CLIENTS) await DB.put('clients', { id: DB.id(), localidad, km, clientes });
    Drive.onChange(paintPill);
    await loadIndice();
    await loadHist();
    try { const n = await corregirSeries(); if (n) setTimeout(() => toast(`Corregí ${n} N° de serie acortado(s) al completo`, 4000), 1500); } catch (e) { console.warn(e); }
    if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
    if ('serviceWorker' in navigator && location.protocol !== 'file:') {
      const hadCtrl = !!navigator.serviceWorker.controller;
      navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).then(r => r.update()).catch(() => {});
      // cuando se instala una versión nueva, recargamos una vez para usarla
      navigator.serviceWorker.addEventListener('controllerchange', () => { if (hadCtrl && !S.reloaded) { S.reloaded = true; location.reload(); } });
    }
    await render();
    try {
      const qs = new URLSearchParams(location.search).get('compartido');
      if (qs) history.replaceState(null, '', location.pathname);
      const ids = await compartidosPendientes();
      const id = qs && ids.includes(qs) ? qs : ids[0];
      if (id) setTimeout(() => abrirCompartido(id), 400); else if (qs) toast('No llegó nada para guardar (probá compartirlo de nuevo)', 4000);
    } catch (e) { console.warn(e); }
    syncSoon(2000);
    setTimeout(() => checkFeriados(false), 3000);
    window.addEventListener('online', () => checkFeriados(false));
    setInterval(() => syncSoon(0), 120000);
  }
  init();
})();
