// Pharmapp – rendición de gastos (separada de app.js en v29).
// "Rendir ahora": período, una planilla oficial por viaje y una para los gastos sin viaje, por medio de pago;
// historial de rendiciones con volver a armar y deshacer. app.js le pasa lo que usa con Rendicion(() => ({ ... })).
function Rendicion(d) {
  // formulario "Rendir ahora": período + gastos sin rendir, agrupados por viaje
  async function rendirForm(opt = {}) {
    const { DB, U, XL, S, JSZip, openSheet, closeSheet, toast, ask, render, offerFile, xblob, photosOf, describePhoto, concNom, E, rendiciones, saveRendiciones, rlAplicar, tripName, visaDetalle, visaAjenos, visaAntesDe, tripLocal, detalleLocal, suma, $ } = d();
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
    const { DB, U, XL, S, JSZip, openSheet, closeSheet, toast, ask, render, offerFile, xblob, photosOf, describePhoto, concNom, E, rendiciones, saveRendiciones, rlAplicar, tripName, visaDetalle, visaAjenos, visaAntesDe, tripLocal, detalleLocal, suma, $ } = d();
    if (t.saldoIda == null) return null;
    const own = todos.filter(e => e.medio === 'visa' && Number(e.monto));
    return visaDetalle({ saldo: t.saldoIda, fecha: t.desde, txt: `saldo al salir a ${t.localidad || t.motivo || 'viaje'} (${U.ddmm(t.desde)})` }, own.concat(await visaAjenos(t)), parte);
  }
  // arma una planilla por viaje (y una para los sin viaje) por medio de pago
  async function armarRendicion(list) {
    const { DB, U, XL, S, JSZip, openSheet, closeSheet, toast, ask, render, offerFile, xblob, photosOf, describePhoto, concNom, E, rendiciones, saveRendiciones, rlAplicar, tripName, visaDetalle, visaAjenos, visaAntesDe, tripLocal, detalleLocal, suma, $ } = d();
    const files = [], tr = await DB.all('trips');
    const grupos = {}; for (const e of list) (grupos[e.tripId || ''] = grupos[e.tripId || ''] || []).push(e);
    // VISA en orden de fechas (v33): los gastos sin viaje se parten en tramos alrededor de cada viaje
    // (antes del viaje / entre viajes / después), así cada planilla arranca con el saldo con que terminó la anterior.
    const esV = e => e.medio === 'visa';
    const vTrips = Object.keys(grupos).filter(Boolean).map(id => tr.find(x => x.id === id)).filter(t => t && grupos[t.id].some(esV))
      .sort((a, b) => (a.desde || '').localeCompare(b.desde || '') || (a.saldoIdaTs || 0) - (b.saldoIdaTs || 0));
    const desdeViaje = (e, t) => e.fecha > t.desde || (e.fecha === t.desde && (e.created || 0) >= (t.saldoIdaTs || 0));
    const tramos = vTrips.map(() => []).concat([[]]);
    for (const e of (grupos[''] || []).filter(esV)) { let i = 0; while (i < vTrips.length && desdeViaje(e, vTrips[i])) i++; tramos[i].push(e); }
    const orden = [];
    tramos.forEach((seg, i) => {
      if (seg.length) {
        const antes = vTrips[i - 1], prox = vTrips[i];
        const lug = t => (t.localidad || t.motivo || 'viaje').trim();
        const motivo = !vTrips.length ? null : antes && prox ? `Gastos sin viaje (entre viaje a ${lug(antes)} y viaje a ${lug(prox)})` : prox ? `Gastos sin viaje (antes del viaje a ${lug(prox)})` : `Gastos sin viaje (después del viaje a ${lug(antes)})`;
        orden.push({ tid: '', medio: 'visa', l: seg, motivo });
      }
      if (vTrips[i]) orden.push({ tid: vTrips[i].id, medio: 'visa', l: grupos[vTrips[i].id] });
    });
    for (const [tid, l] of Object.entries(grupos)) if (l.some(e => !esV(e))) orden.push({ tid, medio: 'personal', l });
    for (const { tid, medio, l, motivo } of orden) {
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
        const tl = tripLocal(m, sal); if (motivo) tl.motivo = motivo;
        const r = await XL.buildRendicion({ trip: tl, expenses: m.map(e => Object.assign({}, e, { medio })), medio, cfg: S.cfg, detalle: medio === 'visa' ? await detalleLocal(m) : null });
        files.push({ r, carpeta: 'Gastos sin viaje', ids: m.map(e => e.id), tid: '', medio, sinSaldo: medio === 'visa' && sal == null ? 'gastos sin viaje' : '' });
      }
    }
    // si hay varias planillas VISA, se numeran en el orden en que se leen
    const vf = files.filter(x => x.medio === 'visa');
    if (vf.length > 1) vf.forEach((x, i) => { x.r.filename = `${i + 1} - ` + x.r.filename; });
    return files;
  }
  async function rendirGo() {
    const { DB, U, XL, S, JSZip, openSheet, closeSheet, toast, ask, render, offerFile, xblob, photosOf, describePhoto, concNom, E, rendiciones, saveRendiciones, rlAplicar, tripName, visaDetalle, visaAjenos, visaAntesDe, tripLocal, detalleLocal, suma, $ } = d();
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
    const { DB, U, XL, S, JSZip, openSheet, closeSheet, toast, ask, render, offerFile, xblob, photosOf, describePhoto, concNom, E, rendiciones, saveRendiciones, rlAplicar, tripName, visaDetalle, visaAjenos, visaAntesDe, tripLocal, detalleLocal, suma, $ } = d();
    const r = (await rendiciones()).find(x => x.id === id); if (!r) return;
    const ex = []; for (const i of r.ids) { const e = await DB.get('expenses', i); if (e) ex.push(e); }
    openSheet(`Rendición N° ${r.n}`, `<div class="mute">Hecha el ${U.ddmmyy(r.fecha)} · gastos del ${U.ddmmyy(r.desde)} al ${U.ddmmyy(r.hasta)} · ${U.money(r.total)}</div>
      <div class="card" style="margin-top:8px"><ul class="list">${ex.map(e => `<li data-act="editExpense" data-id="${e.id}"><div class="grow"><div class="t">${E(concNom(e))}${e.nota ? ' · ' + E(e.nota) : ''}</div><div class="s">${U.ddmm(e.fecha)} · ${e.medio === 'visa' ? 'VISA' : 'Personal'}${e.rendicion === r.id ? '' : ' · ⚠️ ya no está en esta rendición'}</div></div><span class="amount">${U.money(e.monto)}</span></li>`).join('')}</ul></div>
      <div class="mute small">Planillas: ${r.archivos.map(E).join(' · ')}</div>
      <div class="btns"><button class="btn pri" data-act="rendRebajar" data-id="${r.id}">⬇️ Volver a armar las planillas</button>
      <button class="btn bad" data-act="rendDeshacer" data-id="${r.id}">↩️ Deshacer rendición (vuelven a "sin rendir")</button></div>`);
  }
  async function rendDeshacer(id) {
    const { DB, U, XL, S, JSZip, openSheet, closeSheet, toast, ask, render, offerFile, xblob, photosOf, describePhoto, concNom, E, rendiciones, saveRendiciones, rlAplicar, tripName, visaDetalle, visaAjenos, visaAntesDe, tripLocal, detalleLocal, suma, $ } = d();
    const rs = await rendiciones(), r = rs.find(x => x.id === id); if (!r) return;
    if (!ask(`¿Deshacer la rendición N° ${r.n}?\n\nLos ${r.ids.length} gastos vuelven a "sin rendir" y la podés hacer de nuevo.`)) return;
    for (const i of r.ids) { const e = await DB.get('expenses', i); if (e && e.rendicion === id) { delete e.rendido; delete e.rendicion; await DB.put('expenses', e); if (e.tripId) { const t = await DB.get('trips', e.tripId); if (t && t.rendido) { delete t.rendido[e.medio === 'visa' ? 'visa' : 'personal']; if (!Object.keys(t.rendido).length) delete t.rendido; await DB.put('trips', t); } } } }
    await saveRendiciones(rs.filter(x => x.id !== id));
    closeSheet(); toast(`Rendición N° ${r.n} deshecha`); render();
  }
  async function rendRebajar(id) {
    const { DB, U, XL, S, JSZip, openSheet, closeSheet, toast, ask, render, offerFile, xblob, photosOf, describePhoto, concNom, E, rendiciones, saveRendiciones, rlAplicar, tripName, visaDetalle, visaAjenos, visaAntesDe, tripLocal, detalleLocal, suma, $ } = d();
    const r = (await rendiciones()).find(x => x.id === id); if (!r) return;
    const list = []; for (const i of r.ids) { const e = await DB.get('expenses', i); if (e) list.push(e); }
    const files = await armarRendicion(list); if (!files.length) return toast('No hay gastos');
    let blob, filename;
    if (files.length === 1) { blob = xblob(files[0].r.buffer); filename = files[0].r.filename; }
    else { const zip = new JSZip(), z = zip.folder(`Rendicion ${r.n}`); for (const x of files) z.folder(x.carpeta).file(x.r.filename, x.r.buffer); blob = await zip.generateAsync({ type: 'blob' }); filename = `Rendicion ${r.n}.zip`; }
    offerFile(blob, filename);
  }

  return { rendirForm, detalleTripParte, armarRendicion, rendirGo, verRendicion, rendDeshacer, rendRebajar };
}
