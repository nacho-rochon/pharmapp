// Pharmapp – saldo corrido de la VISA de la empresa (separado de app.js en v26).
// Parte del último saldo conocido (saldo al salir o al volver de un viaje, o una corrección a mano)
// y le resta los gastos con la VISA que vinieron después, tengan viaje o no.
// Usa DB (db.js) y U (util.js). tripName lo pone app.js con Visa.init.
const Visa = (() => {
  let tripName = t => (t && (t.motivo || t.localidad)) || '';
  // Parte del último saldo conocido (saldo al salir o al volver de un viaje, o una corrección a mano)
  // y le resta los gastos con la VISA que vinieron después, tengan viaje o no.
  const FIN_DIA = 9e15;
  const despues = (e, a) => e.fecha > a.fecha || (e.fecha === a.fecha && (e.created || 0) > a.ts);
  const kx = e => e.fecha + String(e.created || 0).padStart(15, '0');
  // ¿el gasto e viene después del saldo anotado A (y por lo tanto se le resta)?
  const cuentaDesde = (A, e) => A.tipo === 'ida' && e.tripId === A.trip.id ? true : A.tipo === 'vuelta' && e.tripId === A.trip.id ? false : despues(e, A);
  // todos los saldos anotados (al salir, al volver, correcciones a mano), del más viejo al más nuevo
  async function visaAnclas() {
    const tr = (await DB.all('trips')).filter(t => !t.importado);
    const aj = ((await DB.get('settings', 'visaAjustes')) || {}).value || [];
    const anc = [];
    for (const t of tr) {
      if (t.saldoIda != null && t.saldoIda !== '' && t.desde) anc.push({ tipo: 'ida', trip: t, fecha: t.desde, ts: t.saldoIdaTs || 0, saldo: Number(t.saldoIda), txt: `saldo al salir a ${t.localidad || t.motivo || 'viaje'} (${U.ddmm(t.desde)})` });
      if (t.saldoVuelta != null && t.saldoVuelta !== '' && t.estado === 'cerrado') anc.push({ tipo: 'vuelta', trip: t, fecha: t.hasta || t.desde, ts: t.saldoVueltaTs || FIN_DIA, saldo: Number(t.saldoVuelta), txt: `saldo al volver de ${t.localidad || t.motivo || 'viaje'} (${U.ddmm(t.hasta || t.desde)})` });
    }
    for (const a of aj) anc.push({ tipo: 'ajuste', fecha: a.fecha, ts: a.ts, saldo: Number(a.saldo), txt: `saldo corregido a mano (${U.ddmm(a.fecha)})${a.nota ? ' · ' + a.nota : ''}` });
    return anc.sort((a, b) => a.fecha.localeCompare(b.fecha) || a.ts - b.ts);
  }
  const visaGastos = async () => (await DB.all('expenses')).filter(e => e.medio === 'visa' && Number(e.monto)).sort((a, b) => kx(a).localeCompare(kx(b)));
  const r2 = n => Math.round(n * 100) / 100;
  async function visaEstado() {
    const anc = await visaAnclas(); if (!anc.length) return null;
    const A = anc[anc.length - 1], deb = (await visaGastos()).filter(e => cuentaDesde(A, e));
    const gastado = deb.reduce((x, e) => x + Number(e.monto), 0);
    return { A, deb, gastado, saldo: r2(A.saldo - gastado) };
  }
  // saldo de la VISA justo antes del gasto x, sea cual sea su fecha:
  // parte del último saldo anotado antes de x y resta lo gastado en el medio;
  // si no hay ninguno antes, lo calcula hacia atrás desde el primer saldo anotado después (sumando lo gastado en el medio).
  async function visaSaldoAntes(x) {
    const anc = await visaAnclas(), ex = await visaGastos();
    const prev = anc.filter(A => cuentaDesde(A, x));
    if (prev.length) {
      const A = prev[prev.length - 1], deb = ex.filter(e => cuentaDesde(A, e) && kx(e) < kx(x));
      return { A, saldo: r2(A.saldo - deb.reduce((s, e) => s + Number(e.monto), 0)) };
    }
    const N = anc.find(A => !cuentaDesde(A, x)); if (!N) return null;
    const deb = ex.filter(e => !cuentaDesde(N, e) && kx(e) >= kx(x));
    return { A: N, atras: true, saldo: r2(N.saldo + deb.reduce((s, e) => s + Number(e.monto), 0)) };
  }
  // saldo justo antes de un grupo de gastos (para la rendición de gastos sin viaje con VISA)
  async function visaAntesDe(list) {
    const x = list.slice().sort((a, b) => kx(a).localeCompare(kx(b)))[0];
    const r = x && await visaSaldoAntes(x); return r ? r.saldo : null;
  }
  // gastos VISA de otros viajes o sin viaje hechos mientras este viaje estaba en curso
  async function visaAjenos(t) {
    if (t.saldoIda == null) return [];
    const ida = { fecha: t.desde, ts: t.saldoIdaTs || 0 }, fin = t.hasta || t.desde, vts = t.saldoVueltaTs || FIN_DIA;
    return (await DB.all('expenses')).filter(e => e.medio === 'visa' && e.tripId !== t.id && despues(e, ida) && (e.fecha < fin || (e.fecha === fin && (e.created || 0) < vts)));
  }
  // filas del detalle del saldo: desde el saldo de partida, cada compra con la VISA y el saldo después
  async function visaDetalle(partida, debitos, incluidos) {
    const tr = await DB.all('trips'), inc = new Set(incluidos.map(e => e.id));
    const ord = debitos.slice().sort((a, b) => (a.fecha + String(a.created || 0).padStart(15, '0')).localeCompare(b.fecha + String(b.created || 0).padStart(15, '0')));
    let saldo = partida.saldo; const rows = [];
    for (const e of ord) {
      const m = Number(e.monto) || 0, t = e.tripId ? tr.find(x => x.id === e.tripId) : null;
      rows.push({ fecha: e.fecha, concepto: (U.CONCEPTOS.find(x => x[0] === e.concepto) || [, 'Otros'])[1], nota: e.nota || '', viaje: t ? tripName(t) : '',
        antes: saldo, monto: m, despues: Math.round((saldo - m) * 100) / 100, enEsta: inc.has(e.id),
        estado: inc.has(e.id) ? 'En esta rendición' : e.rendido ? `Ya rendido ${U.ddmm(e.rendido)}` : 'Sin rendir' });
      saldo = Math.round((saldo - m) * 100) / 100;
    }
    return { desde: partida.txt, fechaPartida: partida.fecha, saldoPartida: partida.saldo, rows };
  }
  async function detalleLocal(list) {
    const L = list.slice().sort((a, b) => kx(a).localeCompare(kx(b))), r = L.length && await visaSaldoAntes(L[0]); if (!r) return null;
    const ini = kx(L[0]), fin = kx(L[L.length - 1]);
    const deb = (await visaGastos()).filter(e => kx(e) >= ini && kx(e) <= fin);
    return visaDetalle({ saldo: r.saldo, fecha: L[0].fecha, txt: r.atras ? `saldo antes del ${U.ddmm(L[0].fecha)}, calculado hacia atrás desde el ${r.A.txt}` : `saldo antes del ${U.ddmm(L[0].fecha)} (desde el ${r.A.txt})` }, deb, L);
  }
  async function detalleTrip(t, ex) {
    if (t.saldoIda == null) return null;
    const own = ex.filter(e => e.medio === 'visa' && Number(e.monto));
    return visaDetalle({ saldo: t.saldoIda, fecha: t.desde, txt: `saldo al salir a ${t.localidad || t.motivo || 'viaje'} (${U.ddmm(t.desde)})` }, own.concat(await visaAjenos(t)), own);
  }

  return { init: o => { if (o && o.tripName) tripName = o.tripName; }, kx, cuentaDesde, visaAnclas, visaGastos, r2, visaEstado, visaSaldoAntes, visaAntesDe, visaAjenos, visaDetalle, detalleLocal, detalleTrip };
})();
