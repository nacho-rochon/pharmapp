// Generación de los Excel: planilla de horas (diseño propio) y rendición (sobre la planilla de la empresa).
const XL = (() => {
  let env = {
    ExcelJS: typeof ExcelJS !== 'undefined' ? ExcelJS : null,
    loadTemplate: async name => (await fetch(`templates/${name}.xlsx`)).arrayBuffer(),
    logo: async () => (await fetch('templates/logo.jpeg')).arrayBuffer()
  };
  const setup = o => Object.assign(env, o);
  const lib = () => env.ExcelJS || (typeof ExcelJS !== 'undefined' ? ExcelJS : null);

  // ---------- Planilla de horas ----------
  // Arma la fila de un día tal como va al Excel (también la usa la vista previa de la app).
  function resolveDay(s, rec, cfg, fillMissing, svcs, tripsById) {
    const weekend = U.isWeekend(s);
    let r = rec;
    let auto = false;
    if (!r && !weekend && fillMissing) { r = { tipo: 'normal', inicio: cfg.inicio, fin: cfg.fin }; auto = true; }
    const out = { date: s, tipo: r ? r.tipo : null, auto, missing: !r && !weekend, viaje: 'NO',
      salida: null, llegada: null, localidad: '', km: null, traslado: '', cliente: '', inicio: null, fin: null, obs: '', dur: 0, extra: 0, libre: false };
    if (!r) return out;
    const T = U.TIPOS[r.tipo] || U.TIPOS.normal;
    if (U.SIN_TRABAJO.includes(r.tipo)) { out.obs = r.obs ? `${T.obs}: ${r.obs}` : T.obs; return out; }
    const t = U.times(r);
    out.inicio = t.inicio; out.fin = t.fin;
    if (U.VIAJA.includes(r.tipo)) {
      out.viaje = 'SI'; out.salida = t.inicio; out.llegada = t.fin;
      out.localidad = r.localidad || ''; out.km = r.km ?? null; out.cliente = r.cliente || '';
    } else if (r.tipo === 'otra') {
      out.localidad = r.localidad || ''; out.cliente = r.cliente || '';
    } else if (r.cliente) out.cliente = r.cliente;
    if (T.viaje) { const tr = tripsById && r.tripId ? tripsById[r.tripId] : null; out.traslado = r.traslado || (tr && tr.traslado) || ''; }
    const c = U.calcDay(r, s, cfg);
    out.dur = c.dur; out.extra = c.extra;
    out.libre = weekend || r.tipo === 'extra' || !!r.feriado;
    let obs = (r.obs || '').trim();
    if (!obs && svcs && svcs.length) obs = svcs.map(v => [v.equipo, v.tareas].filter(Boolean).join(': ')).join(' / ');
    if (r.feriado && !/feriado/i.test(obs)) obs = `Feriado trabajado${r.feriadoNombre ? ' (' + r.feriadoNombre + ')' : ''}` + (obs ? '. ' + obs : '');
    if (r.tipo === 'idavuelta') obs = `Ida y vuelta en el día${r.kmBase ? ` (${r.kmBase} km × 2 = ${r.km} km)` : ''}` + (obs ? '. ' + obs : '');
    if (r.tipo === 'regreso' && !/regreso|vuelta/i.test(obs)) obs = 'Vuelta desde ' + (r.localidad || 'viaje') + (obs ? '. ' + obs : '');
    if (r.tipo === 'otra' && !obs) obs = 'Jornada en ' + (r.localidad || 'otra localidad');
    out.obs = obs;
    return out;
  }

  // Colores de la planilla
  const C = { azul: 'FF0B5CAB', azulClaro: 'FFE7F0FA', gris: 'FFF2F4F7', grisTxt: 'FF64707D', linea: 'FFD5DCE4', lila: 'FFF1E9FB',
    naranja: 'FFFFB45C', naranjaTxt: 'FF8A3D00', libre: 'FFFCE1EA', blanco: 'FFFFFFFF' };
  const fill = argb => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
  const thin = { style: 'thin', color: { argb: C.linea } };
  const border = { top: thin, left: thin, bottom: thin, right: thin };

  const COL = n => { let x = ''; while (n > 0) { const m = (n - 1) % 26; x = String.fromCharCode(65 + m) + x; n = Math.floor((n - 1) / 26); } return x; };

  async function buildHoras({ periodKey, days, services, clients, cfg, fillMissing, trips }) {
    const P = U.periodRange(periodKey, cfg.cierre);
    const wb = new (lib().Workbook)();
    wb.creator = 'Pharmapp';
    const sheetName = `${P.mesFin.toUpperCase()} ${P.year}`;
    const ws = wb.addWorksheet(sheetName, {
      pageSetup: { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.3, right: 0.3, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 } },
      headerFooter: { oddFooter: '&L&8Generado con Pharmapp&R&8Página &P de &N' },
      views: [{ showGridLines: false }]
    });
    const COLS = [
      ['Día', 6], ['Fecha', 10], ['Tipo de día', 17], ['Viaje', 7], ['Hs salida', 9], ['Hs llegada', 9], ['Localidad', 16], ['Km', 7], ['Traslado', 13],
      ['Cliente / lugar', 20], ['Inicio jornada', 9], ['Fin jornada', 9], ['Hs trabajadas', 10], ['Hs extra', 9], ['Observaciones', 48]
    ];
    // posición de cada columna (1 = A)
    const K = { dia: 1, fecha: 2, tipo: 3, viaje: 4, sal: 5, lle: 6, loc: 7, km: 8, tras: 9, cli: 10, ini: 11, fin: 12, hs: 13, ex: 14, obs: 15 };
    COLS.forEach(([, w], i) => { ws.getColumn(i + 1).width = w; });
    const N = COLS.length, last = COL(N);
    const base = (U.toMin(cfg.fin) - U.toMin(cfg.inicio)) / 60;

    // Encabezado
    ws.mergeCells(`A1:${COL(N - 2)}1`);
    const t = ws.getCell('A1');
    t.value = 'REGISTRO DE HORAS TRABAJADAS Y VIAJES REALIZADOS';
    t.font = { bold: true, size: 15, color: { argb: C.azul } };
    ws.getRow(1).height = 26;
    const info = [['Empleado/a', cfg.empleado || ''], ['Sector', cfg.sector || 'SERVICIO TECNICO'],
      ['Período', `del ${U.ddmmyy(P.start)} al ${U.ddmmyy(P.end)}  (${P.mesInicio} – ${P.mesFin} ${P.year})`], ['Sucursal', cfg.sucursal || '']];
    info.forEach(([k, v], i) => {
      const r = ws.getRow(2 + i);
      r.getCell(1).value = k; r.getCell(1).font = { bold: true, color: { argb: C.grisTxt } };
      ws.mergeCells(2 + i, 1, 2 + i, 2);
      r.getCell(3).value = v; r.getCell(3).font = { bold: true };
      ws.mergeCells(2 + i, 3, 2 + i, 9);
    });
    if (env.logo) {
      try {
        const id = wb.addImage({ buffer: await env.logo(), extension: 'jpeg' });
        ws.addImage(id, { tl: { col: N - 1 + 0.55, row: 0.1 }, ext: { width: 92, height: 94 } });
      } catch (e) { /* sin logo */ }
    }

    // Filas de días
    const svcBy = {};
    for (const v of services || []) (svcBy[v.fecha] = svcBy[v.fecha] || []).push(v);
    const tripsById = {}; for (const x of trips || []) tripsById[x.id] = x;
    const rows = P.days.map(s => resolveDay(s, days[s], cfg, fillMissing, svcBy[s], tripsById));
    const total = rows.reduce((a, r) => a + r.extra, 0);
    const durTot = rows.reduce((a, r) => a + r.dur, 0);
    const kmTot = rows.reduce((a, r) => a + (r.viaje === 'SI' && r.km ? r.km : 0), 0);
    const trab = rows.filter(r => r.inicio).length;
    const viajes = rows.filter(r => r.viaje === 'SI').length;

    const RS = 7, H = RS + 3, first = H + 1, lastR = H + rows.length, TR = lastR + 1;
    const rng = k => `${COL(k)}${first}:${COL(k)}${lastR}`;

    // Resumen (con fórmulas: si se corrige algo a mano, se actualiza solo)
    [['Días trabajados', { formula: `COUNT(${rng(K.ini)})`, result: trab }],
     ['Días de viaje', { formula: `COUNTIF(${rng(K.viaje)},"SI")`, result: viajes }],
     ['Km recorridos', { formula: `${COL(K.km)}${TR}`, result: kmTot }],
     ['Total hs extra', { formula: `${COL(K.ex)}${TR}`, result: total }]].forEach(([k, v], i) => {
      const c0 = 1 + i * 3;
      ws.mergeCells(RS, c0, RS, c0 + 1);
      const a = ws.getRow(RS).getCell(c0); a.value = k; a.font = { size: 9, color: { argb: C.grisTxt } }; a.alignment = { horizontal: 'center' };
      ws.mergeCells(RS + 1, c0, RS + 1, c0 + 1);
      const b = ws.getRow(RS + 1).getCell(c0); b.value = v; b.font = { bold: true, size: 14, color: { argb: i === 3 ? C.naranjaTxt : C.azul } };
      b.alignment = { horizontal: 'center' }; if (i === 3) b.numFmt = '0.##';
      for (let c = c0; c <= c0 + 1; c++) for (const rr of [RS, RS + 1]) { ws.getRow(rr).getCell(c).fill = fill(i === 3 ? C.naranja : C.azulClaro); }
    });

    const hr = ws.getRow(H);
    COLS.forEach(([name], i) => {
      const c = hr.getCell(i + 1);
      c.value = name; c.font = { bold: true, color: { argb: C.blanco }, size: 10 }; c.fill = fill(C.azul);
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; c.border = border;
    });
    hr.height = 30;
    ws.views = [{ state: 'frozen', ySplit: H, showGridLines: false }];
    ws.autoFilter = { from: { row: H, column: 1 }, to: { row: H, column: N } };

    const centro = [K.dia, K.fecha, K.viaje, K.sal, K.lle, K.km, K.ini, K.fin, K.hs, K.ex];
    const rowOf = {};
    rows.forEach((d, i) => {
      const s = d.date, R = first + i;
      rowOf[s] = R;
      const row = ws.getRow(R);
      const T = d.tipo ? U.TIPOS[d.tipo] : null;
      const tipoTxt = d.tipo ? (T.corto || T.label) + (d.auto ? ' (auto)' : '') : (U.isWeekend(s) ? 'Fin de semana' : '—');
      const v = {
        [K.dia]: U.DIAS[U.dow(s)], [K.fecha]: U.excelDate(s), [K.tipo]: tipoTxt, [K.viaje]: d.viaje === 'SI' ? 'SI' : 'NO',
        [K.sal]: U.frac(d.salida), [K.lle]: U.frac(d.llegada), [K.loc]: d.localidad || null, [K.km]: d.km ?? null, [K.tras]: d.traslado || null,
        [K.cli]: d.cliente || null, [K.ini]: U.frac(d.inicio), [K.fin]: U.frac(d.fin), [K.obs]: d.obs || null
      };
      // Hs trabajadas y extra como fórmulas a partir de inicio/fin (MOD por si se pasa la medianoche)
      const I = `${COL(K.ini)}${R}`, F = `${COL(K.fin)}${R}`, Hs = `${COL(K.hs)}${R}`;
      v[K.hs] = { formula: `IF(OR(${I}="",${F}=""),"",ROUND(MOD(${F}-${I},1)*24,2))`, result: d.inicio ? d.dur : '' };
      v[K.ex] = d.libre
        ? { formula: `IF(${Hs}="","",${Hs})`, result: d.inicio ? d.extra : '' }         // fin de semana / feriado / día libre: todo es extra
        : { formula: `IF(${Hs}="","",MAX(0,ROUND(${Hs}-${base},2)))`, result: d.inicio ? d.extra : '' };
      for (const [k, x] of Object.entries(v)) row.getCell(Number(k)).value = x;
      let bg = null;
      if (T && T.viaje) bg = C.lila;
      else if (d.extra > 0) bg = C.naranja;
      else if ((d.tipo && U.SIN_TRABAJO.includes(d.tipo)) || (!d.tipo && U.isWeekend(s))) bg = C.libre;
      for (let k = 1; k <= N; k++) {
        const c = row.getCell(k);
        c.border = border; c.font = { size: 10 };
        c.alignment = { vertical: 'middle', horizontal: centro.includes(k) ? 'center' : 'left', wrapText: k === N || k === K.cli };
        if (bg) c.fill = fill(bg);
      }
      row.getCell(K.fecha).numFmt = 'dd/mm/yy';
      for (const k of [K.sal, K.lle, K.ini, K.fin]) row.getCell(k).numFmt = 'h:mm';
      row.getCell(K.hs).numFmt = '0.##'; row.getCell(K.ex).numFmt = '0.##;-0.##;';
      if (d.extra > 0) row.getCell(K.ex).font = { bold: true, size: 10, color: { argb: C.naranjaTxt } };
      if (U.dow(s) === 0) row.getCell(K.dia).font = { bold: true, size: 10, color: { argb: 'FFC0392B' } };
      if (d.missing && !d.auto) row.getCell(K.tipo).font = { italic: true, size: 10, color: { argb: 'FFC0392B' } };
    });
    // Totales
    const tot = ws.getRow(TR);
    tot.getCell(1).value = 'TOTALES'; ws.mergeCells(TR, 1, TR, K.km - 1);
    tot.getCell(K.km).value = { formula: `SUM(${rng(K.km)})`, result: kmTot };
    tot.getCell(K.hs).value = { formula: `SUM(${rng(K.hs)})`, result: Math.round(durTot * 100) / 100 };
    tot.getCell(K.ex).value = { formula: `SUM(${rng(K.ex)})`, result: total };
    tot.getCell(K.obs).value = { formula: `"Total: "&ROUND(${COL(K.ex)}${TR},2)&" hs extra"`, result: `Total: ${U.fmtHs(total)} hs extra` };
    for (let k = 1; k <= N; k++) {
      const c = tot.getCell(k);
      c.font = { bold: true, color: { argb: C.blanco } }; c.fill = fill(C.azul); c.border = border;
      c.alignment = { horizontal: k === 1 || k === N ? 'left' : 'center', vertical: 'middle' };
      if ([K.hs, K.ex].includes(k)) c.numFmt = '0.##';
    }
    tot.height = 22;
    // Referencias de colores
    const ref = ws.getRow(TR + 2);
    [['Viaje / otra localidad', C.lila], ['Horas extra', C.naranja], ['Fin de semana / feriado / licencia', C.libre]].forEach(([k, col], i) => {
      const c = ref.getCell(1 + i * 4); c.fill = fill(col); c.border = border;
      const l = ref.getCell(2 + i * 4); l.value = k; l.font = { size: 9, color: { argb: C.grisTxt } };
    });
    ws.pageSetup.printArea = `A1:${last}${TR + 2}`;
    ws.pageSetup.printTitlesRow = `${H}:${H}`;

    // Hoja 2: detalle de horas extra (para rendirlas). Toma inicio, fin y hs extra de la hoja principal.
    const he = wb.addWorksheet('HORAS EXTRA', { views: [{ showGridLines: false }] });
    he.columns = [{ width: 6 }, { width: 11 }, { width: 18 }, { width: 9 }, { width: 9 }, { width: 10 }, { width: 70 }];
    he.getCell('A1').value = `Horas extra – ${P.mesFin} ${P.year} – ${cfg.empleado || ''}`; he.getCell('A1').font = { bold: true, size: 13, color: { argb: C.azul } };
    const hh = he.getRow(3);
    ['Día', 'Fecha', 'Tipo', 'Inicio', 'Fin', 'Hs extra', 'Motivo / tareas'].forEach((n, i) => {
      const c = hh.getCell(i + 1); c.value = n; c.font = { bold: true, color: { argb: C.blanco } }; c.fill = fill(C.azul); c.border = border; c.alignment = { horizontal: 'center' };
    });
    const sh = `'${sheetName}'!`;
    const ex = rows.filter(r => r.extra > 0);
    ex.forEach((d, i) => {
      const r = he.getRow(4 + i), R = rowOf[d.date];
      const T = U.TIPOS[d.tipo];
      [U.DIAS[U.dow(d.date)], U.excelDate(d.date), T ? (T.corto || T.label) : '',
        { formula: `${sh}${COL(K.ini)}${R}`, result: U.frac(d.inicio) }, { formula: `${sh}${COL(K.fin)}${R}`, result: U.frac(d.fin) },
        { formula: `${sh}${COL(K.ex)}${R}`, result: d.extra }, d.obs || ''].forEach((v, k) => { r.getCell(k + 1).value = v; });
      r.getCell(2).numFmt = 'dd/mm/yy'; r.getCell(4).numFmt = r.getCell(5).numFmt = 'h:mm'; r.getCell(6).numFmt = '0.##';
      for (let k = 1; k <= 7; k++) { const c = r.getCell(k); c.border = border; c.alignment = { vertical: 'top', wrapText: k === 7, horizontal: k === 7 || k === 3 ? 'left' : 'center' }; }
    });
    const ht = he.getRow(4 + ex.length);
    ht.getCell(5).value = 'TOTAL'; ht.getCell(6).value = { formula: ex.length ? `SUM(F4:F${3 + ex.length})` : '0', result: total }; ht.getCell(6).numFmt = '0.##';
    for (let k = 1; k <= 7; k++) { ht.getCell(k).fill = fill(C.naranja); ht.getCell(k).font = { bold: true }; ht.getCell(k).border = border; }
    he.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

    // Hoja 3: localidades
    const loc = wb.addWorksheet('LOCALIDADES');
    loc.columns = [{ header: 'LOCALIDAD', width: 18 }, { header: 'KM', width: 8 }, { header: 'CLIENTE/LUGAR', width: 40 }];
    loc.getRow(1).eachCell(c => { c.font = { bold: true, color: { argb: C.blanco } }; c.fill = fill(C.azul); });
    (clients || []).forEach(c => loc.addRow([c.localidad, c.km ?? null, c.clientes]));

    const parts = (cfg.empleado || '').trim().split(/\s+/);
    const nombre = parts.length > 1 ? [...parts.slice(1), parts[0]].join(' ') : (cfg.empleado || '');
    const filename = U.safe(`${P.mesFin.toUpperCase()} ${nombre.toUpperCase()} Planilla Serv. Tecnico ${cfg.sucursalCorta || 'BB'}`) + '.xlsx';
    return { buffer: await wb.xlsx.writeBuffer(), filename, total, rows, period: P };
  }

  // ---------- Rendición de gastos de un viaje ----------
  const MON = '_($* #,##0.00_);_($* (#,##0.00);_($* -??_);_(@_)';
  async function buildRendicion({ trip, expenses, medio, cfg, detalle }) {
    const list = expenses.filter(e => e.medio === medio);
    const wb = new (lib().Workbook)();
    await wb.xlsx.load(await env.loadTemplate('rendicion'));
    const ws = wb.worksheets[0];
    const esVisa = medio === 'visa';
    ws.getCell('D2').value = (trip.motivo || '').toUpperCase() + (esVisa ? '' : ' – GASTOS PERSONALES (REINTEGRO)');
    ws.getCell('K2').value = U.excelDate(trip.presentacion || U.today());
    ws.getCell('C3').value = cfg.sucursal || 'Bahia Blanca';
    ws.getCell('C4').value = (trip.localidad || '').toUpperCase();
    ws.getCell('F4').value = U.excelDate(trip.desde);
    ws.getCell('G4').value = U.excelDate(trip.hasta || trip.desde);
    if (trip.traslado) { ws.getCell('B5').value = 'Medio de traslado:'; ws.getCell('C5').value = trip.traslado; ws.getCell('C5').font = { bold: true }; }

    let extraCols = false;
    if (trip.sinViaje) {
      // Gastos sin viaje: una fila por gasto (detalle | fecha | importe) en lugar de los conceptos fijos
      const L = list.slice().sort((a, b) => (a.fecha || '').localeCompare(b.fecha || '') || (a.created || 0) - (b.created || 0));
      const nomDe = e => (e.nota || '').trim() || (U.CONCEPTOS.find(c => c[0] === e.concepto) || [, 'Otros'])[1];
      const MAXF = 12; // filas 10 a 21 de la planilla oficial
      const filas = L.length > MAXF ? L.slice(0, MAXF - 1) : L;
      const resto = L.length > MAXF ? L.slice(MAXF - 1) : [];
      ws.getCell('B9').value = 'Detalle'; ws.getCell('C9').value = 'Fecha'; ws.getCell('D9').value = 'Importe';
      for (let c = 5; c <= 10; c++) ws.getRow(9).getCell(c).value = null;
      for (let r = 10; r <= 21; r++) for (let c = 2; c <= 10; c++) ws.getRow(r).getCell(c).value = null;
      // la regla de la planilla que pinta de rojo "Est. Servicio" (fila 15) mayor a 300 no aplica acá
      ws.conditionalFormattings = (ws.conditionalFormattings || []).filter(cf => !/15/.test(cf.ref || ''));
      const fmt = (cell, numFmt, extra) => { cell.style = Object.assign(JSON.parse(JSON.stringify(cell.style || {})), { numFmt }, extra || {}); };
      filas.forEach((e, i) => {
        const r = ws.getRow(10 + i);
        r.getCell(2).value = nomDe(e);
        r.getCell(3).value = U.excelDate(e.fecha); fmt(r.getCell(3), 'dd/mm/yy', { alignment: { horizontal: 'center' } });
        r.getCell(4).value = Math.round((Number(e.monto) || 0) * 100) / 100; fmt(r.getCell(4), MON);
      });
      if (resto.length) {
        const r = ws.getRow(21);
        r.getCell(2).value = `Resto: ${resto.length} gastos (ver hoja "Detalle de gastos")`;
        r.getCell(4).value = Math.round(resto.reduce((a, e) => a + (Number(e.monto) || 0), 0) * 100) / 100; fmt(r.getCell(4), MON);
        const dg = wb.addWorksheet('Detalle de gastos');
        dg.columns = [{ width: 50 }, { width: 12 }, { width: 16 }];
        const h = dg.getRow(1); ['Detalle', 'Fecha', 'Importe'].forEach((t, i) => { const c = h.getCell(i + 1); c.value = t; c.font = { bold: true }; });
        L.forEach((e, i) => {
          const r2 = dg.getRow(2 + i);
          r2.getCell(1).value = nomDe(e);
          r2.getCell(2).value = U.excelDate(e.fecha); r2.getCell(2).numFmt = 'dd/mm/yy';
          r2.getCell(3).value = Math.round((Number(e.monto) || 0) * 100) / 100; r2.getCell(3).numFmt = MON;
        });
        const rt = dg.getRow(2 + L.length); rt.getCell(1).value = 'Total'; rt.getCell(1).font = { bold: true };
        rt.getCell(3).value = { formula: `SUM(C2:C${1 + L.length})` }; rt.getCell(3).numFmt = MON; rt.getCell(3).font = { bold: true };
      }
      for (let c = 3; c <= 10; c++) ws.getRow(22).getCell(c).value = null;
      ws.getCell('D22').value = { formula: 'SUM(D10:D21)' }; fmt(ws.getCell('D22'), MON);
    } else {
    let fechas = [...new Set(list.map(e => e.fecha))].sort();
    if (!fechas.length) fechas = [trip.desde];
    extraCols = fechas.length > 8;
    if (extraCols) fechas = fechas.slice(0, 7).concat(['resto']);
    const colOf = {};
    fechas.forEach((f, i) => {
      const c = 3 + i; colOf[f] = c;
      const cell = ws.getRow(9).getCell(c);
      cell.value = f === 'resto' ? 'Otros días' : U.excelDate(f);
    });
    const sums = {};
    for (const e of list) {
      const conc = U.CONCEPTOS.find(c => c[0] === e.concepto) || U.CONCEPTOS[10];
      const c = colOf[e.fecha] || colOf.resto;
      const k = conc[2] + ':' + c;
      sums[k] = (sums[k] || 0) + (Number(e.monto) || 0);
    }
    if (Object.keys(sums).some(k => k.startsWith('20:'))) ws.getCell('B20').value = 'Otros';
    for (const [k, v] of Object.entries(sums)) {
      const [r, c] = k.split(':').map(Number);
      const cell = ws.getRow(r).getCell(c);
      cell.value = Math.round(v * 100) / 100; cell.numFmt = MON;
    }
    const L = n => String.fromCharCode(64 + n);
    const f22 = ws.getCell('F22').style;
    for (let c = 3; c <= 10; c++) {
      const cell = ws.getRow(22).getCell(c);
      if (c > 6) cell.style = JSON.parse(JSON.stringify(f22));
      cell.value = { formula: `SUM(${L(c)}10:${L(c)}21)` };
      cell.numFmt = MON;
    }
    }
    const total = list.reduce((a, e) => a + (Number(e.monto) || 0), 0);
    ws.getCell('E32').value = { formula: 'SUM(C22:J22)', result: total };
    if (esVisa) {
      ws.getCell('E31').value = trip.saldoIda ?? null;
      ws.getCell('E33').value = { formula: 'E31-E32', result: (trip.saldoIda || 0) - total };
    } else {
      ws.getCell('B31').value = 'Total a reintegrar:';
      ws.getCell('E31').value = { formula: 'SUM(C22:J22)', result: total }; ws.getCell('E31').numFmt = MON;
      ws.getCell('E33').value = null; ws.getCell('B33').value = null; ws.getCell('B32').value = null; ws.getCell('E32').value = null;
    }
    const apellido = (cfg.empleado || '').trim().split(/\s+/)[0] || '';
    const dias = [...new Set([trip.desde, trip.hasta].filter(Boolean))].map(s => U.parse(s).getDate());
    const mes = U.parse(trip.hasta || trip.desde).getMonth() + 1;
    const filename = U.safe(`${dias.join(' y ')}-${mes} ${apellido} - ${esVisa ? 'VISA MG PHARMA' : 'GASTO PERSONAL'} gastos ${trip.motivo || ''} ${(trip.localidad || '').toUpperCase()} PLANILLA DE RENDICION DE GASTOS`) + '.xlsx';
    if (detalle && detalle.rows && detalle.rows.length) hojaDetalle(wb, detalle);
    return { buffer: await wb.xlsx.writeBuffer(), filename, total, extraCols };
  }
  // hoja aparte con el saldo de la VISA compra por compra (la planilla oficial no se toca)
  function hojaDetalle(wb, d) {
    const ws = wb.addWorksheet('Detalle saldo VISA');
    ws.pageSetup = { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 } };
    ws.columns = [{ width: 11 }, { width: 18 }, { width: 30 }, { width: 22 }, { width: 15 }, { width: 14 }, { width: 15 }, { width: 22 }];
    ws.getCell('A1').value = 'Detalle del saldo de la VISA de la empresa, compra por compra'; ws.getCell('A1').font = { bold: true, size: 13 };
    ws.getCell('A2').value = `Saldo de partida: ${d.desde}`; ws.getCell('A2').font = { italic: true };
    const head = ['Fecha', 'Concepto', 'Detalle', 'Viaje', 'Saldo antes', 'Gasto', 'Saldo después', 'Rendición'];
    const hr = ws.getRow(4); head.forEach((h, i) => { const c = hr.getCell(i + 1); c.value = h; c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0B5CAB' } }; c.alignment = { horizontal: 'center' }; });
    const r0 = ws.getRow(5); r0.getCell(1).value = d.fechaPartida ? U.parse(d.fechaPartida) : null; r0.getCell(1).numFmt = 'dd/mm/yy';
    r0.getCell(2).value = 'Saldo de partida'; r0.getCell(7).value = d.saldoPartida; r0.getCell(7).numFmt = MON; r0.font = { italic: true };
    let n = 6;
    for (const x of d.rows) {
      const r = ws.getRow(n);
      r.getCell(1).value = U.parse(x.fecha); r.getCell(1).numFmt = 'dd/mm/yy';
      r.getCell(2).value = x.concepto; r.getCell(3).value = x.nota || ''; r.getCell(4).value = x.viaje || 'Sin viaje';
      r.getCell(5).value = { formula: `G${n - 1}`, result: x.antes }; r.getCell(6).value = x.monto;
      r.getCell(7).value = { formula: `E${n}-F${n}`, result: x.despues };
      [5, 6, 7].forEach(i => { r.getCell(i).numFmt = MON; });
      r.getCell(8).value = x.estado;
      if (x.enEsta) for (let i = 1; i <= 8; i++) r.getCell(i).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE3F2FD' } };
      else if (/ya rendido/i.test(x.estado)) r.getCell(8).font = { color: { argb: 'FFB00020' } };
      n++;
    }
    const f = ws.getRow(n + 1);
    f.getCell(5).value = 'Saldo final'; f.getCell(5).font = { bold: true };
    f.getCell(7).value = { formula: `G${n - 1}`, result: d.rows[d.rows.length - 1].despues }; f.getCell(7).numFmt = MON; f.getCell(7).font = { bold: true };
    ws.getCell(`A${n + 3}`).value = 'En celeste: los gastos de esta rendición. "Ya rendido" = salió en una rendición anterior (no volver a rendirlo).';
    ws.getCell(`A${n + 3}`).font = { italic: true, size: 9 };
  }

  // ---------- Resumen de órdenes de service ----------
  async function buildServices({ services, title, photoNames, remitos }) {
    const wb = new (lib().Workbook)();
    const ws = wb.addWorksheet('Services');
    ws.addRow([title]).font = { bold: true, size: 14 };
    ws.addRow([]);
    const cols = [
      ['Fecha', 10, v => U.excelDate(v.fecha)], ['Cliente', 22, v => v.cliente], ['Localidad', 16, v => v.localidad], ['Equipo', 16, v => v.equipo],
      ['Marca / proveedor', 14, v => v.marca], ['Modelo', 14, v => v.modelo], ['Nº de Serie', 14, v => v.serie], ['Tipo de Servicio', 20, v => v.tipo],
      ['Código de error', 14, v => v.codigoError], ['Descripción del Problema (síntoma)', 36, v => v.problema], ['Causa encontrada', 30, v => v.causa],
      ['Tareas Realizadas (solución)', 44, v => v.tareas], ['Observaciones', 30, v => v.observaciones], ['Solución', 9, v => U.estadoDe(v) === 'Resuelto' ? 'SI' : 'NO'],
      ['Estado', 11, v => U.estadoDe(v)], ['Piezas Reemplazadas', 26, v => v.piezas], ['Etiquetas', 16, v => v.etiquetas],
      ['Tiempo Trabajo', 12, v => v.tiempoTrabajo], ['Medio de traslado', 16, v => v.traslado], ['Tiempo Viaje', 12, v => v.traslado === 'Asistencia virtual' ? '' : v.tiempoViaje],
      ['Viaje', 22, v => v.tripName || ''], ['Fotos', 40, v => (photoNames[v.id] || []).join(', ')]
    ];
    const h = ws.addRow(cols.map(c => c[0]));
    h.eachCell(c => { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0B5CAB' } }; c.alignment = { vertical: 'middle', wrapText: true }; });
    for (const v of services) {
      const row = ws.addRow(cols.map(c => { const x = c[2](v); return x === undefined || x === '' ? null : x; }));
      row.getCell(1).numFmt = 'dd/mm/yy';
      row.eachCell(c => { c.alignment = { vertical: 'top', wrapText: true }; });
    }
    cols.forEach((c, i) => { ws.getColumn(i + 1).width = c[1]; });
    ws.views = [{ state: 'frozen', ySplit: 3 }];
    if (remitos && remitos.length) {
      const wr = wb.addWorksheet('Remitos');
      wr.addRow(['Remitos – ' + title]).font = { bold: true, size: 14 };
      wr.addRow(['Leídos de las fotos de los remitos. Revisar los que digan "Sin revisar".']).font = { italic: true, color: { argb: 'FF666666' } };
      const rc = [['Fecha remito', 11, r => r.fecha ? U.excelDate(r.fecha) : null], ['N° remito', 15, r => r.numero], ['Cliente (remito)', 34, r => r.cliente],
        ['Código', 9, r => r.codigo], ['Cant.', 6, r => r.cant], ['Catálogo', 16, r => r.catalogo], ['Descripción', 46, r => r.desc],
        ['N.P.', 9, r => r.np], ['Service', 34, r => r.sv], ['Estado', 12, r => r.estado], ['Foto', 36, r => r.foto]];
      const hr = wr.addRow(rc.map(c => c[0]));
      hr.eachCell(c => { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0B5CAB' } }; c.alignment = { vertical: 'middle', wrapText: true }; });
      for (const r of remitos) {
        const row = wr.addRow(rc.map(c => { const x = c[2](r); return x === undefined || x === '' ? null : x; }));
        row.getCell(1).numFmt = 'dd/mm/yy';
        row.eachCell(c => { c.alignment = { vertical: 'top', wrapText: true }; });
        if (r.estado !== 'Revisado') row.getCell(10).font = { color: { argb: 'FFC2410C' }, bold: true };
      }
      rc.forEach((c, i) => { wr.getColumn(i + 1).width = c[1]; });
      wr.views = [{ state: 'frozen', ySplit: 3 }];
    }
    return wb.xlsx.writeBuffer();
  }

  return { setup, resolveDay, buildHoras, buildRendicion, buildServices };
})();
if (typeof module !== 'undefined') module.exports = XL;
