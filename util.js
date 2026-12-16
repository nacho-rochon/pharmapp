// Utilidades compartidas: fechas, períodos, horas y formatos.
const U = (() => {
  const DIAS = ['dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb'];
  const DIAS_LARGO = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];
  const MESES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
  const pad = n => String(n).padStart(2, '0');
  const ymd = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const parse = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
  const today = () => ymd(new Date());
  const addDays = (s, n) => { const d = parse(s); d.setDate(d.getDate() + n); return ymd(d); };
  const dow = s => parse(s).getDay();
  const isWeekend = s => { const w = dow(s); return w === 0 || w === 6; };
  const ddmm = s => { const [, m, d] = s.split('-'); return `${d}/${m}`; };
  const ddmmyy = s => { const [y, m, d] = s.split('-'); return `${d}/${m}/${y.slice(2)}`; };
  const largo = s => { const d = parse(s); return `${DIAS_LARGO[d.getDay()]} ${d.getDate()} de ${MESES[d.getMonth()].toLowerCase()}`; };
  const excelDate = s => { const [y, m, d] = s.split('-').map(Number); return new Date(Date.UTC(y, m - 1, d)); };

  // Horas "08:30" <-> minutos
  const toMin = t => { if (!t) return null; const [h, m] = t.split(':').map(Number); return h * 60 + (m || 0); };
  const frac = t => { const m = toMin(t); return m == null ? null : m / 1440; }; // fracción de día para Excel
  const fmtHs = h => (Math.round(h * 100) / 100).toString().replace('.', ',');

  // Período de la planilla: del (cierre+1) del mes anterior al (cierre) del mes. Clave = 'AAAA-MM' del mes que cierra.
  function periodOf(s, cierre = 25) {
    const d = parse(s);
    if (d.getDate() > cierre) d.setMonth(d.getMonth() + 1, 1);
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}`;
  }
  function periodRange(key, cierre = 25) {
    const [y, m] = key.split('-').map(Number);
    const end = ymd(new Date(y, m - 1, cierre));
    const start = ymd(new Date(y, m - 2, cierre + 1));
    const days = [];
    for (let s = start; s <= end; s = addDays(s, 1)) days.push(s);
    const startMonth = parse(start).getMonth();
    return { key, start, end, days, year: y, mesFin: MESES[m - 1], mesInicio: MESES[startMonth] };
  }
  const shiftPeriod = (key, n) => { const [y, m] = key.split('-').map(Number); const d = new Date(y, m - 1 + n, 1); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}`; };

  // Tipos de día. css = color en la app; viaje: true = días en otra localidad (color lila)
  const TIPOS = {
    normal: { label: 'Jornada normal', css: '' },
    viaje: { label: 'Viaje de ida', corto: 'Viaje de ida', css: 'viaje', viaje: true },
    idavuelta: { label: 'Viaje de ida y vuelta', corto: 'Ida y vuelta', css: 'viaje', viaje: true },
    regreso: { label: 'Viaje de vuelta', corto: 'Viaje de vuelta', css: 'viaje', viaje: true },
    otra: { label: 'Jornada en otra localidad', corto: 'Otra localidad', css: 'viaje', viaje: true },
    extra: { label: 'Trabajo en día libre', css: 'extra' },
    vacaciones: { label: 'Vacaciones', css: 'libre', obs: 'VACACIONES' },
    feriado: { label: 'Feriado', css: 'libre', obs: 'FERIADO' },
    franco: { label: 'Franco / no laborable', css: 'libre', obs: 'FRANCO' },
    licencia: { label: 'Licencia / enfermedad', css: 'libre', obs: 'LICENCIA' },
    estudio: { label: 'Licencia por estudio', css: 'libre', obs: 'LICENCIA POR ESTUDIO' }
  };
  const SIN_TRABAJO = ['vacaciones', 'feriado', 'franco', 'licencia', 'estudio'];
  const VIAJA = ['viaje', 'idavuelta', 'regreso']; // días en los que se maneja: inicio = salida, fin = llegada

  // Horario efectivo del día
  function times(rec) {
    if (!rec || SIN_TRABAJO.includes(rec.tipo)) return { inicio: null, fin: null };
    if (VIAJA.includes(rec.tipo)) return { inicio: rec.salida || rec.inicio || null, fin: rec.llegada || rec.fin || null };
    return { inicio: rec.inicio || null, fin: rec.fin || null };
  }

  // Horas trabajadas y horas extra de un día
  function calcDay(rec, s, cfg) {
    const { inicio, fin } = times(rec);
    const a = toMin(inicio), b0 = toMin(fin);
    if (a == null || b0 == null) return { dur: 0, extra: 0 };
    const b = b0 <= a ? b0 + 1440 : b0; // vuelta pasada la medianoche
    const dur = (b - a) / 60;
    const base = (toMin(cfg.fin) - toMin(cfg.inicio)) / 60;
    const libre = isWeekend(s) || rec.tipo === 'extra' || rec.feriado;
    const extra = libre ? dur : Math.max(0, dur - base);
    return { dur: Math.round(dur * 100) / 100, extra: Math.round(extra * 100) / 100 };
  }

  const money = n => (n || 0).toLocaleString('es-AR', { style: 'currency', currency: 'ARS', minimumFractionDigits: 2 });
  // Montos: el punto es la coma decimal ("502880.43"). También acepta coma ("502880,43").
  // Con los dos signos, el último es el decimal ("1.234,56" o "1,234.56"); si un signo se repite, son miles ("1.234.567").
  const num = v => {
    if (v === '' || v == null) return null;
    if (typeof v === 'number') return isNaN(v) ? null : v;
    let s = String(v).replace(/[\s$]/g, '');
    if (!s) return null;
    const p = s.lastIndexOf('.'), c = s.lastIndexOf(',');
    if (p >= 0 && c >= 0) { const d = p > c ? '.' : ','; s = s.split(d === '.' ? ',' : '.').join(''); if (d === ',') s = s.replace(',', '.'); }
    else if (c >= 0) s = (s.match(/,/g).length > 1) ? s.replace(/,/g, '') : s.replace(',', '.');
    else if (p >= 0 && s.match(/\./g).length > 1) s = s.replace(/\./g, '');
    const n = Number(s); return isNaN(n) ? null : n;
  };
  const safe = s => String(s || '').replace(/[\\/:*?"<>|]+/g, '-').replace(/\s+/g, ' ').trim();
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  // Conceptos de la planilla de rendición (fila en el Excel)
  const CONCEPTOS = [
    ['desayuno', 'Desayuno', 10], ['almuerzo', 'Almuerzo', 11], ['merienda', 'Merienda', 12], ['cena', 'Cena', 13],
    ['hotel', 'Hotel', 14], ['combustible', 'Est. Servicio', 15], ['peajes', 'Peajes', 16], ['estacionamiento', 'Estacionam.', 17],
    ['colectivo', 'Pasajes de colectivo', 18], ['transporte', 'Transporte', 19], ['otros', 'Otros', 20]
  ];
  const TIPOS_SERVICE = ['Mantenimiento correctivo', 'Mantenimiento preventivo', 'Instalación', 'Revisión / diagnóstico', 'Capacitación', 'Otro'];
  // Medio de traslado
  const TRASLADO_SERVICE = ['Auto personal', 'Auto de la empresa', 'Asistencia virtual'];
  const TRASLADO_VIAJE = ['Auto de la empresa', 'Auto personal', 'Auto alquilado', 'Otro transporte'];
  // Estado del problema en una orden de service (registro técnico de BASE COMUN)
  const ESTADOS = ['Resuelto', 'Provisorio', 'Pendiente'];
  const estadoDe = v => v.estado || (v.solucion === 'NO' ? 'Pendiente' : 'Resuelto');

  // Lee el texto (OCR) de un remito de MG Pharmacorp. Se guía por las etiquetas, no por el logo ni por posiciones.
  // Devuelve { numero, fecha, codCliente, cliente, np, oc, items:[{codigo, cant, catalogo, desc, ok, duda}] }
  function parseRemito(txt) {
    const lines = String(txt || '').replace(/\r/g, '').split('\n').map(s => s.replace(/\s+/g, ' ').trim()).filter(Boolean);
    const imprenta = l => /\bal\s*\d{3,}|C\.?\s*A\.?\s*I\b|VTO|INIC|ACT\.|C\.?U\.?I\.?T|INGRESOS|BRUTOS|gast[oó]n|Tel\.?/i.test(l);
    const r = { numero: '', fecha: '', codCliente: '', cliente: '', np: '', oc: '', items: [] };
    for (const l of lines) { // N° de remito: 4 dígitos (punto de venta) + 8 dígitos
      if (imprenta(l)) continue;
      const m = l.match(/(?:^|[^\d])(\d{4})\s*[-–]?\s*(\d{8})(?!\d)/);
      if (m) { r.numero = m[1] + '-' + m[2]; break; }
    }
    for (const l of lines) { // fecha del remito (no la de inicio de actividades ni la del CAI)
      if (imprenta(l)) continue;
      const m = l.match(/(?:^|[^\d])(\d{1,2})\s*\/\s*(\d{1,2})\s*\/\s*(\d{4}|\d{2})(?!\d)/);
      if (m) { const y = m[3].length === 2 ? '20' + m[3] : m[3]; if (+m[2] >= 1 && +m[2] <= 12 && +m[1] >= 1 && +m[1] <= 31) { r.fecha = `${y}-${pad(+m[2])}-${pad(+m[1])}`; break; } }
    }
    const ci = lines.findIndex(l => /CLIENTE/i.test(l));
    if (ci >= 0) {
      let s = lines[ci].replace(/.*CLIENTE\s*:?\s*/i, '');
      if (!s && lines[ci + 1]) s = lines[ci + 1];
      const m = s.match(/^[^\w]*(\d{2,6})\s*[-–]\s*(.+)$/);
      if (m) { r.codCliente = m[1]; r.cliente = m[2].trim(); } else r.cliente = s.trim();
    }
    for (const l of lines) {
      let m = l.match(/N\.?\s*P\.?\b.*?(\d{4,})/i); if (m && !r.np) r.np = m[1];
      m = l.match(/O\s*\/\s*C\s*N?\s*[°º:.]?\s*(.+)$/i); if (m && !r.oc) r.oc = m[1].trim();
    }
    // renglones: desde el título de la tabla (CODIGO … DESCRIPCION) hasta el pie (BULTOS / VALOR DECLARADO / RECIBÍ)
    let a = lines.findIndex(l => /C[OÓ]DIGO/i.test(l) && /(CANT|DESCRIP)/i.test(l)); a = a < 0 ? 0 : a + 1;
    let b = lines.findIndex((l, i) => i >= a && /BULTOS|VALOR\s*DECLARADO|RECIB[IÍ]/i.test(l)); if (b < 0) b = lines.length;
    for (const l of lines.slice(a, b)) {
      const m = l.match(/^[^\w]*(\d{5})\s+(\S{1,4})\s+(.+)$/) || l.match(/^[^\w]*(\d{5})\s+(.+)$/);
      if (!m) continue;
      let cant = m.length === 4 ? m[2] : '1', rest = (m.length === 4 ? m[3] : m[2]);
      let duda = false;
      if (!/^\d+([.,]\d+)?$/.test(cant)) { rest = cant + ' ' + rest; cant = '1'; duda = true; }
      rest = rest.replace(/\s*D\s*e\s*p\.?\s*:?\s*\d*\s*$/i, '').replace(/[.\s|_—–-]+$/, '').trim();
      let catalogo = '';
      const t = rest.split(' ');
      if (t.length > 1 && /\d/.test(t[0]) && t[0].length <= 20 && /[A-Za-zÁÉÍÓÚÑ]{3,}/.test(t.slice(1).join(' '))) { catalogo = t.shift(); rest = t.join(' ').replace(/^[—–-]\s*/, ''); }
      r.items.push({ codigo: m[1], cant: Number(cant.replace(',', '.')) || 1, catalogo, desc: rest, ok: true, duda });
    }
    if (!r.items.length) { // a veces el OCR devuelve la tabla por columnas: primero los códigos, después las descripciones
      const zona = lines.slice(a, b);
      const cods = zona.filter(l => /^\d{5}(\s+\d{1,3})?$/.test(l));
      const descs = zona.filter(l => /[A-Za-zÁÉÍÓÚÑ]{4,}/.test(l) && !/^\d{5}\b/.test(l) && !/^D\s*e\s*p/i.test(l)).map(l => l.replace(/\s*D\s*e\s*p\.?\s*:?\s*\d*\s*$/i, ''));
      cods.forEach((c, i) => { const [codigo, cant] = c.split(' '); r.items.push({ codigo, cant: Number(cant) || 1, catalogo: '', desc: cods.length === descs.length ? descs[i] : '', ok: true, duda: true }); });
    }
    return r;
  }

  return { parseRemito, DIAS, DIAS_LARGO, MESES, pad, ymd, parse, today, addDays, dow, isWeekend, ddmm, ddmmyy, largo, excelDate, toMin, frac, fmtHs,
    periodOf, periodRange, shiftPeriod, TIPOS, SIN_TRABAJO, VIAJA, times, calcDay, money, num, safe, esc, CONCEPTOS, TIPOS_SERVICE,
    TRASLADO_SERVICE, TRASLADO_VIAJE, ESTADOS, estadoDe };
})();
if (typeof module !== 'undefined') module.exports = U;
