// Pharmapp – datos de clientes, equipos y modelos (separado de app.js en v26; series parecidas en v27).
// Reglas únicas para saber si dos nombres son el mismo cliente o el mismo equipo, y el nombre oficial del modelo.
// app.js le pasa con Datos.init cómo leer el INDICE DE EQUIPOS y la lista de "Equipos en clientes".
const Datos = (() => {
  let idx = () => [], eqs = () => [];
  const norm = x => String(x || '').trim().toLowerCase();
  // busca en el INDICE DE EQUIPOS por modelo o alias → nombres oficiales
  function oficial(marca, modelo) {
    const m = norm(modelo); if (!m) return null;
    const nm = x => norm(x).replace(/[\s\-_.]/g, ''), mm = nm(modelo);
    const cand = idx().filter(e => nm(e.modelo) === mm || String(e.alias || '').split(',').map(nm).includes(mm));
    return cand.find(e => !marca || norm(e.proveedor) === norm(marca)) || (cand.length === 1 ? cand[0] : null);
  }
  const simp = x => norm(x).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9]+/g, ' ').trim();
  const STOP = new Set(['hosp', 'hospital', 'de', 'del', 'la', 'el', 'los', 'las', 'dr', 'dra', 'munic', 'municipal', 'municipalidad', 'lab', 'laboratorio', 'laboratorios',
    'srl', 'sa', 'sociedad', 'soc', 'hecho', 'interz', 'interzonal', 'gral', 'general', 'agudos', 'servicios', 'fundacion', 'asoc', 'instituto', 'clinica', 'sanatorio', 'centro']);
  const toks = x => simp(x).split(' ').filter(t => t.length >= 3 && !STOP.has(t));
  function mismoCliente(a, b) {
    const A = toks(a), B = toks(b), sa = simp(a), sb = simp(b);
    if (!sa || !sb) return false;
    if (sa === sb) return true;
    return (A.length > 0 && A.every(t => sb.includes(t))) || (B.length > 0 && B.every(t => sa.includes(t)));
  }
  // cliente "oficial" (código de cliente de Equipos en clientes) según su nombre o sus otros nombres (clienteAlias)
  let codMemo = { ref: null, m: new Map() };
  function codCliente(n) {
    const s = simp(n); if (!s) return '';
    if (codMemo.ref !== eqs()) codMemo = { ref: eqs(), m: new Map() };
    if (codMemo.m.has(s)) return codMemo.m.get(s);
    const cod = e => e.codigoCliente || simp(e.cliente);
    let r = '';
    for (const e of eqs()) if (simp(e.cliente) === s || String(e.clienteAlias || '').split(',').some(a => simp(a) === s)) { r = cod(e); break; }
    if (!r) for (const e of eqs()) if (mismoCliente(n, e.cliente)) { r = cod(e); break; }
    codMemo.m.set(s, r); return r;
  }
  // mismo cliente: primero por código (nombre o alias), si no se conoce, por palabras
  const mismoCli = (a, b) => { const ca = codCliente(a), cb = codCliente(b); return ca && cb ? ca === cb : mismoCliente(a, b); };
  // nombre con el que Nacho conoce al cliente (el primer alias, si hay)
  const nombreCli = e => (String(e.clienteAlias || '').split(',')[0] || '').trim() || e.cliente || '';
  // modelo oficial del INDICE (ej. "AU 700" → "AU DXC 700")
  const modeloOf = (marca, modelo) => (oficial(marca, modelo) || {}).modelo || modelo || '';
  const nsx = x => simp(x).replace(/ /g, '');
  // N° de serie sin signos ni ceros adelante ("000430394" = "430394", "IQ: C16212" = "IQ C16212")
  const nsz = x => nsx(x).replace(/^0+/, '');
  // serie parecida: igual (nsz) o una es el final o el principio de la otra (4 caracteres o más). Usar solo con mismo cliente y modelo.
  function serieParecida(a, b) {
    const x = nsz(a), y = nsz(b); if (!x || !y) return false; if (x === y) return true;
    const [c, l] = x.length < y.length ? [x, y] : [y, x];
    return c.length >= 4 && (l.endsWith(c) || l.startsWith(c));
  }
  const mismoModelo = (a, b) => !!(a.modelo || a.equipo) && !!(b.modelo || b.equipo) && nsx(modeloOf(a.marca || a.proveedor, a.modelo || a.equipo)) === nsx(modeloOf(b.marca || b.proveedor, b.modelo || b.equipo));
  const mismoEquipo = (a, b) => (a.serie && b.serie) ? (nsz(a.serie) === nsz(b.serie) || (serieParecida(a.serie, b.serie) && mismoModelo(a, b)))
    : mismoModelo(a, b);

  return { init: o => { idx = o.indice; eqs = o.equipos; }, norm, oficial, simp, toks, mismoCliente, codCliente, mismoCli, nombreCli, modeloOf, nsx, nsz, serieParecida, mismoModelo, mismoEquipo };
})();
