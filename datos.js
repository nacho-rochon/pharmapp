// Pharmapp – datos de clientes, equipos y modelos (separado de app.js en v26; series parecidas en v27; listas de equipos y clientes en v29).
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


  // ---------- listas sin repetidos (v29: antes en app.js) ----------
  // fuentes() la pone app.js con Datos.init: { equipos, hist, services, problemas, clientes } (las dos del medio son promesas)
  let fuentes = async () => ({ equipos: [], hist: [], services: [], problemas: [], clientes: [] });
  const anulada = h => /anulad/i.test(h.estado || '');
  const retirado = e => /retirad|baja/i.test(e.estado || '');
  async function equiposLista() {
    const F = await fuentes();
    const raw = [];
    const add = (e, src) => {
      if (!e.modelo) return;
      const marca = e.proveedor || e.marca || '';
      raw.push({ cliente: src === 'app' ? nombreCli(e) : (e.cliente || ''), localidad: e.localidad || '', marca, modelo: modeloOf(marca, e.modelo), serie: e.serie || '', estado: e.estado || '', src });
    };
    const ret = [];
    for (const e of F.equipos) if (retirado(e)) add(e, 'ret'); else add(e, 'app');
    for (const v of F.services) add(v, 'service');
    for (const p of F.problemas) add(p, 'problema');
    for (const h of F.hist) if (!anulada(h)) add(h, 'hist');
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
  // nombres de clientes de "Equipos en clientes" para sugerir al escribir
  // todos los clientes conocidos, sin repetidos (mismo cliente escrito distinto = uno), con su localidad
  async function clientesTodos() {
    const F = await fuentes();
    const out = [];
    const add = (n, loc, fijo = false) => {
      n = String(n || '').trim(); loc = String(loc || '').trim(); if (!n) return;
      const x = out.find(o => mismoCli(o.nombre, n) && (!o.localidad || !loc || simp(o.localidad) === simp(loc) || (codCliente(o.nombre) && codCliente(o.nombre) === codCliente(n))));
      if (x) { if (!x.localidad && loc) x.localidad = loc; if (!x.fijo && /[()]/.test(x.nombre) && !/[()]/.test(n)) x.nombre = n; return; }
      out.push({ nombre: n, localidad: loc, fijo });
    };
    for (const o of F.clientes) add(o.nombre, o.localidad, true); // los de Pharmapp mandan
    for (const e of F.equipos) add(nombreCli(e), e.localidad);
    for (const v of F.services) add(v.cliente, v.localidad);
    for (const p of F.problemas) add(p.cliente, p.localidad);
    for (const h of F.hist) if (!anulada(h)) add(h.cliente, h.localidad);
    return out;
  }
  return { init: o => { idx = o.indice; eqs = o.equipos; if (o.fuentes) fuentes = o.fuentes; }, retirado, anulada, equiposLista, serieOficial, clientesTodos, norm, oficial, simp, toks, mismoCliente, codCliente, mismoCli, nombreCli, modeloOf, nsx, nsz, serieParecida, mismoModelo, mismoEquipo };
})();
