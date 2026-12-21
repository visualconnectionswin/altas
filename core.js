/* core.js — lógica pura (sin DOM): lectura de tablas, normalización y reglas de negocio */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.Core = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  /* ---------- utilidades de texto ---------- */
  const strip = (s) => String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  const norm = (s) => strip(s).toLowerCase().replace(/\s+/g, ' ').trim();
  const clean = (s) => String(s == null ? '' : s).replace(/\s+/g, ' ').trim();

  function decodeEntities(s) {
    return s
      .replace(/&nbsp;/gi, ' ').replace(/&lt;/gi, '<').replace(/&gt;/gi, '>')
      .replace(/&quot;/gi, '"').replace(/&#39;|&apos;/gi, "'")
      .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(+n))
      .replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCharCode(parseInt(n, 16)))
      .replace(/&amp;/gi, '&');
  }

  /* ---------- HTML (.xls que en realidad es HTML) -> matriz ---------- */
  function parseHtmlTable(text) {
    // Se quitan comentarios y estilos para que no confundan al lector
    const t = text.replace(/<!--[\s\S]*?-->/g, '').replace(/<style[\s\S]*?<\/style>/gi, '');
    const rows = t.match(/<tr[\s\S]*?<\/tr>/gi) || [];
    return rows.map((r) => {
      const cells = r.match(/<t[hd][\s\S]*?<\/t[hd]>/gi) || [];
      return cells.map((c) => clean(decodeEntities(c.replace(/<br\s*\/?>/gi, ' ').replace(/<[^>]*>/g, ''))));
    }).filter((r) => r.length);
  }

  /* ---------- fechas (se trabaja con 'YYYY-MM-DD') ---------- */
  const p2 = (n) => String(n).padStart(2, '0');
  const ymd = (y, m, d) => `${y}-${p2(m)}-${p2(d)}`;

  function validYmd(y, m, d) {
    const dt = new Date(Date.UTC(y, m - 1, d));
    return dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d;
  }

  function parseDate(v) {
    if (v == null || v === '') return '';
    if (v instanceof Date) {
      if (isNaN(v)) return '';
      // se suma medio día para evitar saltos por zona horaria en fechas de Excel
      const d = new Date(v.getTime() + 12 * 3600 * 1000);
      return ymd(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
    }
    if (typeof v === 'number') { // serial de Excel
      const d = new Date(Math.round((v - 25569) * 86400 * 1000));
      return ymd(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
    }
    const s = clean(v);
    let m = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
    if (m && validYmd(+m[1], +m[2], +m[3])) return ymd(+m[1], +m[2], +m[3]);
    m = s.match(/^(\d{1,2})[-\/](\d{1,2})[-\/](\d{4})/); // dd-mm-yyyy (formato del reporte)
    if (m && validYmd(+m[3], +m[2], +m[1])) return ymd(+m[3], +m[2], +m[1]);
    return '';
  }

  const toUTC = (s) => { const [y, m, d] = s.split('-').map(Number); return new Date(Date.UTC(y, m - 1, d)); };
  const fromUTC = (d) => ymd(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
  const addDays = (s, n) => { const d = toUTC(s); d.setUTCDate(d.getUTCDate() + n); return fromUTC(d); };
  const mondayOf = (s) => { const d = toUTC(s); const wd = (d.getUTCDay() + 6) % 7; return addDays(s, -wd); };
  const monthStart = (s) => s.slice(0, 7) + '-01';
  const monthEnd = (s) => { const d = toUTC(monthStart(s)); d.setUTCMonth(d.getUTCMonth() + 1, 0); return fromUTC(d); };
  const addMonths = (s, n) => { const d = toUTC(monthStart(s)); d.setUTCMonth(d.getUTCMonth() + n, 1); return fromUTC(d); };

  /* ---------- documentos ---------- */
  function docType(t) {
    const n = norm(t);
    if (n.includes('ruc')) return 'RUC';
    if (n.includes('carnet') || n.includes('extranj') || n === 'ce' || n === 'c.e' || n === 'c.e.') return 'CE';
    if (n.includes('dni') || n.includes('identidad')) return 'DNI';
    return clean(t).toUpperCase();
  }
  const DOC_LEN = { DNI: 8, CE: 9, RUC: 11 };

  // Devuelve el documento con ceros a la izquierda según el tipo.
  function fixDoc(type, raw) {
    let s = raw == null ? '' : String(raw);
    if (typeof raw === 'number') s = Number.isInteger(raw) ? String(raw) : String(Math.round(raw));
    s = s.replace(/\.0+$/, '').replace(/[\s.\-]/g, '');
    const len = DOC_LEN[type];
    if (len && /^\d+$/.test(s) && s.length < len) s = s.padStart(len, '0');
    return s;
  }
  const docOk = (type, doc) => !DOC_LEN[type] || doc.length === DOC_LEN[type];

  /* ---------- reglas de negocio ---------- */
  // Vertical = exactamente "Condominio/Edificio". Todo lo demás (incluido "... No Habilitado") = Horizontal.
  const esVertical = (tipoDomicilio) => norm(tipoDomicilio).replace(/\s*\/\s*/g, '/') === 'condominio/edificio';

  // Lima = Lima/Lima + Callao. Todo lo demás = Provincia.
  function zona(dep, prov) {
    const d = norm(dep), p = norm(prov);
    if (d === 'callao' || p === 'callao') return 'Lima';
    if (d === 'lima' && p === 'lima') return 'Lima';
    return 'Provincia';
  }

  /* ---------- matriz -> altas ---------- */
  const COLS = {
    fecha: ['fecha programacion'],
    estado: ['estado orden'],
    tipoDoc: ['tipo documento'],
    doc: ['n° doc cliente', 'n° doc cliente'.replace('°', 'º'), 'n doc cliente', 'nro doc cliente', 'documento'],
    cliente: ['cliente'],
    tipoDom: ['tipo de domicilio'],
    dep: ['departamento'],
    prov: ['provincia'],
    dist: ['distrito'],
    plan: ['plan'],
    pedido: ['id pedido'],
    vendedor: ['vendedor real'],
    agencia: ['agencia'],
    registro: ['fecha de registro'],
  };

  function buildIndex(header) {
    const h = header.map((x) => norm(x).replace(/\s+/g, ' '));
    const idx = {};
    for (const [key, names] of Object.entries(COLS)) {
      const wanted = names.map((n) => norm(n));
      let i = -1;
      for (const w of wanted) { i = h.indexOf(w); if (i >= 0) break; }
      if (i < 0 && key === 'doc') i = h.findIndex((x) => x.startsWith('n') && x.includes('doc cliente'));
      idx[key] = i; // primera aparición (el reporte repite "Fecha programación")
    }
    return idx;
  }

  function fromMatrix(matrix) {
    const hi = matrix.findIndex((r) => r.some((c) => norm(c) === 'estado orden'));
    if (hi < 0) throw new Error('No encontré la columna "Estado orden". ¿Es el reporte de ventas?');
    const idx = buildIndex(matrix[hi]);
    const miss = ['fecha', 'estado', 'cliente'].filter((k) => idx[k] < 0);
    if (miss.length) throw new Error('Faltan columnas: ' + miss.join(', '));
    const get = (r, k) => (idx[k] >= 0 ? r[idx[k]] : '');

    const altas = [];
    let total = 0, noEjecutadas = 0, sinFecha = 0;
    for (const r of matrix.slice(hi + 1)) {
      if (!r || !r.some((c) => clean(c) !== '')) continue;
      total++;
      if (norm(get(r, 'estado')) !== 'ejecutada') { noEjecutadas++; continue; }
      const fecha = parseDate(get(r, 'fecha'));
      if (!fecha) { sinFecha++; continue; }
      const tipoDoc = docType(get(r, 'tipoDoc'));
      const doc = fixDoc(tipoDoc, get(r, 'doc'));
      const dep = clean(get(r, 'dep')).toUpperCase();
      const prov = clean(get(r, 'prov')).toUpperCase();
      const tipoDom = clean(get(r, 'tipoDom'));
      altas.push({
        pedido: clean(get(r, 'pedido')),
        fecha,
        cliente: clean(get(r, 'cliente')).toUpperCase(),
        tipoDoc, doc, docOk: docOk(tipoDoc, doc),
        tipoDom,
        vertical: esVertical(tipoDom),
        zona: zona(dep, prov),
        dep, prov,
        dist: clean(get(r, 'dist')).toUpperCase(),
        plan: clean(get(r, 'plan')),
        vendedor: clean(get(r, 'vendedor')),
        agencia: clean(get(r, 'agencia')),
      });
    }
    return { altas, stats: { total, noEjecutadas, sinFecha, altas: altas.length } };
  }

  /* ---------- periodos ---------- */
  function rangeOf(mode, ref, custom) {
    if (mode === 'mes') return { from: monthStart(ref), to: monthEnd(ref) };
    if (mode === 'semana') { const m = mondayOf(ref); return { from: m, to: addDays(m, 6) }; }
    if (mode === 'dia') return { from: ref, to: ref };
    let { from, to } = custom || {};
    from = from || ref; to = to || from;
    return from <= to ? { from, to } : { from: to, to: from };
  }

  const inRange = (a, r) => a.fecha >= r.from && a.fecha <= r.to;

  return {
    norm, clean, parseHtmlTable, parseDate, fixDoc, docType, docOk, esVertical, zona,
    fromMatrix, rangeOf, inRange, addDays, mondayOf, monthStart, monthEnd, addMonths, toUTC, ymd,
  };
});
