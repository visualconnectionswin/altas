/* app.js — interfaz */
(function () {
  'use strict';
  const C = window.Core;
  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  const DIAS = ['dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb'];
  const fmt = (s) => s.split('-').reverse().join('/');
  const fmtLong = (s) => { const d = C.toUTC(s); return `${DIAS[d.getUTCDay()]} ${d.getUTCDate()} ${MESES[d.getUTCMonth()].slice(0, 3)} ${d.getUTCFullYear()}`; };

  function todayStr() {
    const d = new Date();
    return C.ymd(d.getFullYear(), d.getMonth() + 1, d.getDate());
  }

  const S = {
    altas: [],            // todas las altas importadas (Ejecutada)
    files: [],            // resumen por archivo
    mode: 'mes',
    ref: todayStr(),      // por defecto: mes actual
    custom: { from: todayStr(), to: todayStr() },
    vert: '', zona: '', plan: '', dep: '', prov: '', dist: '', q: '',
    sorts: [],            // orden en cadena (máx. 3 niveles); vacío = por fecha
    colf: {},             // filtros por columna (selección múltiple)
  };
  const FILTERABLE = ['fecha', 'tipoDoc', 'tipo', 'zona', 'plan'];

  const ALL_COLUMNS = [
    { key: 'n', label: '#', nosort: true },
    { key: 'fecha', label: 'Fecha instalación' },
    { key: 'cliente', label: 'Cliente' },
    { key: 'tipoDoc', label: 'Doc.' },
    { key: 'doc', label: 'N° documento' },
    { key: 'tipo', label: 'Tipo' },
    { key: 'zona', label: 'Zona' },
    { key: 'plan', label: 'Plan' },
    { key: 'dep', label: 'Departamento', geo: true },
    { key: 'prov', label: 'Provincia', geo: true },
    { key: 'dist', label: 'Distrito', geo: true },
  ];
  S.showGeo = false;
  let COLUMNS = ALL_COLUMNS;
  const setCols = () => { COLUMNS = ALL_COLUMNS.filter((c) => !c.geo || S.showGeo); };
  setCols();
  const tipoTxt = (a) => (a.vertical ? 'Vertical' : 'Horizontal');
  const val = (a, k) => (k === 'tipo' ? tipoTxt(a) : a[k]);

  /* ---------- importación ---------- */
  function decodeText(buf) {
    let t = new TextDecoder('utf-8').decode(buf);
    if (t.includes('\uFFFD')) t = new TextDecoder('windows-1252').decode(buf);
    return t;
  }

  async function readFile(file) {
    const buf = await file.arrayBuffer();
    const head = decodeText(buf.slice(0, 2048)).replace(/^\uFEFF/, '').trimStart().toLowerCase();
    let matrix;
    if (head.startsWith('<')) {
      matrix = C.parseHtmlTable(decodeText(buf));
    } else {
      const wb = XLSX.read(buf, { type: 'array', cellDates: true });
      const ws = wb.Sheets[wb.SheetNames[0]];
      matrix = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
    }
    return C.fromMatrix(matrix);
  }

  async function importFiles(fileList) {
    const errors = [];
    for (const f of fileList) {
      try {
        const { altas, stats } = await readFile(f);
        S.files = S.files.filter((x) => x.name !== f.name); // mismo nombre = reemplaza
        S.files.push({ name: f.name, ...stats, altas });
      } catch (e) {
        errors.push(`${f.name}: ${e.message}`);
      }
    }
    if (errors.length) showMsg(errors.join(' · '), true); else hideMsg();
    rebuild();
    if (!S.altas.length) return;
    afterImport();
  }

  // Une todos los archivos; si un pedido está en varios, vale el del archivo cargado al final
  function rebuild() {
    const m = new Map(); const sin = [];
    S.files.forEach((f) => f.altas.forEach((a) => (a.pedido ? m.set(a.pedido, a) : sin.push(a))));
    S.altas = [...m.values(), ...sin];
  }
  function renderFiles() {
    $('files').innerHTML = S.files.map((f, i) => `<span class="fchip">${esc(f.name)} <small>· ${f.altas.length} altas</small><button data-i="${i}" title="Quitar este archivo">✕</button></span>`).join('');
  }

  function afterImport() {
    $('app').hidden = false;
    $('drop').classList.add('compact');
    $('btnClear').hidden = false;
    S.plan = S.dep = S.prov = S.dist = '';
    render();
  }

  function showMsg(t, err) { const m = $('msg'); m.textContent = t; m.hidden = false; m.className = 'msg' + (err ? ' err' : ''); }
  function hideMsg() { $('msg').hidden = true; }

  /* ---------- filtros ---------- */
  const range = () => C.rangeOf(S.mode, S.ref, S.custom);
  const periodRows = () => { const r = range(); return S.altas.filter((a) => C.inRange(a, r)); };

  function filtered() {
    const q = C.norm(S.q);
    return periodRows().filter((a) =>
      (!S.vert || (S.vert === 'V') === a.vertical) &&
      (!S.zona || a.zona === S.zona) &&
      (!S.plan || a.plan === S.plan) &&
      (!S.dep || a.dep === S.dep) &&
      (!S.prov || a.prov === S.prov) &&
      (!S.dist || a.dist === S.dist) &&
      Object.entries(S.colf).every(([k, set]) => !set.size || set.has(val(a, k))) &&
      (!q || C.norm(a.cliente).includes(q) || a.doc.includes(q.replace(/\D/g, '') || '\u0000'))
    );
  }

  function sorted(rows) {
    const chain = S.sorts.length ? S.sorts : [{ key: 'fecha', dir: 1 }];
    return rows.slice().sort((a, b) => {
      for (const { key, dir } of chain) {
        const x = val(a, key), y = val(b, key);
        if (x !== y) return (x > y ? 1 : -1) * dir;
      }
      return a.cliente.localeCompare(b.cliente);
    });
  }

  const countBy = (rows, fn) => {
    const m = new Map();
    rows.forEach((a) => { const k = fn(a) || '—'; m.set(k, (m.get(k) || 0) + 1); });
    return [...m.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]));
  };

  /* ---------- render ---------- */
  function fillSelect(id, label, values, current) {
    const el = $(id);
    const opts = [...new Set(values.filter(Boolean))].sort((a, b) => a.localeCompare(b));
    el.innerHTML = `<option value="">${label}</option>` + opts.map((v) => `<option${v === current ? ' selected' : ''}>${esc(v)}</option>`).join('');
    el.value = opts.includes(current) ? current : '';
    return el.value;
  }

  function renderPeriod() {
    const r = range();
    document.querySelectorAll('#modeSeg button').forEach((b) => b.classList.toggle('on', b.dataset.mode === S.mode));
    $('inMes').hidden = S.mode !== 'mes';
    $('inDia').hidden = !(S.mode === 'dia' || S.mode === 'semana');
    $('inRango').hidden = S.mode !== 'rango';
    $('prev').hidden = $('next').hidden = S.mode === 'rango';
    $('inMes').value = S.ref.slice(0, 7);
    $('inDia').value = S.ref;
    $('rDesde').value = S.custom.from; $('rHasta').value = S.custom.to;

    let txt;
    if (S.mode === 'mes') { const d = C.toUTC(r.from); txt = `${MESES[d.getUTCMonth()]} ${d.getUTCFullYear()}`; }
    else if (S.mode === 'dia') txt = fmtLong(r.from);
    else txt = `${fmtLong(r.from)}  →  ${fmtLong(r.to)}`;
    $('periodo').innerHTML = `<b>${esc(txt)}</b>` + (S.mode === 'semana' ? ' <span class="muted">(lunes a domingo)</span>' : '');
  }

  function renderNotice(rows) {
    const el = $('notice');
    if (rows.length || !S.altas.length) { el.hidden = true; return; }
    const fechas = S.altas.map((a) => a.fecha).sort();
    const last = fechas[fechas.length - 1];
    el.hidden = false;
    el.innerHTML = `No hay altas en este periodo. El archivo tiene datos del <b>${fmt(fechas[0])}</b> al <b>${fmt(last)}</b>. <button class="btn sm" id="goLast">Ir a ${fmt(last)}</button>`;
    $('goLast').onclick = () => { S.ref = last; if (S.mode === 'rango') S.custom = { from: C.mondayOf(last), to: C.addDays(C.mondayOf(last), 6) }; render(); };
  }

  function renderKpis(rows) {
    const v = rows.filter((a) => a.vertical).length;
    const l = rows.filter((a) => a.zona === 'Lima').length;
    const k = [
      ['Altas', rows.length, 'main'],
      ['Vertical', v], ['Horizontal', rows.length - v],
      ['Lima', l], ['Provincia', rows.length - l],
    ];
    $('kpis').innerHTML = k.map(([t, n, c]) => `<div class="kpi ${c || ''}"><span>${t}</span><b>${n}</b></div>`).join('');
  }

  function renderTable(rows) {
    const si = (k) => S.sorts.findIndex((x) => x.key === k);
    $('tbl').querySelector('thead').innerHTML = '<tr>' + COLUMNS.map((c) =>
      `<th ${c.nosort ? '' : `data-k="${c.key}" class="sortable${si(c.key) >= 0 ? ' s' + (S.sorts[si(c.key)].dir > 0 ? 'a' : 'd') : ''}"`}>${c.label}${S.sorts.length > 1 && si(c.key) >= 0 ? `<sup class="lv">${si(c.key) + 1}</sup>` : ''}${FILTERABLE.includes(c.key) ? `<button class="fbtn${S.colf[c.key] && S.colf[c.key].size ? ' fon' : ''}" data-f="${c.key}" title="Filtrar">▾</button>` : ''}</th>`).join('') + '</tr>';
    $('tbl').querySelector('tbody').innerHTML = rows.length ? rows.map((a, i) => `<tr>
      <td class="num">${i + 1}</td>
      <td>${fmt(a.fecha)}</td>
      <td>${esc(a.cliente)}</td>
      <td>${esc(a.tipoDoc)}</td>
      <td class="mono${a.docOk ? '' : ' bad'}" ${a.docOk ? '' : 'title="Longitud inesperada para este tipo de documento"'}>${esc(a.doc)}</td>
      <td><span class="tag ${a.vertical ? 'v' : 'h'}">${tipoTxt(a)}</span></td>
      <td><span class="tag ${a.zona === 'Lima' ? 'lima' : 'prov'}">${a.zona}</span></td>
      <td>${esc(a.plan)}</td>` + (S.showGeo ? `<td>${esc(a.dep)}</td><td>${esc(a.prov)}</td><td>${esc(a.dist)}</td>` : '') + `</tr>`).join('')
      : `<tr><td colspan="${COLUMNS.length}" class="empty">Sin resultados con estos filtros</td></tr>`;
  }

  function renderMini(id, rows, fn, label) {
    const data = countBy(rows, fn);
    $(id).innerHTML = `<thead><tr><th>${label}</th><th class="r">Altas</th></tr></thead><tbody>` +
      (data.length ? data.map(([k, n]) => `<tr><td>${esc(k)}</td><td class="r">${n}</td></tr>`).join('') +
        `<tr class="tot"><td>Total</td><td class="r">${rows.length}</td></tr>` : '<tr><td colspan="2" class="empty">—</td></tr>') + '</tbody>';
  }

  function render() {
    renderFiles();
    renderPeriod();
    const base = periodRows();
    // opciones de los selects salen del periodo elegido
    S.plan = fillSelect('fPlan', 'Todos los planes', base.map((a) => a.plan), S.plan);
    S.dep = fillSelect('fDep', 'Departamento', base.map((a) => a.dep), S.dep);
    S.prov = fillSelect('fProv', 'Provincia', base.filter((a) => !S.dep || a.dep === S.dep).map((a) => a.prov), S.prov);
    S.dist = fillSelect('fDist', 'Distrito', base.filter((a) => (!S.dep || a.dep === S.dep) && (!S.prov || a.prov === S.prov)).map((a) => a.dist), S.dist);

    Object.keys(S.colf).forEach((k) => {
      const ok = new Set(base.map((a) => val(a, k)));
      S.colf[k] = new Set([...S.colf[k]].filter((v) => ok.has(v)));
      if (!S.colf[k].size) delete S.colf[k];
    });
    const rows = sorted(filtered());
    renderNotice(base);
    renderKpis(rows);
    renderTable(rows);
    renderMini('tPlan', rows, (a) => a.plan, 'Plan');
    renderMini('tDist', rows, (a) => `${a.dist} (${a.zona === 'Lima' ? 'Lima' : a.prov})`, 'Distrito');
    $('count').textContent = rows.length;

    const f = S.files[S.files.length - 1];
    if (f) {
      const tot = S.files.reduce((s, x) => s + x.total, 0), ne = S.files.reduce((s, x) => s + x.noEjecutadas, 0);
      const malos = S.altas.filter((a) => !a.docOk).length;
      $('app').dataset.info = `${S.files.length} archivo(s): ${S.altas.length} altas únicas de ${tot} filas (${ne} no ejecutadas ignoradas)` + (malos ? ` · ${malos} documentos con longitud rara` : '');
    }
    $('btnClear').title = $('app').dataset.info || '';
    const info = $('app').dataset.info;
    let el = $('info');
    if (!el) { el = document.createElement('p'); el.id = 'info'; el.className = 'info'; $('app').appendChild(el); }
    el.textContent = info || '';
  }

  /* ---------- exportar ---------- */
  function tableData() {
    const rows = sorted(filtered());
    const head = COLUMNS.filter((c) => c.key !== 'n').map((c) => c.label);
    const body = rows.map((a) => COLUMNS.filter((c) => c.key !== 'n').map((c) => (c.key === 'fecha' ? fmt(a.fecha) : val(a, c.key))));
    return [head, ...body];
  }
  function toast(t) { const el = $('toast'); el.textContent = t; el.hidden = false; clearTimeout(toast.t); toast.t = setTimeout(() => (el.hidden = true), 2200); }

  $('btnCopy').onclick = async () => {
    const txt = tableData().map((r) => r.join('\t')).join('\n');
    try { await navigator.clipboard.writeText(txt); toast('Tabla copiada: pégala en Excel o Sheets'); }
    catch { const t = document.createElement('textarea'); t.value = txt; document.body.appendChild(t); t.select(); document.execCommand('copy'); t.remove(); toast('Tabla copiada'); }
  };
  // Excel real (.xlsx): no depende del separador de listas de Windows y respeta los ceros
  $('btnCsv').onclick = () => {
    const data = tableData();
    const ws = XLSX.utils.aoa_to_sheet(data);
    ws['!cols'] = data[0].map((h, j) => ({ wch: Math.min(40, Math.max(h.length, ...data.slice(1).map((r) => String(r[j]).length)) + 2) }));
    const di = data[0].indexOf('N° documento');
    for (let i = 1; i < data.length; i++) { const c = ws[XLSX.utils.encode_cell({ r: i, c: di })]; if (c) { c.t = 's'; c.z = '@'; } }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Altas');
    const r = range();
    XLSX.writeFile(wb, `altas_${r.from}_${r.to}.xlsx`);
  };

  /* ---------- eventos ---------- */
  const drop = $('drop'), fileIn = $('file');
  drop.onclick = () => fileIn.click();
  $('btnAdd').onclick = () => fileIn.click();
  fileIn.onchange = () => { importFiles([...fileIn.files]); fileIn.value = ''; };
  ['dragenter', 'dragover'].forEach((e) => window.addEventListener(e, (ev) => { ev.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach((e) => window.addEventListener(e, (ev) => { ev.preventDefault(); if (e === 'drop' || ev.target === document.documentElement || !ev.relatedTarget) drop.classList.remove('over'); }));
  window.addEventListener('drop', (ev) => { if (ev.dataTransfer && ev.dataTransfer.files.length) importFiles([...ev.dataTransfer.files]); });

  $('files').onclick = (e) => {
    const b = e.target.closest('button[data-i]'); if (!b) return;
    S.files.splice(+b.dataset.i, 1); rebuild();
    if (!S.files.length) return $('btnClear').onclick();
    render();
  };
  $('btnClear').onclick = () => {
    S.altas = []; S.files = []; $('app').hidden = true; $('btnClear').hidden = true; drop.classList.remove('compact'); hideMsg();
  };

  function setMode(m) {
    if (m === 'rango') { const r = range(); S.custom = { from: r.from, to: r.to }; }
    S.mode = m; render();
  }
  $('modeSeg').onclick = (e) => { const b = e.target.closest('button'); if (b) setMode(b.dataset.mode); };

  function shift(n) {
    if (S.mode === 'mes') S.ref = C.addMonths(S.ref, n);
    else if (S.mode === 'semana') S.ref = C.addDays(S.ref, 7 * n);
    else S.ref = C.addDays(S.ref, n);
    render();
  }
  $('prev').onclick = () => shift(-1);
  $('next').onclick = () => shift(1);
  $('hoy').onclick = () => { S.ref = todayStr(); if (S.mode === 'rango') S.custom = { from: C.monthStart(S.ref), to: S.ref }; render(); };
  $('inMes').onchange = (e) => { if (e.target.value) { S.ref = e.target.value + '-01'; render(); } };
  $('inDia').onchange = (e) => { if (e.target.value) { S.ref = e.target.value; render(); } };
  $('rDesde').onchange = (e) => { if (e.target.value) { S.custom.from = e.target.value; render(); } };
  $('rHasta').onchange = (e) => { if (e.target.value) { S.custom.to = e.target.value; render(); } };

  function seg(id, key) {
    $(id).onclick = (e) => {
      const b = e.target.closest('button'); if (!b) return;
      S[key] = b.dataset.v;
      $(id).querySelectorAll('button').forEach((x) => x.classList.toggle('on', x === b));
      render();
    };
  }
  seg('segVert', 'vert'); seg('segZona', 'zona');
  [['fPlan', 'plan'], ['fDep', 'dep'], ['fProv', 'prov'], ['fDist', 'dist']].forEach(([id, k]) => {
    $(id).onchange = (e) => {
      S[k] = e.target.value;
      if (k === 'dep') S.prov = S.dist = ''; if (k === 'prov') S.dist = '';
      render();
    };
  });
  $('chkGeo').onchange = (e) => { S.showGeo = e.target.checked; setCols(); render(); };
  $('fQ').oninput = (e) => { S.q = e.target.value; render(); };
  /* ---------- filtro por columna (selección múltiple) ---------- */
  const pop = document.createElement('div');
  pop.className = 'pop'; pop.hidden = true; document.body.appendChild(pop);
  let popKey = null;
  const labelOf = (k, v) => (k === 'fecha' ? fmtLong(v) : v);

  function openPop(k, btn) {
    popKey = k;
    const vals = [...new Set(periodRows().map((a) => val(a, k)))].sort();
    const cnt = {}; periodRows().forEach((a) => { cnt[val(a, k)] = (cnt[val(a, k)] || 0) + 1; });
    const sel = S.colf[k] || new Set();
    pop.innerHTML = `<div class="pop-h"><button data-a="all">Todos</button><button data-a="none">Ninguno</button></div><div class="pop-l">` +
      vals.map((v) => `<label><input type="checkbox" value="${esc(v)}"${sel.has(v) ? ' checked' : ''}> ${esc(labelOf(k, v))} <small>${cnt[v]}</small></label>`).join('') + '</div>';
    const r = btn.getBoundingClientRect();
    pop.hidden = false;
    pop.style.top = r.bottom + 4 + 'px';
    pop.style.left = Math.max(8, Math.min(r.left, window.innerWidth - pop.offsetWidth - 8)) + 'px';
  }
  pop.onchange = (e) => {
    const set = new Set([...pop.querySelectorAll('input:checked')].map((i) => i.value));
    if (set.size) S.colf[popKey] = set; else delete S.colf[popKey];
    render();
  };
  pop.onclick = (e) => {
    const a = e.target.closest('button[data-a]'); if (!a) return;
    pop.querySelectorAll('input').forEach((i) => (i.checked = false));
    if (a.dataset.a === 'all') delete S.colf[popKey]; else { /* ninguno = sin selección = muestra todo */ delete S.colf[popKey]; }
    render();
  };
  document.addEventListener('click', (e) => {
    if (!pop.hidden && !pop.contains(e.target) && !e.target.closest('.fbtn')) pop.hidden = true;
  });
  window.addEventListener('scroll', (e) => { if (!pop.contains(e.target)) pop.hidden = true; }, true);

  $('btnReset').onclick = () => {
    S.colf = {}; S.sorts = []; S.vert = S.zona = S.plan = S.dep = S.prov = S.dist = S.q = ''; $('fQ').value = '';
    ['segVert', 'segZona'].forEach((id) => $(id).querySelectorAll('button').forEach((b, i) => b.classList.toggle('on', i === 0)));
    pop.hidden = true; render();
  };

  $('tbl').onclick = (e) => {
    const fb = e.target.closest('.fbtn');
    if (fb) { e.stopPropagation(); if (!pop.hidden && popKey === fb.dataset.f) pop.hidden = true; else openPop(fb.dataset.f, fb); return; }
    const th = e.target.closest('th[data-k]'); if (!th) return;
    const k = th.dataset.k;
    // Hasta 3 niveles (p. ej. fecha → zona → tipo). Mismo encabezado = invierte asc/desc.
    // Al elegir una 4.ª columna nueva, el orden se reinicia empezando por ella.
    const i = S.sorts.findIndex((x) => x.key === k);
    if (i >= 0) S.sorts[i].dir *= -1;
    else if (S.sorts.length >= 3) S.sorts = [{ key: k, dir: 1 }];
    else S.sorts.push({ key: k, dir: 1 });
    render();
  };

  window.__S = S; // útil para depurar en consola
})();
