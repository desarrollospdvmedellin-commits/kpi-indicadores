/* Tablero KPI PDV — interfaz, almacenamiento y gráficos. Los cálculos viven en engine.js (window.KPI). */
(function () {
  'use strict';

  var MES_CORTO = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
  var MES_LARGO = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
  var TIPOS_P = ['TCS', 'Free', 'Paid', 'Warranty', 'Negocios especiales'];
  var LIMITE = { 'TCS': 0, 'Free': 1, 'Paid': 2, 'Warranty': 5, 'Negocios especiales': 2 };
  var META_TXT = { 'TCS': 'Mismo día', 'Free': '≤ 1 día', 'Paid': '≤ 2 días', 'Warranty': '≤ 5 días', 'Negocios especiales': '≤ 2 días' };
  var RANGOS = ['0', '1', '2', '3', '4', '5', '6', '7', '8', '9 a 60', '> 60'];
  var VISTAS = ['resumen', 'promesa', 'ingresos', 'facturacion', 'temo', 'presupuesto', 'pyg', 'nps', 'informe', 'comision', 'cargar', 'ajustes'];

  var S = { db: null, user: null, cfg: null, meses: {}, mes: null, cargado: false, charts: {}, puedeEscribir: true, preview: null };
  var $ = function (id) { return document.getElementById(id); };

  /* ---------- formato ---------- */
  var nf0 = new Intl.NumberFormat('es-CO', { maximumFractionDigits: 0 });
  var nf1 = new Intl.NumberFormat('es-CO', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
  function n0(v) { return v === null || v === undefined || isNaN(v) ? '—' : nf0.format(v); }
  function pct(v) { return v === null || v === undefined || !isFinite(v) ? '—' : nf1.format(v * 100) + ' %'; }
  function mill(v) { return v === null || v === undefined || isNaN(v) ? '—' : nf1.format(v / 1e6); }
  function pesos(v) { return v === null || v === undefined || isNaN(v) ? '—' : '$ ' + nf0.format(v); }
  function mesLabel(k, largo) { var m = Number(k.slice(5, 7)) - 1; return (largo ? MES_LARGO[m] + ' ' : MES_CORTO[m] + ' ') + k.slice(0, 4); }
  function css(name) { return getComputedStyle(document.documentElement).getPropertyValue(name).trim(); }
  function estado(r, umbral) { if (r === null || r === undefined || !isFinite(r)) return ''; umbral = umbral || 1; return r >= umbral ? 'ok' : (r >= umbral - 0.1 ? 'warn' : 'bad'); }
  function chip(r, umbral) { var e = estado(r, umbral); return '<span class="chip ' + (e || 'muted') + '">' + pct(r) + '</span>'; }
  function esc(s) { return String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }


  /* ---------- almacenamiento: Claude (artifact) o Google Sheets (GitHub Pages) ---------- */
  var SCRIPT_URL = (window.KPI_SCRIPT_URL || '').trim();
  var MODO = (typeof window.claude !== 'undefined' && window.claude && window.claude.use) ? 'claude' : (SCRIPT_URL ? 'sheets' : 'ninguno');
  function dormir(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  async function sheetsLeerTodo() {
    var ult;
    for (var i = 0; i < 3; i++) {
      try {
        var res = await fetch(SCRIPT_URL + '?action=getall&_t=' + Date.now(), { cache: 'no-store' });
        if (!res.ok) throw new Error('HTTP ' + res.status);
        var d = await res.json();
        if (!d || !d.ok) throw new Error((d && d.error) || 'Respuesta inválida');
        return d.values || {};
      } catch (e) { ult = e; await dormir(700 * (i + 1)); }
    }
    throw ult;
  }
  async function sheetsGuardar(clave, valor) {
    var ult;
    for (var i = 0; i < 3; i++) {
      try {
        var res = await fetch(SCRIPT_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({ action: 'set', key: clave, value: valor }) });
        var d = await res.json();
        if (d && d.ok) return d;
        var err = new Error((d && d.error) || 'Error al guardar'); err.servidor = true; throw err;
      } catch (e) { ult = e; if (e.servidor) throw e; await dormir(900 * (i + 1)); }
    }
    throw ult;
  }
  var almacen = {
    guardarMes: async function (k, doc) {
      if (MODO === 'claude') return S.db.doc('meses/' + k).set(doc);
      await sheetsGuardar('mes:' + k, doc); S.meses[k] = doc; llenarSelectorMes(); render();
    },
    actualizarNps: async function (k, v) {
      if (MODO === 'claude') return S.db.doc('meses/' + k).update({ nps: v });
      var doc = JSON.parse(JSON.stringify(S.meses[k])); doc.nps = v;
      await sheetsGuardar('mes:' + k, doc); S.meses[k] = doc;
    },
    guardarConfig: async function (cfg) {
      if (MODO === 'claude') return S.db.doc('kpi/config').set(cfg);
      await sheetsGuardar('config', cfg); S.cfg = cfg; render();
    }
  };
  async function guardarArchivo(nombre, buf) {
    if (MODO === 'claude') {
      var dl = await claude.use('downloads');
      if (!dl) { banner('La descarga no está disponible en esta vista.', 'bad'); return; }
      try { await dl.save({ filename: nombre, data: new Blob([buf]) }); }
      catch (e) { if (e && e.code !== 'declined') banner('No se pudo descargar el Excel (' + (e.code || e.message) + ').', 'bad'); }
      return;
    }
    var url = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    var a = document.createElement('a'); a.href = url; a.download = nombre; document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 1000);
  }

  /* ---------- datos derivados de un mes ---------- */
  function meta(tipo, k) {
    var y = k.slice(0, 4), i = Number(k.slice(5, 7)) - 1;
    var m = S.cfg && S.cfg.metas && S.cfg.metas[y];
    return m && m[tipo] ? Number(m[tipo][i]) || null : null;
  }
  function tmo(k) { var y = k.slice(0, 4); return (S.cfg && S.cfg.tmo && (S.cfg.tmo[y] || S.cfg.tmo['2026'])) || 65603; }
  function ing(m) {
    var i = m.ingresos || {};
    var gf = i['Garantía fábrica'], gt = i['Garantía taller'];
    var w = (i.Warranty !== undefined && gf === undefined) ? i.Warranty : (gf || 0) + (gt || 0);
    var out = { Free: i.Free || 0, Paid: i.Paid || 0, TCS: i.TCS || 0, Warranty: w, gf: gf, gt: gt, neg: i['Negocios especiales'] };
    out.total = out.Free + out.Paid + out.TCS + out.Warranty + (out.neg || 0);
    return out;
  }
  function prom(m, t) { var p = m.promesa && m.promesa[t]; return p && p.total ? p.cumple / p.total : null; }
  function fac(m) {
    var f = m.facturacion || {};
    var total = (f.labor || 0) + (f.other || 0) + (f.repTotal || 0);
    return { labor: f.labor, laborTCS: f.laborTCS, other: f.other, repTotal: f.repTotal, spare: f.spare, spareTCS: f.spareTCS, total: total };
  }
  function efic(m, k) {
    var t = m.temo || {};
    if (t.eficiencia !== undefined && t.eficiencia !== null) return t.eficiencia;
    return t.temoAB ? t.temoAB / tmo(k) : null;
  }
  function mesesDelAnio(y) { var o = []; for (var i = 1; i <= 12; i++) o.push(y + '-' + String(i).padStart(2, '0')); return o; }
  function anio() { return (S.mes || '2026-01').slice(0, 4); }

  /* ---------- gráficos ---------- */
  function chart(id, config) {
    if (S.charts[id]) { S.charts[id].destroy(); delete S.charts[id]; }
    var el = $(id); if (!el || typeof Chart === 'undefined') return;
    if (!config.type) config.type = 'bar';
    var ink = css('--muted'), grid = css('--line');
    config.options = config.options || {};
    var o = config.options;
    o.responsive = true; o.maintainAspectRatio = false;
    o.animation = window.matchMedia('(prefers-reduced-motion: reduce)').matches ? false : { duration: 300 };
    o.plugins = o.plugins || {};
    o.plugins.legend = Object.assign({ labels: { color: ink, boxWidth: 12, font: { family: 'Barlow', size: 13 } } }, o.plugins.legend || {});
    o.plugins.tooltip = Object.assign({ mode: 'index', intersect: false }, o.plugins.tooltip || {});
    o.scales = o.scales || {};
    Object.keys(o.scales).forEach(function (s) {
      var sc = o.scales[s];
      sc.ticks = Object.assign({ color: ink, font: { family: 'Barlow', size: 12 } }, sc.ticks || {});
      sc.grid = Object.assign({ color: grid }, sc.grid || {});
      if (sc.title) sc.title = Object.assign({ color: ink, display: true, font: { family: 'Barlow', size: 12 } }, sc.title);
    });
    S.charts[id] = new Chart(el.getContext('2d'), config);
  }
  function serieColor(t) {
    return css({ 'TCS': '--s-tcs', 'Free': '--s-free', 'Paid': '--s-paid', 'Warranty': '--s-warranty', 'Negocios especiales': '--s-neg',
      'Garantía fábrica': '--s-garfab', 'Garantía taller': '--s-gartaller' }[t] || '--s-other');
  }
  var tipM = { callbacks: { label: function (c) { return c.dataset.label + ': ' + mill(c.raw * 1e6) + ' M'; } } };
  var tipP = { callbacks: { label: function (c) { return c.dataset.label + ': ' + (c.raw === null ? '—' : nf1.format(c.raw) + ' %'); } } };

  /* ---------- tablas ---------- */
  function tabla(id, cab, filas, opts) {
    opts = opts || {};
    var h = '<thead><tr>' + cab.map(function (c, i) { return '<th class="' + (i ? 'n' : '') + '">' + esc(c) + '</th>'; }).join('') + '</tr></thead><tbody>';
    filas.forEach(function (f) {
      h += '<tr class="' + (f.cls || '') + '">' + f.c.map(function (v, i) {
        return '<td class="' + (i ? 'n' : '') + '">' + (v === null || v === undefined ? '—' : v) + '</td>';
      }).join('') + '</tr>';
    });
    $(id).innerHTML = h + '</tbody>';
  }

  /* ---------- vistas ---------- */
  function vistaActual() { var h = location.hash.replace('#', ''); return VISTAS.indexOf(h) >= 0 ? h : 'resumen'; }
  function mostrar() {
    var v = vistaActual();
    document.querySelectorAll('.view').forEach(function (s) { s.classList.toggle('hidden', s.dataset.view !== v); });
    document.querySelectorAll('nav.tabs a').forEach(function (a) {
      if (a.getAttribute('href') === '#' + v) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current');
    });
    render();
  }

  function render() {
    var v = vistaActual();
    if (v === 'cargar') { prepararCarga(); return; }
    if (v === 'ajustes') { renderAjustes(); return; }
    if (v === 'comision') { KPIComisionUI.render(ctxComision); return; }
    if (!S.cargado) return;
    if (!S.mes || !S.meses[S.mes]) {
      if (v !== 'nps') { banner('Todavía no hay meses cargados. Ve a "Cargar mes".', ''); return; }
    }
    try {
      ({ resumen: renderResumen, promesa: renderPromesa, ingresos: renderIngresos, facturacion: renderFacturacion,
        temo: renderTemo, presupuesto: renderPresupuesto, pyg: renderPyg, nps: renderNps, informe: renderInforme })[v]();
    } catch (e) { banner('No se pudo dibujar esta vista: ' + e.message, 'bad'); }
  }

  function banner(txt, cls) {
    var b = $('banner');
    if (!txt) { b.classList.add('hidden'); return; }
    b.className = 'banner ' + (cls || ''); b.textContent = txt;
  }

  /* RESUMEN */
  function tile(lbl, big, det, est) {
    return '<div class="tile ' + (est || '') + '"><span class="lbl">' + esc(lbl) + '</span><span class="big">' + big + '</span><span class="det">' + det + '</span></div>';
  }
  function colEstado(r, u) { var e = estado(r, u); return e ? 'var(--' + e + ')' : 'var(--muted)'; }
  function ring(r, size, stroke, umbral, texto) {
    var rad = (size - stroke) / 2, c = 2 * Math.PI * rad, f = r === null || !isFinite(r) ? 0 : Math.max(0, Math.min(1, r));
    return '<svg class="ring" width="' + size + '" height="' + size + '" viewBox="0 0 ' + size + ' ' + size + '" role="img" aria-label="' + esc(texto || pct(r)) + '">' +
      '<circle cx="' + size / 2 + '" cy="' + size / 2 + '" r="' + rad + '" fill="none" stroke="var(--track)" stroke-width="' + stroke + '"/>' +
      '<circle cx="' + size / 2 + '" cy="' + size / 2 + '" r="' + rad + '" fill="none" stroke="' + colEstado(r, umbral) + '" stroke-width="' + stroke + '" stroke-linecap="round" ' +
      'stroke-dasharray="' + (c * f).toFixed(1) + ' ' + c.toFixed(1) + '" transform="rotate(-90 ' + size / 2 + ' ' + size / 2 + ')"/>' +
      '<text x="50%" y="50%" text-anchor="middle" dominant-baseline="central" fill="var(--ink)" font-size="' + Math.round(size * 0.22) + '">' + (r === null || !isFinite(r) ? '—' : nf0.format(r * 100) + '%') + '</text></svg>';
  }
  function barra(lab, r, umbral, val) {
    var w = r === null || !isFinite(r) ? 0 : Math.min(r / 1.3, 1) * 100, mk = (umbral || 1) / 1.3 * 100;
    return '<div class="bar-line"><span class="lab">' + esc(lab) + '</span><span class="track"><span class="fill" style="width:' + w.toFixed(1) +
      '%;background:' + colEstado(r, umbral) + '"></span><span class="mark" style="left:' + mk.toFixed(1) + '%"></span></span><span class="val">' + (val || pct(r)) + '</span></div>';
  }
  function spark(vals, umbral) {
    var W = 120, H = 34, p = 3, pts = [], max = 1.3, min = 0;
    vals.forEach(function (v, i) { if (v !== null && isFinite(v)) pts.push([p + i * (W - 2 * p) / 11, H - p - (Math.max(min, Math.min(max, v)) - min) / (max - min) * (H - 2 * p), v]); });
    if (!pts.length) return '';
    var yM = H - p - ((umbral || 1) - min) / (max - min) * (H - 2 * p), last = pts[pts.length - 1];
    return '<svg width="' + W + '" height="' + H + '" viewBox="0 0 ' + W + ' ' + H + '" aria-hidden="true">' +
      '<line x1="0" x2="' + W + '" y1="' + yM.toFixed(1) + '" y2="' + yM.toFixed(1) + '" stroke="var(--muted)" stroke-dasharray="3 3" stroke-width="1" opacity=".6"/>' +
      '<polyline fill="none" stroke="var(--accent)" stroke-width="2" stroke-linejoin="round" points="' + pts.map(function (q) { return q[0].toFixed(1) + ',' + q[1].toFixed(1); }).join(' ') + '"/>' +
      '<circle cx="' + last[0].toFixed(1) + '" cy="' + last[1].toFixed(1) + '" r="3.5" fill="' + colEstado(last[2], umbral) + '"/></svg>';
  }
  function promGeneral(m) {
    var c = 0, t = 0;
    TIPOS_P.forEach(function (x) { var p = m.promesa && m.promesa[x]; if (p) { c += p.cumple; t += p.total; } });
    return { r: t ? c / t : null, c: c, t: t };
  }
  function kpi(titulo, r, umbral, valor, metaTxt, extra, acum, serie) {
    var e = estado(r, umbral);
    return '<article class="kpi ' + e + '"><div class="head"><span class="t">' + esc(titulo) + '</span>' + chip(r, umbral) + '</div>' +
      '<div class="body">' + ring(r, 84, 9, umbral) + '<div class="nums"><span class="v">' + valor + '</span><span class="m">' + metaTxt + '</span></div></div>' +
      (extra || '') + '<div class="foot"><span>Acumulado del año<br><strong>' + pct(acum) + '</strong></span>' + spark(serie, umbral) + '</div></article>';
  }
  function renderResumen() {
    var k = S.mes, m = S.meses[k], y = anio(), ks = mesesDelAnio(y);
    var hasta = ks.filter(function (x) { return x <= k && S.meses[x]; });
    function serie(fn) { return ks.map(function (x) { return S.meses[x] ? fn(S.meses[x], x) : null; }); }
    function acum(fnReal, fnMeta) {
      var r = 0, t = 0; hasta.forEach(function (x) { r += fnReal(S.meses[x], x) || 0; t += fnMeta(S.meses[x], x) || 0; });
      return t ? r / t : null;
    }
    var f = fac(m), i = ing(m);
    var mmo = meta('mo', k), mre = meta('rep', k), mi = meta('ingresos', k);
    var realT = (f.labor || 0) + (f.repTotal || 0), metaT = (mmo || 0) + (mre || 0);
    var rT = metaT ? realT / metaT : null;
    var totR = function (mm) { var ff = fac(mm); return (ff.labor || 0) + (ff.repTotal || 0); };
    var totM = function (mm, x) { return (meta('mo', x) || 0) + (meta('rep', x) || 0); };
    var acT = acum(totR, totM);

    $('res-hero').innerHTML =
      '<div class="ring-wrap">' + ring(rT, 150, 14, 1, 'Cumplimiento facturación total ' + pct(rT)) + '</div>' +
      '<div><h2>Cumplimiento facturación total · ' + esc(mesLabel(k, true)) + '</h2>' +
      '<div class="big">' + mill(realT) + ' M</div><div class="of">de ' + mill(metaT) + ' M presupuestados (mano de obra + repuestos)</div>' +
      '<div class="split">' + barra('Mano de obra', mmo ? f.labor / mmo : null, 1) + barra('Repuestos', mre ? f.repTotal / mre : null, 1) + '</div>' +
      '<div class="of" style="margin-top:8px">Acumulado del año: <strong>' + pct(acT) + '</strong> · Other services aparte: ' + mill(f.other) + ' M</div></div>' +
      '<div class="spark-box"><canvas id="ch-hero" aria-label="Cumplimiento de facturación total por mes"></canvas></div>';
    var serT = serie(function (mm, x) { var mt = totM(mm, x); return mt ? totR(mm) / mt : null; });
    chart('ch-hero', { data: { labels: ks.map(function (x) { return MES_CORTO[Number(x.slice(5)) - 1]; }), datasets: [
      { type: 'bar', label: 'Cumplimiento', order: 2, borderRadius: 5, maxBarThickness: 26,
        data: serT.map(function (v) { return v === null ? null : Math.round(v * 1000) / 10; }),
        backgroundColor: serT.map(function (v) { return v === null ? 'transparent' : css(v >= 1 ? '--ok' : v >= 0.9 ? '--warn' : '--bad'); }),
        borderColor: ks.map(function (x) { return x === k ? css('--ink') : 'transparent'; }), borderWidth: 2, borderSkipped: false },
      { type: 'line', label: 'Meta 100 %', data: ks.map(function () { return 100; }), borderColor: css('--muted'), borderDash: [5, 4], borderWidth: 1.5, pointRadius: 0, order: 1 }
    ] }, options: { plugins: { legend: { display: false }, tooltip: tipP }, scales: { x: { grid: { display: false } }, y: { beginAtZero: true, suggestedMax: 120, ticks: { callback: function (v) { return v + '%'; } } } } } });

    var pg = promGeneral(m);
    var promBars = '<div class="prom-list">' + TIPOS_P.filter(function (t) { return prom(m, t) !== null; }).map(function (t) {
      return barra(t === 'Negocios especiales' ? 'Neg. esp.' : t, prom(m, t), 0.9);
    }).join('') + '</div>';
    $('res-kpis').innerHTML =
      kpi('Ingresos de motos', mi ? i.total / mi : null, 1, n0(i.total), 'Meta ' + n0(mi) + ' motos', '',
        acum(function (mm) { return ing(mm).total; }, function (mm, x) { return meta('ingresos', x); }),
        serie(function (mm, x) { var mt = meta('ingresos', x); return mt ? ing(mm).total / mt : null; })) +
      kpi('Promesa de entrega', pg.r, 0.9, pct(pg.r), n0(pg.c) + ' de ' + n0(pg.t) + ' motos a tiempo', promBars,
        (function () { var c = 0, t = 0; hasta.forEach(function (x) { var g = promGeneral(S.meses[x]); c += g.c; t += g.t; }); return t ? c / t : null; })(),
        serie(function (mm) { return promGeneral(mm).r; })) +
      kpi('Mano de obra', mmo ? f.labor / mmo : null, 1, mill(f.labor) + ' M', 'Meta ' + mill(mmo) + ' M', '',
        acum(function (mm) { return fac(mm).labor; }, function (mm, x) { return meta('mo', x); }),
        serie(function (mm, x) { var mt = meta('mo', x); return mt ? fac(mm).labor / mt : null; })) +
      kpi('Repuestos', mre ? f.repTotal / mre : null, 1, mill(f.repTotal) + ' M', 'Meta ' + mill(mre) + ' M', '',
        acum(function (mm) { return fac(mm).repTotal; }, function (mm, x) { return meta('rep', x); }),
        serie(function (mm, x) { var mt = meta('rep', x); return mt ? fac(mm).repTotal / mt : null; }));

    var e = efic(m, k);
    var npsSerie = serie(function (mm) { return mm.nps === null || mm.nps === undefined ? null : mm.nps; });
    $('res-extra').innerHTML =
      kpi('Eficiencia PDV', e, 1, pct(e), 'TEMO A y B ' + pesos(m.temo && m.temo.temoAB) + ' · TMO ' + pesos(tmo(k)), '',
        (function () { var v = hasta.map(function (x) { return efic(S.meses[x], x); }).filter(function (v) { return v !== null; }); return v.length ? v.reduce(function (a, b) { return a + b; }, 0) / v.length : null; })(),
        serie(function (mm, x) { return efic(mm, x); })) +
      '<article class="kpi"><div class="head"><span class="t">NPS</span><span class="chip muted">Dato de la compañía</span></div>' +
      '<div class="body"><div class="nums"><span class="v">' + (m.nps === null || m.nps === undefined ? '—' : pct(m.nps)) + '</span><span class="m">' +
      (m.nps === null || m.nps === undefined ? 'Pendiente: escríbelo en la pestaña NPS' : 'Mismo mes de ' + (Number(y) - 1) + ': ' + pct(((S.cfg && S.cfg.npsRef && S.cfg.npsRef[String(Number(y) - 1)]) || [])[Number(k.slice(5)) - 1])) +
      '</span></div></div><div class="foot"><span>Tendencia del año</span>' + spark(npsSerie, 0.8) + '</div></article>';

    $('res-tabla-titulo').textContent = 'Año ' + y;
    var cab = ['Indicador'].concat(ks.map(function (x) { return MES_CORTO[Number(x.slice(5)) - 1]; }));
    function fila(nom, fn, cls) { return { cls: cls, c: [esc(nom)].concat(ks.map(function (x) { return S.meses[x] ? fn(S.meses[x], x) : '<span class="legend-note">·</span>'; })) }; }
    var filas = [
      fila('Cumplimiento facturación total', function (mm, x) { var mt = totM(mm, x); return chip(mt ? totR(mm) / mt : null); }),
      fila('Ingresos (motos)', function (mm) { return n0(ing(mm).total); }),
      fila('Cumplimiento ingresos', function (mm, x) { var mt = meta('ingresos', x); return chip(mt ? ing(mm).total / mt : null); }),
      fila('Promesa general', function (mm) { return chip(promGeneral(mm).r, 0.9); }),
      fila('Promesa TCS', function (mm) { return chip(prom(mm, 'TCS'), 0.9); }),
      fila('Promesa Free', function (mm) { return chip(prom(mm, 'Free'), 0.9); }),
      fila('Promesa Paid', function (mm) { return chip(prom(mm, 'Paid'), 0.9); }),
      fila('Promesa Warranty', function (mm) { return chip(prom(mm, 'Warranty'), 0.9); }),
      fila('Promesa Neg. especiales', function (mm) { return prom(mm, 'Negocios especiales') === null ? '—' : chip(prom(mm, 'Negocios especiales'), 0.9); }),
      fila('Mano de obra (M)', function (mm) { return mill(fac(mm).labor); }),
      fila('Cumplimiento MO', function (mm, x) { var mt = meta('mo', x); return chip(mt ? fac(mm).labor / mt : null); }),
      fila('Repuestos (M)', function (mm) { return mill(fac(mm).repTotal); }),
      fila('Cumplimiento repuestos', function (mm, x) { var mt = meta('rep', x); return chip(mt ? fac(mm).repTotal / mt : null); }),
      fila('Eficiencia PDV', function (mm, x) { return chip(efic(mm, x)); }),
      fila('NPS', function (mm) { return mm.nps === null || mm.nps === undefined ? '—' : pct(mm.nps); })
    ];
    tabla('res-tabla', cab, filas);
  }

  /* PROMESA */
  function renderPromesa() {
    var k = S.mes, m = S.meses[k];
    $('pro-titulo').textContent = 'Promesa de entrega PDV Medellín · ' + mesLabel(k, true);
    var tipos = TIPOS_P.filter(function (t) { return m.promesa && m.promesa[t]; });
    chart('ch-promesa', {
      type: 'bar',
      data: { labels: RANGOS, datasets: tipos.map(function (t) {
        return { label: t, data: m.promesa[t].dist, backgroundColor: serieColor(t), borderRadius: 3 };
      }) },
      options: { scales: { x: { title: { text: 'Días en el centro de servicio' }, grid: { display: false } }, y: { beginAtZero: true, title: { text: 'Motos' } } } }
    });
    var filas = tipos.map(function (t) {
      var p = m.promesa[t];
      return { c: [esc(t)].concat(p.dist.map(function (v) { return v ? n0(v) : '<span class="legend-note">0</span>'; }))
        .concat([n0(p.total), esc(META_TXT[t]), chip(p.total ? p.cumple / p.total : null, 0.9)]) };
    });
    tabla('pro-tabla', ['Tipo'].concat(RANGOS.map(function (r) { return r + (r === '0' ? ' días' : ''); })).concat(['Total', 'Meta', 'Cumplimiento']), filas);

    var y = anio(), ks = mesesDelAnio(y).filter(function (x) { return S.meses[x]; });
    chart('ch-promesa-mes', {
      type: 'line',
      data: { labels: ks.map(function (x) { return MES_CORTO[Number(x.slice(5)) - 1]; }), datasets: TIPOS_P.map(function (t) {
        return { label: t, data: ks.map(function (x) { var r = prom(S.meses[x], t); return r === null ? null : Math.round(r * 1000) / 10; }),
          borderColor: serieColor(t), backgroundColor: serieColor(t), tension: 0.25, spanGaps: true, pointRadius: 4 };
      }) },
      options: { plugins: { tooltip: tipP }, scales: { y: { min: 0, max: 100, title: { text: '% cumplimiento' } }, x: { grid: { display: false } } } }
    });
    tabla('pro-tabla-mes', ['Tipo'].concat(ks.map(function (x) { return MES_CORTO[Number(x.slice(5)) - 1]; })), TIPOS_P.map(function (t) {
      return { c: [esc(t)].concat(ks.map(function (x) { var r = prom(S.meses[x], t); return r === null ? '—' : chip(r, 0.9); })) };
    }));
  }

  /* INGRESOS */
  function renderIngresos() {
    var y = anio(), ks = mesesDelAnio(y);
    var labs = ks.map(function (x) { return MES_CORTO[Number(x.slice(5)) - 1]; });
    function serie(fn) { return ks.map(function (x) { return S.meses[x] ? fn(ing(S.meses[x])) : null; }); }
    var sets = [
      { label: 'Free', data: serie(function (i) { return i.Free; }) },
      { label: 'Paid', data: serie(function (i) { return i.Paid; }) },
      { label: 'TCS', data: serie(function (i) { return i.TCS; }) },
      { label: 'Warranty', data: serie(function (i) { return i.gf === undefined ? i.Warranty : null; }) },
      { label: 'Garantía fábrica', data: serie(function (i) { return i.gf === undefined ? null : i.gf; }) },
      { label: 'Garantía taller', data: serie(function (i) { return i.gt === undefined ? null : i.gt; }) },
      { label: 'Negocios especiales', data: serie(function (i) { return i.neg === undefined ? null : i.neg; }) }
    ].map(function (d) { d.type = 'bar'; d.stack = 'i'; d.backgroundColor = serieColor(d.label); d.order = 2; return d; });
    sets.push({ type: 'line', label: 'Meta', data: ks.map(function (x) { return meta('ingresos', x); }), borderColor: css('--ink'),
      borderDash: [6, 4], pointRadius: 3, backgroundColor: css('--ink'), order: 1 });
    chart('ch-ingresos', { data: { labels: labs, datasets: sets },
      options: { scales: { x: { stacked: true, grid: { display: false } }, y: { stacked: true, beginAtZero: true, title: { text: 'Motos' } } } } });

    var cab = ['Mes', 'Free', 'Paid', 'TCS', 'Warranty', 'Gar. fábrica', 'Gar. taller', 'Neg. especiales', 'Total', 'Meta', 'Cumplimiento', '% Free', '% Paid', '% TCS'];
    var filas = ks.filter(function (x) { return S.meses[x]; }).map(function (x) {
      var i = ing(S.meses[x]), mt = meta('ingresos', x);
      return { c: [mesLabel(x), n0(i.Free), n0(i.Paid), n0(i.TCS), n0(i.Warranty), i.gf === undefined ? '—' : n0(i.gf), i.gt === undefined ? '—' : n0(i.gt),
        i.neg === undefined ? '—' : n0(i.neg), '<strong>' + n0(i.total) + '</strong>', n0(mt), chip(mt ? i.total / mt : null),
        pct(i.Free / i.total), pct(i.Paid / i.total), pct(i.TCS / i.total)] };
    });
    tabla('ing-tabla', cab, filas);
  }

  /* FACTURACIÓN */
  function renderFacturacion() {
    var y = anio(), ks = mesesDelAnio(y);
    var labs = ks.map(function (x) { return MES_CORTO[Number(x.slice(5)) - 1]; });
    function serie(c) { return ks.map(function (x) { return S.meses[x] ? (fac(S.meses[x])[c] || 0) / 1e6 : null; }); }
    chart('ch-fact', { type: 'bar', data: { labels: labs, datasets: [
      { label: 'Labor', data: serie('labor'), backgroundColor: css('--s-free'), stack: 'f' },
      { label: 'Other services', data: serie('other'), backgroundColor: css('--s-other'), stack: 'f' },
      { label: 'Spare parts', data: serie('spare'), backgroundColor: css('--s-paid'), stack: 'f' },
      { label: 'Spare parts TCS', data: serie('spareTCS'), backgroundColor: css('--s-tcs'), stack: 'f' }
    ] }, options: { plugins: { tooltip: tipM }, scales: { x: { stacked: true, grid: { display: false } }, y: { stacked: true, beginAtZero: true, title: { text: 'Millones de pesos' } } } } });
    var filas = ks.filter(function (x) { return S.meses[x]; }).map(function (x) {
      var f = fac(S.meses[x]);
      return { c: [mesLabel(x), mill(f.labor), mill(f.laborTCS), mill(f.other), mill(f.spare), mill(f.spareTCS), mill(f.repTotal), '<strong>' + mill(f.total) + '</strong>'] };
    });
    tabla('fact-tabla', ['Mes', 'Labor', 'Labor TCS', 'Other services', 'Spare parts', 'Spare parts TCS', 'Total repuestos', 'Total'], filas);
  }

  /* TEMO */
  function renderTemo() {
    var k = S.mes, m = S.meses[k], t = m.temo || {}, T = tmo(k);
    $('temo-titulo').textContent = 'TEMO por técnico · ' + mesLabel(k, true);
    $('temo-tiles').innerHTML =
      tile('Eficiencia PDV', pct(efic(m, k)), 'Promedio técnicos A y B', estado(efic(m, k))) +
      tile('TEMO A y B', pesos(t.temoAB), 'TMO ciudad ' + pesos(T), estado(t.temoAB ? t.temoAB / T : null)) +
      tile('TEMO técnicos C', pesos(t.temoC), 'Se reporta aparte', estado(t.temoC ? t.temoC / T : null)) +
      tile('MO total técnicos', mill((t.tecnicos || []).reduce(function (s, x) { return s + x.totalMO; }, 0)) + ' M', 'Percibida + no percibida', '');
    var tec = (t.tecnicos || []).slice().sort(function (a, b) { return (a.tipo + a.nombre).localeCompare(b.tipo + b.nombre); });
    if (!tec.length) {
      chart('ch-temo', { type: 'bar', data: { labels: [], datasets: [] } });
      $('temo-tabla').innerHTML = '<tbody><tr><td class="empty">El detalle por técnico existe desde septiembre de 2026. Para ' + esc(mesLabel(k, true)) + ' solo está el TEMO promedio del informe original.</td></tr></tbody>';
    } else {
      var conT = tec.filter(function (x) { return x.temo !== null; });
      chart('ch-temo', { data: { labels: conT.map(function (x) { return x.nombre.split(' ').slice(0, 2).join(' '); }), datasets: [
        { type: 'bar', label: 'TEMO', data: conT.map(function (x) { return Math.round(x.temo); }), order: 2, borderRadius: 3,
          backgroundColor: conT.map(function (x) { return x.tipo === 'A' ? css('--s-free') : x.tipo === 'B' ? css('--s-tcs') : css('--s-paid'); }) },
        { type: 'line', label: 'TMO ciudad', data: conT.map(function () { return T; }), borderColor: css('--bad'), borderDash: [6, 4], pointRadius: 0, order: 1 }
      ] }, options: { plugins: { tooltip: { callbacks: { label: function (c) { return c.dataset.label + ': ' + pesos(c.raw); } } } },
        scales: { x: { grid: { display: false }, ticks: { maxRotation: 60, minRotation: 40 } }, y: { beginAtZero: true, title: { text: 'Pesos por hora' } } } } });
      var filas = tec.map(function (x) {
        return { c: [esc(x.nombre), esc(x.tipo), esc(x.rol || ''), n0(x.horas), pesos(x.moPercibida), pesos(x.moNoPercibida), pesos(x.totalMO),
          x.alistamientos ? n0(x.alistamientos) : '—', x.temo === null ? '—' : pesos(x.temo), x.eficiencia === null ? '—' : chip(x.eficiencia)] };
      });
      tabla('temo-tabla', ['Técnico', 'Tipo', 'Rol del mes', 'Horas disp.', 'MO percibida', 'MO no percibida', 'Total MO', 'Alistamientos', 'TEMO', 'Eficiencia'], filas);
    }
    var y = anio(), ks = mesesDelAnio(y);
    chart('ch-efic', { data: { labels: ks.map(function (x) { return MES_CORTO[Number(x.slice(5)) - 1]; }), datasets: [
      { type: 'bar', label: 'Eficiencia', order: 2, borderRadius: 3, data: ks.map(function (x) { var e = S.meses[x] ? efic(S.meses[x], x) : null; return e === null ? null : Math.round(e * 1000) / 10; }),
        backgroundColor: ks.map(function (x) { var e = S.meses[x] ? efic(S.meses[x], x) : null; return css(e >= 1 ? '--ok' : e >= 0.9 ? '--warn' : '--bad'); }) },
      { type: 'line', label: 'Meta 100 %', data: ks.map(function () { return 100; }), borderColor: css('--ink'), borderDash: [6, 4], pointRadius: 0, order: 1 }
    ] }, options: { plugins: { tooltip: tipP }, scales: { x: { grid: { display: false } }, y: { beginAtZero: true, title: { text: '%' } } } } });
  }

  /* PRESUPUESTO */
  function renderPresupuesto() {
    var y = anio(), ks = mesesDelAnio(y);
    var labs = ks.map(function (x) { return MES_CORTO[Number(x.slice(5)) - 1]; });
    function realVsMeta(id, campo, metaTipo, nombre) {
      chart(id, { data: { labels: labs, datasets: [
        { type: 'bar', label: nombre + ' real', order: 2, borderRadius: 3, backgroundColor: css('--s-free'),
          data: ks.map(function (x) { return S.meses[x] ? (fac(S.meses[x])[campo] || 0) / 1e6 : null; }) },
        { type: 'bar', label: 'Meta', order: 3, borderRadius: 3, backgroundColor: css('--line'),
          data: ks.map(function (x) { var v = meta(metaTipo, x); return v ? v / 1e6 : null; }) },
        { type: 'line', label: '% cumplimiento', yAxisID: 'p', order: 1, borderColor: css('--ink'), backgroundColor: css('--ink'), pointRadius: 3, spanGaps: true,
          data: ks.map(function (x) { var v = meta(metaTipo, x); return S.meses[x] && v ? Math.round((fac(S.meses[x])[campo] || 0) / v * 1000) / 10 : null; }) }
      ] }, options: { plugins: { tooltip: { callbacks: { label: function (c) { return c.dataset.yAxisID === 'p' ? c.dataset.label + ': ' + nf1.format(c.raw) + ' %' : c.dataset.label + ': ' + mill(c.raw * 1e6) + ' M'; } } } },
        scales: { x: { grid: { display: false } }, y: { beginAtZero: true, title: { text: 'Millones' } }, p: { position: 'right', beginAtZero: true, grid: { display: false }, title: { text: '%' } } } } });
    }
    realVsMeta('ch-mo', 'labor', 'mo', 'MO');
    realVsMeta('ch-rep', 'repTotal', 'rep', 'Repuestos');
    var filas = ks.map(function (x) {
      var m = S.meses[x], mmo = meta('mo', x), mre = meta('rep', x), f = m ? fac(m) : null;
      var real = f ? (f.labor || 0) + (f.repTotal || 0) : null, ppto = (mmo || 0) + (mre || 0);
      return { c: [mesLabel(x), f ? mill(f.labor) : '—', mill(mmo), f ? chip(f.labor / mmo) : '—', f ? mill(f.repTotal) : '—', mill(mre),
        f ? chip(f.repTotal / mre) : '—', f ? mill(real) : '—', mill(ppto), f ? chip(real / ppto) : '—'] };
    });
    var acum = ks.filter(function (x) { return S.meses[x]; });
    if (acum.length) {
      var s = function (fn) { return acum.reduce(function (a, x) { return a + (fn(x) || 0); }, 0); };
      var rmo = s(function (x) { return fac(S.meses[x]).labor; }), pmo = s(function (x) { return meta('mo', x); });
      var rre = s(function (x) { return fac(S.meses[x]).repTotal; }), pre = s(function (x) { return meta('rep', x); });
      filas.push({ cls: 'total', c: ['Acumulado', mill(rmo), mill(pmo), chip(rmo / pmo), mill(rre), mill(pre), chip(rre / pre), mill(rmo + rre), mill(pmo + pre), chip((rmo + rre) / (pmo + pre))] });
    }
    tabla('pre-tabla', ['Mes', 'MO real', 'Meta MO', '% MO', 'Repuestos real', 'Meta repuestos', '% repuestos', 'Total real', 'Presupuesto total', '% total'], filas);

    chart('ch-tcs', { data: { labels: labs, datasets: [
      { type: 'bar', label: 'Spare parts TCS (M)', stack: 't', backgroundColor: css('--s-tcs'), order: 2, data: ks.map(function (x) { return S.meses[x] ? (fac(S.meses[x]).spareTCS || 0) / 1e6 : null; }) },
      { type: 'bar', label: 'Labor TCS (M)', stack: 't', backgroundColor: css('--s-free'), order: 2, data: ks.map(function (x) { return S.meses[x] ? (fac(S.meses[x]).laborTCS || 0) / 1e6 : null; }) },
      { type: 'line', label: 'Motos TCS', yAxisID: 'u', order: 1, borderColor: css('--ink'), backgroundColor: css('--ink'), pointRadius: 3, spanGaps: true, data: ks.map(function (x) { return S.meses[x] ? ing(S.meses[x]).TCS : null; }) }
    ] }, options: { scales: { x: { stacked: true, grid: { display: false } }, y: { stacked: true, beginAtZero: true, title: { text: 'Millones' } }, u: { position: 'right', beginAtZero: true, grid: { display: false }, title: { text: 'Motos' } } } } });
    tabla('tcs-tabla', ['Mes', 'Motos TCS', 'Spare parts TCS', 'Labor TCS', 'Total TCS', 'Repuestos sin TCS', 'Labor sin TCS'],
      ks.filter(function (x) { return S.meses[x]; }).map(function (x) {
        var f = fac(S.meses[x]);
        return { c: [mesLabel(x), n0(ing(S.meses[x]).TCS), mill(f.spareTCS), mill(f.laborTCS), mill((f.spareTCS || 0) + (f.laborTCS || 0)), mill(f.spare), mill((f.labor || 0) - (f.laborTCS || 0))] };
      }));
  }

  /* INFORME FINAL: total de los meses cargados frente al presupuesto de todo el año. */
  function renderInforme() {
    var y = anio(), todos = mesesDelAnio(y), ks = todos.filter(function (x) { return S.meses[x]; });
    var faltan = todos.filter(function (x) { return !S.meses[x]; }).map(function (x) { return MES_LARGO[Number(x.slice(5)) - 1]; });
    var completo = !faltan.length, n = ks.length;
    function suma(lista, fn) { return lista.reduce(function (a, x) { return a + (Number(fn(x)) || 0); }, 0); }
    function real(fn) { return suma(ks, function (x) { return fn(S.meses[x], x); }); }
    function razon(a, b) { return b ? a / b : null; }
    function prom_(v) { v = v.filter(function (q) { return q !== null && q !== undefined && isFinite(q); }); return v.length ? { v: v.reduce(function (a, b) { return a + b; }, 0) / v.length, n: v.length } : { v: null, n: 0 }; }
    function plata(v) { return (v < 0 ? '−' : '') + '$ ' + nf0.format(Math.abs(v)); }
    function motos(v) { return (v < 0 ? '−' : '') + nf0.format(Math.abs(v)); }
    function dif(v, f) { return '<span style="color:var(--' + (v >= 0 ? 'ok' : 'bad') + ')">' + (v > 0 ? '+' : '') + f(v) + '</span>'; }
    function b(v) { return '<strong>' + v + '</strong>'; }

    $('inf-titulo').textContent = 'Informe final ' + y;
    $('inf-nota').textContent = 'Total de ' + n + (n === 1 ? ' mes cargado' : ' meses cargados') + ' frente al presupuesto de enero a diciembre.';
    var av = $('inf-aviso'); av.classList.toggle('hidden', completo);
    av.textContent = completo ? '' : 'Informe parcial. Falta cargar: ' + faltan.join(', ') + '. El presupuesto del año ya incluye esos meses; el cumplimiento a la fecha no.';

    var mo = real(function (m) { return fac(m).labor; }), rep = real(function (m) { return fac(m).repTotal; });
    var otros = real(function (m) { return fac(m).other; }), motosT = real(function (m) { return ing(m).total; });
    function pp(tipo, lista) { return suma(lista, function (x) { return meta(tipo, x); }); }
    var A = { ing: pp('ingresos', todos), mo: pp('mo', todos), rep: pp('rep', todos) }, F = { ing: pp('ingresos', ks), mo: pp('mo', ks), rep: pp('rep', ks) };
    var facT = mo + rep, facA = A.mo + A.rep, facF = F.mo + F.rep;

    function tarjeta(t, r, p, pf, f) {
      var c = razon(r, p);
      return tile(t, pct(c), f(r) + ' de ' + f(p) + (completo ? '' : ' · a la fecha ' + chip(razon(r, pf))), completo ? estado(c) : estado(razon(r, pf)));
    }
    var M = function (v) { return mill(v) + ' M'; };
    $('inf-tiles').innerHTML = tarjeta('Facturación total', facT, facA, facF, M) + tarjeta('Mano de obra', mo, A.mo, F.mo, M) +
      tarjeta('Repuestos', rep, A.rep, F.rep, M) + tarjeta('Ingresos de motos', motosT, A.ing, F.ing, n0);

    /* 1. Totales frente al presupuesto */
    function filaP(nom, r, p, pf, f, cls) {
      var c = [esc(nom), b(f(r)), f(p), dif(r - p, f), completo ? chip(razon(r, p)) : pct(razon(r, p))];
      if (!completo) c.push(f(pf), dif(r - pf, f), chip(razon(r, pf)));
      return { cls: cls, c: c };
    }
    tabla('inf-ppto', ['Indicador', 'Total real', 'Ppto. del año', 'Diferencia', '% del año'].concat(completo ? [] : ['Ppto. a la fecha', 'Dif. a la fecha', '% a la fecha']), [
      filaP('Ingresos (motos)', motosT, A.ing, F.ing, motos),
      filaP('Mano de obra', mo, A.mo, F.mo, plata),
      filaP('Repuestos', rep, A.rep, F.rep, plata),
      filaP('Facturación (MO + repuestos)', facT, facA, facF, plata, 'total')
    ]);

    /* Facturación acumulada frente al presupuesto acumulado */
    var ar = 0, ap = 0, serR = [], serP = [], ultimo = ks[n - 1];
    todos.forEach(function (x) {
      ap += (meta('mo', x) || 0) + (meta('rep', x) || 0); serP.push(ap / 1e6);
      if (S.meses[x]) { var f = fac(S.meses[x]); ar += (f.labor || 0) + (f.repTotal || 0); }
      serR.push(x <= ultimo ? ar / 1e6 : null);
    });
    chart('ch-inf', { type: 'line', data: { labels: MES_CORTO, datasets: [
      { label: 'Facturación acumulada', data: serR, borderColor: css('--accent'), backgroundColor: css('--accent'), borderWidth: 3, pointRadius: 4 },
      { label: 'Presupuesto acumulado', data: serP, borderColor: css('--muted'), backgroundColor: css('--muted'), borderDash: [6, 4], pointRadius: 2 }
    ] }, options: { plugins: { tooltip: tipM }, scales: { x: { grid: { display: false } }, y: { beginAtZero: true, title: { text: 'Millones de pesos' } } } } });

    /* 2. Facturación por servicio */
    var moTCS = real(function (m) { return fac(m).laborTCS; }), repTCS = real(function (m) { return fac(m).spareTCS; }), todo = facT + otros;
    function filaF(nom, v, cls) { return { cls: cls, c: [esc(nom), b(plata(v)), plata(v / n), pct(razon(v, todo))] }; }
    tabla('inf-fact', ['Concepto', 'Total', 'Promedio mes', 'Participación'], [
      filaF('Mano de obra sin TCS', mo - moTCS), filaF('Mano de obra TCS', moTCS), filaF('Repuestos sin TCS', rep - repTCS), filaF('Repuestos TCS', repTCS),
      filaF('Otros servicios', otros), filaF('Total con otros servicios', todo, 'total')
    ]);

    /* 3. Ingresos por servicio */
    tabla('inf-ing', ['Servicio', 'Motos', 'Promedio mes', 'Participación'], [['Free', 'Free'], ['Paid', 'Paid'], ['TCS', 'TCS'], ['Garantías', 'Warranty'], ['Negocios especiales', 'neg'], ['Total', 'total']].map(function (s) {
      var v = real(function (m) { return ing(m)[s[1]]; });
      return { cls: s[1] === 'total' ? 'total' : '', c: [s[0], b(n0(v)), n0(v / n), pct(razon(v, motosT))] };
    }));

    /* 4. Eficiencia, TEMO, promesa y NPS */
    var ef = prom_(ks.map(function (x) { return efic(S.meses[x], x); }));
    var tab = prom_(ks.map(function (x) { return S.meses[x].temo ? S.meses[x].temo.temoAB : null; })), tc = prom_(ks.map(function (x) { return S.meses[x].temo ? S.meses[x].temo.temoC : null; }));
    var T = tmo(ks[0]), ref = (S.cfg && S.cfg.npsRef && S.cfg.npsRef[String(Number(y) - 1)]) || [];
    var conNps = ks.filter(function (x) { return S.meses[x].nps !== null && S.meses[x].nps !== undefined; });
    var np = prom_(conNps.map(function (x) { return S.meses[x].nps; })), npA = prom_(conNps.map(function (x) { return ref[Number(x.slice(5)) - 1]; }));
    function base(q) { return 'Promedio de ' + q.n + (q.n === 1 ? ' mes' : ' meses'); }
    var filas = [
      { c: ['Eficiencia del PDV', b(pct(ef.v)), '100,0 %', chip(ef.v), base(ef)] },
      { c: ['TEMO técnicos A y B', b(pesos(tab.v)), pesos(T), chip(razon(tab.v, T)), base(tab)] },
      { c: ['TEMO técnicos C', b(pesos(tc.v)), pesos(T), chip(razon(tc.v, T)), base(tc)] }
    ];
    var pc = 0, pt = 0, fp = TIPOS_P.map(function (t) {
      var c = 0, q = 0; ks.forEach(function (x) { var p = S.meses[x].promesa && S.meses[x].promesa[t]; if (p) { c += p.cumple; q += p.total; } });
      pc += c; pt += q;
      return { c: ['Promesa ' + esc(t) + ' (' + esc(META_TXT[t].toLowerCase()) + ')', b(pct(razon(c, q))), '90,0 %', chip(razon(razon(c, q), 0.9)), n0(c) + ' de ' + n0(q) + ' motos'] };
    });
    filas.push({ c: ['Promesa de entrega general', b(pct(razon(pc, pt))), '90,0 %', chip(razon(razon(pc, pt), 0.9)), n0(pc) + ' de ' + n0(pt) + ' motos'] });
    filas = filas.concat(fp);
    filas.push({ c: ['NPS', b(pct(np.v)), pct(npA.v) + ' (' + (Number(y) - 1) + ')', np.v === null || npA.v === null ? '—' : dif((np.v - npA.v) * 100, function (v) { return nf1.format(v) + ' puntos'; }), base(np) + ', mismos meses de ' + (Number(y) - 1)] });
    tabla('inf-oper', ['Indicador', 'Resultado', 'Meta o referencia', 'Cumplimiento', 'Base'], filas);

    /* 5. PYG */
    var P = {}; ['ingTot', 'cTot', 'util'].forEach(function (c) { P[c] = real(function (m) { return pyg(m)[c]; }); });
    tabla('inf-pyg', ['Concepto', 'Total', 'Promedio mes'], [
      { c: ['Ingreso total', b(plata(P.ingTot)), plata(P.ingTot / n)] }, { c: ['Costo total', b(plata(P.cTot)), plata(P.cTot / n)] },
      { cls: 'total', c: ['Utilidad bruta', plata(P.util), plata(P.util / n)] }, { c: ['Margen bruto', b(pct(razon(P.util, P.ingTot))), '—'] }
    ]);
  }

  /* PYG */
  function pyg(m) {
    var f = fac(m);
    var ingMO = f.labor || 0, ingT = f.other || 0, ingR = f.repTotal || 0, ingTot = ingMO + ingT + ingR;
    var cR = ingR * 0.55, cT = ingT * 0.75, cTot = cR + cT;
    return { ingMO: ingMO, ingT: ingT, ingR: ingR, ingTot: ingTot, cR: cR, cT: cT, cTot: cTot, util: ingTot - cTot, margen: ingTot ? (ingTot - cTot) / ingTot : null };
  }
  function renderPyg() {
    var y = anio(), ks = mesesDelAnio(y).filter(function (x) { return S.meses[x]; });
    chart('ch-pyg', { type: 'bar', data: { labels: ks.map(function (x) { return MES_CORTO[Number(x.slice(5)) - 1]; }), datasets: [
      { label: 'Ingreso total', data: ks.map(function (x) { return pyg(S.meses[x]).ingTot / 1e6; }), backgroundColor: css('--line'), borderRadius: 3 },
      { label: 'Utilidad bruta', data: ks.map(function (x) { return pyg(S.meses[x]).util / 1e6; }), backgroundColor: css('--ok'), borderRadius: 3 }
    ] }, options: { plugins: { tooltip: tipM }, scales: { x: { grid: { display: false } }, y: { beginAtZero: true, title: { text: 'Millones' } } } } });
    var conceptos = [
      ['Ingresos por mano de obra', 'ingMO'], ['Ingresos por terceros', 'ingT'], ['Venta de repuestos', 'ingR'], ['INGRESO TOTAL', 'ingTot', 'total'],
      ['Costo repuestos (55 %)', 'cR'], ['Costo terceros (75 %)', 'cT'], ['TOTAL COSTO', 'cTot', 'total'], ['UTILIDAD BRUTA', 'util', 'total']];
    var filas = conceptos.map(function (c) {
      return { cls: c[2] || '', c: [c[0]].concat(ks.map(function (x) { return mill(pyg(S.meses[x])[c[1]]); })) };
    });
    filas.push({ c: ['Margen bruto'].concat(ks.map(function (x) { return pct(pyg(S.meses[x]).margen); })) });
    tabla('pyg-tabla', ['Millones de pesos'].concat(ks.map(function (x) { return MES_CORTO[Number(x.slice(5)) - 1]; })), filas);
  }

  /* NPS */
  function renderNps() {
    var y = anio(), ks = mesesDelAnio(y), ref = (S.cfg && S.cfg.npsRef && S.cfg.npsRef[String(Number(y) - 1)]) || [];
    chart('ch-nps', { type: 'line', data: { labels: MES_CORTO, datasets: [
      { label: String(Number(y) - 1), data: ref.map(function (v) { return v === null ? null : Math.round(v * 1000) / 10; }), borderColor: css('--muted'), backgroundColor: css('--muted'), borderDash: [5, 4], pointRadius: 3 },
      { label: y, data: ks.map(function (x) { var m = S.meses[x]; return m && m.nps !== null && m.nps !== undefined ? Math.round(m.nps * 1000) / 10 : null; }), borderColor: css('--accent'), backgroundColor: css('--accent'), pointRadius: 4, spanGaps: true }
    ] }, options: { plugins: { tooltip: tipP }, scales: { x: { grid: { display: false } }, y: { min: 0, max: 100, title: { text: '%' } } } } });
    var h = '<thead><tr><th>Mes</th><th class="n">' + (Number(y) - 1) + '</th><th class="n">' + y + ' (%)</th></tr></thead><tbody>';
    ks.forEach(function (x, i) {
      var m = S.meses[x];
      var val = m && m.nps !== null && m.nps !== undefined ? (Math.round(m.nps * 1000) / 10) : '';
      h += '<tr><td>' + MES_LARGO[i] + '</td><td class="n">' + pct(ref[i]) + '</td><td class="n">' +
        (m ? '<input type="number" step="0.1" min="-100" max="100" data-nps="' + x + '" value="' + val + '" aria-label="NPS ' + MES_LARGO[i] + '" style="width:100px"' + (S.puedeEscribir ? '' : ' disabled') + '>' : '<span class="legend-note">Mes sin cargar</span>') + '</td></tr>';
    });
    $('nps-tabla').innerHTML = h + '</tbody>';
  }
  async function guardarNps() {
    var inputs = document.querySelectorAll('input[data-nps]');
    $('nps-msg').textContent = 'Guardando…';
    try {
      for (var i = 0; i < inputs.length; i++) {
        var k = inputs[i].dataset.nps, raw = inputs[i].value.trim();
        var v = raw === '' ? null : Number(raw.replace(',', '.')) / 100;
        var actual = S.meses[k] ? S.meses[k].nps : null;
        if ((actual === undefined ? null : actual) === v) continue;
        await almacen.actualizarNps(k, v);
      }
      $('nps-msg').textContent = 'NPS guardado.';
    } catch (e) { $('nps-msg').textContent = 'No se pudo guardar: ' + (e.message || e.code); }
  }

  /* ---------- CARGAR MES ---------- */
  var ARCH = ['pdv', 'det', 'fst', 'horas', 'alist']; // las del tablero; 'com' (base de comisión) va aparte
  function prepararCarga() {
    if (!$('c-mes').value) {
      var ks = Object.keys(S.meses).sort(), ult = ks[ks.length - 1];
      var d = ult ? new Date(Number(ult.slice(0, 4)), Number(ult.slice(5, 7)), 1) : new Date();
      $('c-mes').value = d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
    }
    if (!S.puedeEscribir) $('calc-msg').textContent = 'Puedes ver el tablero, pero no tienes permiso para cargar meses.';
  }
  function archivosListos() { return ARCH.every(function (a) { return $('f-' + a).files.length; }); }
  function puedeCalcular() { return !!$('f-com').files.length || (archivosListos() && S.puedeEscribir); }
  function leerLibro(file) {
    return file.arrayBuffer().then(function (buf) { return XLSX.read(buf, { type: 'array', cellDates: true }); });
  }
  function filas(wb, hoja) { return XLSX.utils.sheet_to_json(wb.Sheets[hoja || wb.SheetNames[0]], { header: 1, raw: true, defval: null }); }

  async function calcular() {
    var mes = $('c-mes').value;
    if (!mes) { $('calc-msg').textContent = 'Elige el mes que vas a cargar.'; return; }
    if (!S.cfg) { $('calc-msg').textContent = 'Faltan los ajustes (metas y personal). Revisa la pestaña Ajustes.'; return; }
    $('calc-msg').textContent = 'Leyendo archivos…';
    $('prev-panel').classList.add('hidden'); $('com-msg').classList.add('hidden'); S.preview = null;
    var libros = {}, todos = ARCH.concat('com');
    try {
      for (var i = 0; i < todos.length; i++) { var f = $('f-' + todos[i]).files[0]; if (f) libros[todos[i]] = await leerLibro(f); }
    } catch (e) { $('calc-msg').textContent = 'No se pudo leer un archivo: ' + e.message; return; }
    pasarAComision(mes, libros);
    if (!archivosListos()) { $('calc-msg').textContent = 'Solo se calculó la comisión. Los indicadores del mes necesitan las bases 1 a 5.'; return; }
    try {
      var hojaH = KPI.hojaDelMes(libros.horas.SheetNames, mes);
      if (!hojaH) throw new Error('El archivo de horas no tiene una hoja llamada "' + MES_LARGO[Number(mes.slice(5)) - 1] + '". Hojas encontradas: ' + libros.horas.SheetNames.join(', ') + '.');
      var npsRaw = $('c-nps').value.trim();
      var res = KPI.calcularMes({
        pdv: filas(libros.pdv), detalle: filas(libros.det), fst: filas(libros.fst), horas: filas(libros.horas, hojaH), alist: filas(libros.alist),
        nps: npsRaw === '' ? null : Number(npsRaw.replace(',', '.')) / 100
      }, { tmo: tmo(mes), listado: (S.cfg.listado || []) });
      res.mes = mes;
      S.preview = res;
      mostrarPreview(res, hojaH);
      $('calc-msg').textContent = '';
    } catch (e) {
      $('calc-msg').textContent = 'No se pudo calcular: ' + e.message;
    }
  }

  /* La pestaña Comisiones usa las mismas bases; no se vuelven a subir allá. */
  function pasarAComision(mes, libros) {
    var b = $('com-msg'), cls = 'ok', t;
    try {
      var r = KPIComisionUI.recibir(ctxComision, mes, libros);
      if (r.falta.length) { cls = libros.com ? 'bad' : ''; t = 'Comisión de ' + mesLabel(mes, true) + ': falta ' + r.falta.join(' y ') + '.'; }
      else t = 'La comisión de ' + mesLabel(mes, true) + ' está lista.' + (r.avisos.length ? ' ' + r.avisos.join(' ') : '');
      b.innerHTML = esc(t) + (r.falta.length ? '' : ' <a href="#comision">Ver Comisiones</a>');
    } catch (e) { cls = 'bad'; b.textContent = 'No se pudo preparar la comisión: ' + e.message + (/\.$/.test(e.message) ? '' : '.'); }
    b.className = 'banner ' + cls;
  }

  function mostrarPreview(r, hojaH) {
    var k = r.mes, avisos = [], c = r.control;
    $('prev-titulo').textContent = 'Resultado de ' + mesLabel(k, true) + ' (aún sin guardar)';
    if (c.mesDetectado && c.mesDetectado !== k) avisos.push(['bad', 'La base PDV tiene órdenes de ' + mesLabel(c.mesDetectado, true) + ', pero elegiste ' + mesLabel(k, true) + '. Revisa el mes o el archivo.']);
    Object.keys(c.sinMapear || {}).forEach(function (s) { avisos.push(['warn', 'Hay ' + c.sinMapear[s] + ' órdenes con el servicio "' + s + '", que no está en la equivalencia. No se contaron.']); });
    var exc = Object.keys(c.excluidosFST || {}).filter(function (n) { return Math.abs(c.excluidosFST[n]) >= 1000; });
    if (exc.length) avisos.push(['', 'Fuera de la operación (no se cuentan en MO ni other services): ' + exc.map(function (n) { return esc(n) + ' (' + mill(c.excluidosFST[n]) + ' M)'; }).join(', ') + '. Si alguien es de tu equipo, agrégalo en Ajustes y vuelve a calcular.']);
    (c.sinHoras || []).forEach(function (p) { avisos.push(['warn', (p.nombre ? esc(p.nombre) : 'Líneas sin técnico') + ' tiene ' + mill(p.totalMO) + ' M de MO pero no está en la hoja de horas, así que no entra en el TEMO.']); });
    var tecSinMO = r.temo.tecnicos.filter(function (t) { return t.horas > 0 && t.totalMO === 0 && !t.alistamientos; });
    if (tecSinMO.length) avisos.push(['', 'Con horas pero sin mano de obra en el detalle: ' + tecSinMO.map(function (t) { return esc(t.nombre); }).join(', ') + '.']);
    avisos.push(['ok', 'Leídas ' + n0(c.ordenes) + ' órdenes, ' + n0(c.lineasDetalle) + ' líneas del detalle y la hoja de horas "' + esc(hojaH) + '".']);
    $('prev-avisos').innerHTML = avisos.map(function (a) { return '<div class="banner ' + a[0] + '">' + a[1] + '</div>'; }).join('');
    var i = ing(r), f = fac(r), mi = meta('ingresos', k), mmo = meta('mo', k), mre = meta('rep', k);
    $('prev-tiles').innerHTML =
      tile('Ingresos', n0(i.total), 'Meta ' + n0(mi) + ' · ' + chip(mi ? i.total / mi : null), estado(mi ? i.total / mi : null)) +
      tile('Mano de obra', mill(f.labor) + ' M', 'Meta ' + mill(mmo) + ' M · ' + chip(mmo ? f.labor / mmo : null), estado(mmo ? f.labor / mmo : null)) +
      tile('Repuestos', mill(f.repTotal) + ' M', 'Meta ' + mill(mre) + ' M · ' + chip(mre ? f.repTotal / mre : null), estado(mre ? f.repTotal / mre : null)) +
      tile('Eficiencia PDV', pct(r.temo.eficiencia), 'TEMO A y B ' + pesos(r.temo.temoAB), estado(r.temo.eficiencia));
    tabla('prev-tabla', ['Promesa (entregadas)', 'Motos', 'Cumplen', 'Cumplimiento'], TIPOS_P.map(function (t) {
      var p = r.promesa[t]; return { c: [esc(t), n0(p.total), n0(p.cumple), chip(p.total ? p.cumple / p.total : null, 0.9)] };
    }).concat([{ cls: 'total', c: ['Other services', '', '', mill(f.other) + ' M'] }, { c: ['Labor TCS / Spare parts TCS', '', '', mill(f.laborTCS) + ' M / ' + mill(f.spareTCS) + ' M'] }]));
    $('prev-confirm').classList.add('hidden');
    $('save-msg').textContent = '';
    $('btn-guardar').disabled = !S.puedeEscribir;
    $('prev-panel').classList.remove('hidden');
  }

  async function guardar(forzar) {
    var r = S.preview; if (!r) return;
    if (S.meses[r.mes] && !forzar) {
      $('prev-confirm-txt').textContent = 'Ya hay datos guardados de ' + mesLabel(r.mes, true) + '. ¿Quieres reemplazarlos con este cálculo?';
      $('prev-confirm').classList.remove('hidden');
      return;
    }
    $('prev-confirm').classList.add('hidden');
    $('btn-guardar').disabled = true;
    $('save-msg').textContent = 'Guardando…';
    try {
      var doc = JSON.parse(JSON.stringify(r));
      if (doc.nps === null && S.meses[r.mes] && S.meses[r.mes].nps !== undefined) doc.nps = S.meses[r.mes].nps;
      doc.guardado = new Date().toISOString();
      await almacen.guardarMes(r.mes, doc);
      $('save-msg').textContent = 'Guardado. ' + mesLabel(r.mes, true) + ' ya aparece en todas las pestañas.';
      S.mes = r.mes; llenarSelectorMes();
    } catch (e) {
      $('save-msg').textContent = e && e.code === 'quota_exceeded' ? 'El almacenamiento del tablero está lleno.' : 'No se pudo guardar: ' + (e.message || e.code);
    }
    $('btn-guardar').disabled = !S.puedeEscribir;
  }

  /* ---------- COMISIONES (comision.js y comision-ui.js) ---------- */
  var nf2 = new Intl.NumberFormat('es-CO', { maximumFractionDigits: 2 });
  var ctxComision = { S: S, esc: esc, n0: n0, n2: function (v) { return nf2.format(v); }, pct: pct, pesos: pesos, mesLabel: mesLabel, tile: tile, tabla: tabla,
    meta: meta, ing: ing, filas: filas, leerLibro: leerLibro, guardarArchivo: guardarArchivo };

  /* ---------- AJUSTES ---------- */
  function renderAjustes() {
    if (!S.cfg) { $('aj-msg').textContent = S.cargado ? 'No hay ajustes guardados todavía.' : 'Cargando…'; }
    var cfg = S.cfg || { metas: {}, tmo: {}, listado: [] };
    var anios = Object.keys(cfg.metas || {});
    var sig = String(Number(anios.length ? anios.sort().slice(-1)[0] : '2026') + 1);
    if (anios.indexOf(sig) < 0) anios.push(sig);
    var sel = $('a-anio'), prev = sel.value || anio();
    sel.innerHTML = anios.sort().map(function (a) { return '<option' + (a === prev ? ' selected' : '') + '>' + a + '</option>'; }).join('');
    pintarMetas();
    if (document.activeElement !== $('a-listado')) {
      $('a-listado').value = (cfg.listado || []).map(function (p) { return p.cedula + '; ' + p.nombre + '; ' + p.cargo; }).join('\n');
    }
    ['btn-ajustes', 'a-listado', 'a-tmo'].forEach(function (id) { $(id).disabled = !S.puedeEscribir; });
  }
  function pintarMetas() {
    var y = $('a-anio').value, cfg = S.cfg || { metas: {}, tmo: {} };
    var m = (cfg.metas || {})[y] || { ingresos: [], mo: [], rep: [] };
    $('a-tmo').value = (cfg.tmo || {})[y] || (cfg.tmo || {})['2026'] || '';
    var h = '<thead><tr><th>Meta</th>' + MES_CORTO.map(function (x) { return '<th class="n">' + x + '</th>'; }).join('') + '</tr></thead><tbody>';
    [['ingresos', 'Ingresos (motos)'], ['mo', 'Mano de obra ($)'], ['rep', 'Repuestos ($)']].forEach(function (r) {
      h += '<tr><td>' + r[1] + '</td>' + MES_CORTO.map(function (x, i) {
        var v = (m[r[0]] || [])[i];
        return '<td><input type="number" data-meta="' + r[0] + '" data-i="' + i + '" value="' + (v === null || v === undefined ? '' : v) + '" aria-label="' + r[1] + ' ' + x + '"' + (S.puedeEscribir ? '' : ' disabled') + '></td>';
      }).join('') + '</tr>';
    });
    $('metas-tabla').innerHTML = h + '</tbody>';
  }
  async function guardarAjustes() {
    var y = $('a-anio').value;
    var cfg = JSON.parse(JSON.stringify(S.cfg || { metas: {}, tmo: {}, listado: [], npsRef: {} }));
    cfg.metas = cfg.metas || {}; cfg.tmo = cfg.tmo || {};
    var m = { ingresos: [], mo: [], rep: [] };
    document.querySelectorAll('input[data-meta]').forEach(function (inp) {
      m[inp.dataset.meta][Number(inp.dataset.i)] = inp.value === '' ? null : Number(inp.value);
    });
    cfg.metas[y] = m;
    if ($('a-tmo').value) cfg.tmo[y] = Number($('a-tmo').value);
    var errores = [], listado = [];
    $('a-listado').value.split('\n').forEach(function (l, i) {
      if (!l.trim()) return;
      var p = l.split(/[;\t]/).map(function (s) { return s.trim(); });
      var ced = (p[0] || '').replace(/\D/g, '');
      if (!ced || !p[1]) { errores.push('línea ' + (i + 1)); return; }
      listado.push({ cedula: ced, nombre: p[1], cargo: p[2] || '' });
    });
    if (errores.length) { $('aj-msg').textContent = 'Revisa el formato (cédula; nombre; cargo) en: ' + errores.join(', ') + '.'; return; }
    cfg.listado = listado;
    cfg.actualizado = new Date().toISOString();
    $('aj-msg').textContent = 'Guardando…';
    try { await almacen.guardarConfig(cfg); $('aj-msg').textContent = 'Ajustes guardados. Los meses ya cargados no cambian; vuelve a cargar un mes si quieres recalcularlo con el listado nuevo.'; }
    catch (e) { $('aj-msg').textContent = 'No se pudo guardar: ' + (e.message || e.code); }
  }

  /* ---------- EXCEL ---------- */
  /* Descarga el informe con el mismo formato del Excel oficial (plantilla/KPI_PDV_<año>.xlsx):
     mismas hojas, fórmulas y gráficos, con los meses calculados desde las bases. */
  async function descargarExcel() {
    var y = anio(), btn = $('btn-excel');
    if (typeof JSZip === 'undefined' || typeof KPIPlantilla === 'undefined') { banner('No cargó la librería para armar el Excel. Se descarga la versión resumida.', 'bad'); return descargarExcelSimple(); }
    var buf;
    try {
      var r = await fetch('plantilla/KPI_PDV_' + y + '.xlsx', { cache: 'no-cache' });
      if (!r.ok) throw new Error('sin plantilla');
      buf = await r.arrayBuffer();
    } catch (e) {
      banner('No hay plantilla de Excel para ' + y + '. Se descarga la versión resumida.', 'bad');
      return descargarExcelSimple();
    }
    btn.disabled = true; var txt = btn.textContent; btn.textContent = 'Armando Excel…';
    try {
      var zip = await JSZip.loadAsync(buf);
      var listado = {}; ((S.cfg && S.cfg.listado) || []).forEach(function (p) { listado[String(p.cedula)] = p.nombre; });
      var meses = {}; mesesDelAnio(y).forEach(function (k) { if (S.meses[k]) meses[k] = S.meses[k]; });
      var res = await KPIPlantilla.llenar(zip, {
        anio: y, meses: meses, tmo: tmo,
        nombre: function (ced, nom) { var l = listado[String(ced)] || ''; return l.length > (nom || '').length ? l : nom; }
      });
      var out = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
      await guardarArchivo('KPI_PDV_' + y + '.xlsx', out);
      if (res.avisos.length) banner('Excel descargado. Revisa: ' + res.avisos.join(' '), 'bad');
    } catch (e) {
      banner('No se pudo armar el Excel (' + (e.message || e) + ').', 'bad');
    } finally { btn.disabled = false; btn.textContent = txt; }
  }

  /* Versión resumida (una tabla por indicador), por si falta la plantilla. */
  async function descargarExcelSimple() {
    var y = anio(), ks = mesesDelAnio(y).filter(function (x) { return S.meses[x]; });
    var wb = XLSX.utils.book_new();
    function hoja(nombre, aoa, anchos) {
      var ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!cols'] = (anchos || []).map(function (w) { return { wch: w }; });
      XLSX.utils.book_append_sheet(wb, ws, nombre);
    }
    var cabM = ks.map(function (x) { return MES_CORTO[Number(x.slice(5)) - 1]; });
    // Resumen
    var R = [['Indicadores KPI · Centro de Servicio PDV Medellín · ' + y], [], ['Indicador'].concat(cabM)];
    function fr(nom, fn) { R.push([nom].concat(ks.map(function (x) { var v = fn(S.meses[x], x); return v === null || v === undefined || !isFinite(v) ? null : v; }))); }
    fr('Cumplimiento facturación total', function (m, x) { var f = fac(m); return ((f.labor || 0) + (f.repTotal || 0)) / ((meta('mo', x) || 0) + (meta('rep', x) || 0)); });
    fr('Ingresos (motos)', function (m) { return ing(m).total; });
    fr('Meta ingresos', function (m, x) { return meta('ingresos', x); });
    fr('Cumplimiento ingresos', function (m, x) { return ing(m).total / meta('ingresos', x); });
    TIPOS_P.forEach(function (t) { fr('Promesa ' + t, function (m) { return prom(m, t); }); });
    fr('Mano de obra', function (m) { return fac(m).labor; });
    fr('Meta MO', function (m, x) { return meta('mo', x); });
    fr('Cumplimiento MO', function (m, x) { return fac(m).labor / meta('mo', x); });
    fr('Repuestos', function (m) { return fac(m).repTotal; });
    fr('Meta repuestos', function (m, x) { return meta('rep', x); });
    fr('Cumplimiento repuestos', function (m, x) { return fac(m).repTotal / meta('rep', x); });
    fr('Eficiencia PDV', function (m, x) { return efic(m, x); });
    fr('NPS', function (m) { return m.nps; });
    hoja('Resumen', R, [28].concat(ks.map(function () { return 14; })));
    // Promesa
    var P = [['Promesa de entrega (solo motos entregadas)']];
    ks.forEach(function (x) {
      var m = S.meses[x]; P.push([], [mesLabel(x, true)], ['Tipo'].concat(RANGOS).concat(['Total', 'Cumplen', 'Cumplimiento', 'Meta']));
      TIPOS_P.forEach(function (t) { var p = m.promesa && m.promesa[t]; if (p) P.push([t].concat(p.dist).concat([p.total, p.cumple, p.total ? p.cumple / p.total : null, META_TXT[t]])); });
    });
    hoja('Promesa', P, [22]);
    // Ingresos
    var I = [['Mes', 'Free', 'Paid', 'TCS', 'Warranty', 'Garantía fábrica', 'Garantía taller', 'Negocios especiales', 'Total', 'Meta', 'Cumplimiento']];
    ks.forEach(function (x) { var i = ing(S.meses[x]), mt = meta('ingresos', x); I.push([mesLabel(x), i.Free, i.Paid, i.TCS, i.Warranty, i.gf === undefined ? null : i.gf, i.gt === undefined ? null : i.gt, i.neg === undefined ? null : i.neg, i.total, mt, mt ? i.total / mt : null]); });
    hoja('Ingresos', I, [12, 8, 8, 8, 10, 16, 15, 18, 8, 8, 13]);
    // Facturación
    var F = [['Mes', 'Labor', 'Labor TCS', 'Other services', 'Spare parts', 'Spare parts TCS', 'Total repuestos', 'Total']];
    ks.forEach(function (x) { var f = fac(S.meses[x]); F.push([mesLabel(x), f.labor, f.laborTCS, f.other, f.spare, f.spareTCS, f.repTotal, f.total]); });
    hoja('Facturación', F, [12, 14, 14, 14, 14, 14, 14, 14]);
    // Presupuesto
    var B = [['Mes', 'MO real', 'Meta MO', '% MO', 'Repuestos real', 'Meta repuestos', '% repuestos']];
    ks.forEach(function (x) { var f = fac(S.meses[x]); B.push([mesLabel(x), f.labor, meta('mo', x), f.labor / meta('mo', x), f.repTotal, meta('rep', x), f.repTotal / meta('rep', x)]); });
    hoja('Presupuesto', B, [12, 14, 14, 8, 14, 14, 10]);
    // TEMO
    var Te = [['Mes', 'TEMO A y B', 'TEMO C', 'TMO ciudad', 'Eficiencia PDV']];
    ks.forEach(function (x) { var t = S.meses[x].temo || {}; Te.push([mesLabel(x), t.temoAB || null, t.temoC || null, tmo(x), efic(S.meses[x], x)]); });
    ks.forEach(function (x) {
      var tec = (S.meses[x].temo || {}).tecnicos; if (!tec || !tec.length) return;
      Te.push([], ['Técnicos · ' + mesLabel(x, true)], ['Técnico', 'Tipo', 'Rol', 'Horas disp.', 'MO percibida', 'MO no percibida', 'Total MO', 'Alistamientos', 'TEMO', 'Eficiencia']);
      tec.forEach(function (t) { Te.push([t.nombre, t.tipo, t.rol, t.horas, t.moPercibida, t.moNoPercibida, t.totalMO, t.alistamientos, t.temo, t.eficiencia]); });
    });
    hoja('TEMO', Te, [32, 12, 12, 12, 14, 15, 14, 13, 12, 11]);
    // PYG
    var G = [['Concepto'].concat(cabM)];
    [['Ingresos por mano de obra', 'ingMO'], ['Ingresos por terceros', 'ingT'], ['Venta de repuestos', 'ingR'], ['INGRESO TOTAL', 'ingTot'], ['Costo repuestos (55 %)', 'cR'], ['Costo terceros (75 %)', 'cT'], ['TOTAL COSTO', 'cTot'], ['UTILIDAD BRUTA', 'util'], ['Margen bruto', 'margen']]
      .forEach(function (c) { G.push([c[0]].concat(ks.map(function (x) { return pyg(S.meses[x])[c[1]]; }))); });
    hoja('PYG', G, [26].concat(ks.map(function () { return 14; })));
    // NPS
    var ref = (S.cfg && S.cfg.npsRef && S.cfg.npsRef[String(Number(y) - 1)]) || [];
    var N = [['Mes', String(Number(y) - 1), y]];
    mesesDelAnio(y).forEach(function (x, i) { var m = S.meses[x]; N.push([MES_LARGO[i], ref[i] === undefined ? null : ref[i], m && m.nps !== undefined ? m.nps : null]); });
    hoja('NPS', N, [12, 10, 10]);
    var buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    await guardarArchivo('KPI_PDV_' + y + '.xlsx', buf);
  }

  /* ---------- selector de mes ---------- */
  function llenarSelectorMes() {
    var ks = Object.keys(S.meses).sort();
    if (!S.mes || !S.meses[S.mes]) S.mes = ks[ks.length - 1] || null;
    $('sel-mes').innerHTML = ks.slice().reverse().map(function (k) {
      return '<option value="' + k + '"' + (k === S.mes ? ' selected' : '') + '>' + mesLabel(k, true) + (S.meses[k].fuente === 'historico' ? ' (histórico)' : '') + '</option>';
    }).join('') || '<option>Sin meses</option>';
    $('btn-excel').disabled = !ks.length;
  }

  /* ---------- arranque ---------- */
  async function iniciar() {
    window.addEventListener('hashchange', mostrar);
    $('sel-mes').addEventListener('change', function () { S.mes = this.value; render(); });
    ARCH.concat('com').forEach(function (a) {
      $('f-' + a).addEventListener('change', function () {
        var f = this.files[0];
        $('d-' + a).classList.toggle('ready', !!f);
        $('d-' + a).querySelector('.fname').textContent = f ? f.name : '';
        $('btn-calc').disabled = !puedeCalcular();
      });
    });
    $('btn-calc').addEventListener('click', calcular);
    $('btn-guardar').addEventListener('click', function () { guardar(false); });
    $('btn-reemplazar').addEventListener('click', function () { guardar(true); });
    $('btn-cancelar').addEventListener('click', function () { $('prev-confirm').classList.add('hidden'); });
    $('btn-nps').addEventListener('click', guardarNps);
    $('btn-ajustes').addEventListener('click', guardarAjustes);
    $('a-anio').addEventListener('change', pintarMetas);
    $('btn-excel').addEventListener('click', descargarExcel);
    var tema = function () { if (S.cargado) render(); };
    window.matchMedia('(prefers-color-scheme: dark)').addEventListener('change', tema);
    new MutationObserver(tema).observe(document.documentElement, { attributes: true, attributeFilter: ['data-theme'] });
    mostrar();
    banner('Cargando datos del tablero…', '');
    if (typeof Chart === 'undefined' || typeof XLSX === 'undefined') banner('No cargaron las librerías de gráficos o de Excel. Revisa tu conexión y vuelve a abrir el tablero.', 'bad');

    if (MODO === 'sheets') { await iniciarSheets(); return; }
    if (MODO === 'ninguno') { banner('Falta configurar la conexión con Google Sheets: pega la URL del Apps Script en config.js.', 'bad'); return; }
    S.db = await claude.use('db');
    if (!S.db) { banner('No se pudo conectar con el almacenamiento del tablero. Inicia sesión en claude.ai y vuelve a abrirlo.', 'bad'); return; }
    S.user = await claude.use('user');
    if (S.user) { var c = await S.user.can('data.write'); S.puedeEscribir = c !== false; }
    var timer = setTimeout(function () { if (!S.cargado) banner('Los datos están tardando en llegar. Si no aparecen, revisa tu conexión.', ''); }, 10000);
    var listos = { cfg: false, meses: false };
    function quizaListo() {
      if (listos.cfg && listos.meses) {
        clearTimeout(timer);
        S.cargado = true;
        llenarSelectorMes();
        banner(Object.keys(S.meses).length ? '' : 'Todavía no hay meses cargados. Ve a "Cargar mes".', '');
        render();
      }
    }
    S.db.doc('kpi/config').onSnapshot(function (snap) {
      S.cfg = snap.exists ? snap.data() : null; listos.cfg = true;
      if (S.cargado) render(); else quizaListo();
    }, function (e) { banner('No se pudo leer la configuración (' + e.code + ').', 'bad'); });
    S.db.collection('meses').onSnapshot(function (q) {
      var m = {}; q.docs.forEach(function (d) { m[d.id] = d.data(); });
      S.meses = m; listos.meses = true;
      if (S.cargado) { llenarSelectorMes(); render(); } else quizaListo();
    }, function (e) { banner('No se pudieron leer los meses (' + e.code + ').', 'bad'); });
  }

  async function iniciarSheets() {
    try {
      var vals = await sheetsLeerTodo();
      S.cfg = vals.config || null;
      S.meses = {};
      Object.keys(vals).forEach(function (k) { if (k.indexOf('mes:') === 0) S.meses[k.slice(4)] = vals[k]; });
      S.cargado = true;
      llenarSelectorMes();
      if (!S.cfg && !Object.keys(S.meses).length) { ofrecerDatosIniciales(); return; }
      banner(Object.keys(S.meses).length ? '' : 'Todavía no hay meses cargados. Ve a "Cargar mes".', '');
      render();
    } catch (e) {
      banner('No se pudo leer la información de Google Sheets (' + e.message + '). Revisa tu conexión y recarga la página.', 'bad');
    }
  }
  function ofrecerDatosIniciales() {
    var b = $('banner');
    b.className = 'banner';
    b.innerHTML = 'La hoja de Google Sheets está vacía. <button class="btn primary" type="button" id="btn-inicial">Cargar metas, personal y los meses de enero a octubre de 2026</button> <span id="ini-msg" class="legend-note"></span>';
    $('btn-inicial').addEventListener('click', async function () {
      this.disabled = true;
      try {
        var res = await fetch('datos-iniciales.json', { cache: 'no-store' });
        var ini = await res.json();
        var claves = Object.keys(ini);
        for (var i = 0; i < claves.length; i++) {
          $('ini-msg').textContent = 'Guardando ' + (i + 1) + ' de ' + claves.length + '…';
          await sheetsGuardar(claves[i], ini[claves[i]]);
        }
        $('ini-msg').textContent = 'Listo.';
        await iniciarSheets();
      } catch (e) { $('ini-msg').textContent = 'No se pudo: ' + e.message; this.disabled = false; }
    });
  }
  iniciar();
})();
