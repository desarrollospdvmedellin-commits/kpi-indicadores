/* Pestaña Comisiones. Las comisiones por persona NO se envían a Google Sheets (la página y su API son públicas):
   se calculan en este navegador y salen en el Excel. Categorías, formación y valores quedan en localStorage. */
(function () {
  'use strict';
  var K = window.KPIComision, X = null, CLAVE = 'kpi-comision-v1';
  var $ = function (id) { return document.getElementById(id); };
  var ARCH = ['bd', 'alist', 'pdv', 'horas', 'personal'];
  var P = leerLocal();                       // {esquemas:{año}, personas:{ced}, recepcion:{ced:bool}}
  var C = null, montado = false;             // cálculo en pantalla

  function leerLocal() {
    var d = {}; try { d = JSON.parse(localStorage.getItem(CLAVE)) || {}; } catch (e) { d = {}; }
    d.esquemas = d.esquemas || {}; d.personas = d.personas || {}; d.recepcion = d.recepcion || {}; return d;
  }
  function guardarLocal() { try { localStorage.setItem(CLAVE, JSON.stringify(P)); } catch (e) { /* sin almacenamiento: dura mientras la página esté abierta */ } }
  function copia(o) { return JSON.parse(JSON.stringify(o)); }

  function esquema(y) {
    if (P.esquemas[y]) return P.esquemas[y];
    var ant = Object.keys(P.esquemas).filter(function (a) { return a < y; }).sort().pop();
    return copia(ant ? P.esquemas[ant] : K.ESQUEMA);
  }
  function personas() {
    var out = {};
    ((X.S.cfg && X.S.cfg.listado) || []).forEach(function (p) { out[String(p.cedula)] = { cedula: String(p.cedula), nombre: p.nombre, cargo: p.cargo, cat: '', form: 'ambas' }; });
    Object.keys(P.personas).forEach(function (c) {
      var q = P.personas[c];
      if (out[c]) { out[c].cat = q.cat || ''; out[c].form = q.form || 'ambas'; }
      else out[c] = { cedula: c, nombre: q.nombre || c, cargo: q.cargo || '', cat: q.cat || '', form: q.form || 'ambas' };
    });
    return out;
  }
  function recordar(c, campo, v) {
    var p = personas()[c] || { nombre: c, cargo: '' };
    P.personas[c] = Object.assign({ nombre: p.nombre, cargo: p.cargo, cat: p.cat, form: p.form }, P.personas[c]);
    P.personas[c][campo] = v; guardarLocal();
  }
  function es(p, cargo) { return K.norm(p.cargo).indexOf(cargo) >= 0; }

  /* ---------- lectura ---------- */
  function hojaQueSirve(wb, tipo) {
    for (var i = 0; i < wb.SheetNames.length; i++) {
      var r = X.filas(wb, wb.SheetNames[i]); if (K.sirve(tipo, r)) return r;
    }
    return X.filas(wb);
  }
  async function calcular() {
    var mes = $('k-mes').value, msg = $('k-msg');
    if (!mes) { msg.textContent = 'Elige el mes.'; return; }
    msg.textContent = 'Leyendo archivos…'; $('k-btn').disabled = true;
    try {
      var wb = {}, leidos = [];
      for (var i = 0; i < ARCH.length; i++) {
        var f = $('kf-' + ARCH[i]).files[0]; if (!f) continue;
        var clave = f.name + '|' + f.size + '|' + f.lastModified, ya = leidos.filter(function (l) { return l[0] === clave; })[0];
        wb[ARCH[i]] = ya ? ya[1] : await X.leerLibro(f); if (!ya) leidos.push([clave, wb[ARCH[i]]]);
      }
      var E = esquema(mes.slice(0, 4)), avisos = [], G = X.S.meses[mes];
      var lp = null;
      if (wb.personal) lp = hojaQueSirve(wb.personal, 'personal');
      else wb.bd.SheetNames.some(function (n) { var r = X.filas(wb.bd, n); if (K.sirve('personal', r)) { lp = r; return true; } return false; });
      if (lp) {
        var imp = K.leerPersonal(lp, E.tarifas);
        imp.personas.forEach(function (p) { P.personas[p.cedula] = { nombre: p.nombre, cargo: p.cargo, cat: p.cat, form: p.form }; });
        guardarLocal(); imp.avisos.forEach(function (a) { avisos.push(['warn', a]); });
      }
      var per = personas(), bd = K.leerBD(hojaQueSirve(wb.bd, 'bd')), al = K.leerAlist(hojaQueSirve(wb.alist, 'alist'));
      if (!bd.lineas) throw new Error('la base de comisión no tiene líneas con Tipo = Recurso');
      [['La base de comisión', bd.mes], ['El Service Item List', al.mes]].forEach(function (a) {
        if (a[1] && a[1] !== mes) avisos.push(['bad', a[0] + ' tiene datos de ' + X.mesLabel(a[1], true) + ', pero elegiste ' + X.mesLabel(mes, true) + '.']);
      });
      var total = 0, part = {}, fuera = [];
      Object.keys(al.por).forEach(function (c) { if (per[c]) { total += al.por[c]; part[c] = 0; } else fuera.push(c + ' (' + al.por[c] + ')'); });
      if (fuera.length) avisos.push(['warn', 'Alistamientos de cédulas que no están en el personal y no se contaron: ' + fuera.join(', ') + '.']);
      if (al.sinAlistador) avisos.push(['warn', al.sinAlistador + ' motos no tienen alistador y no se contaron.']);

      var ret = null, disp = {}, ingresos = null;
      if (wb.pdv) {
        var filasPDV = hojaQueSirve(wb.pdv, 'pdv');
        ret = K.leerRetorno(filasPDV, Object.keys(per).map(function (c) { return per[c]; }).filter(function (p) { return es(p, 'TECNICO'); }));
        var base = window.KPI.procesarPDV(filasPDV); ingresos = base.ingresos.total;
        if (base.mesDetectado && base.mesDetectado !== mes) avisos.push(['bad', 'La base PDV tiene órdenes de ' + X.mesLabel(base.mesDetectado, true) + '.']);
        if (ret.sinAsignar.length) avisos.push(['warn', 'No se pudo identificar en la base PDV a: ' + ret.sinAsignar.join(', ') + '. Escribe el retorno a mano.']);
      } else {
        if (G) ingresos = X.ing(G).total;
        avisos.push(['warn', 'Sin la base PDV no se calcula el retorno. Súbela o escribe el retorno de cada técnico; mientras esté vacío no hay descuento.']);
      }
      var hh = null;
      if (wb.horas) {
        var hoja = window.KPI.hojaDelMes(wb.horas.SheetNames, mes);
        if (!hoja) throw new Error('el archivo de horas no tiene la hoja del mes');
        hh = window.KPI.procesarHoras(X.filas(wb.horas, hoja));
      } else if (G && G.temo && G.temo.tecnicos) hh = G.temo.tecnicos;
      (hh || []).forEach(function (t) { disp[t.cedula] = t.horas; });

      C = { mes: mes, E: E, avisos: avisos, bd: bd, alistTotal: total, alistPor: al.por, part: part, ret: {}, retMan: {}, disp: disp, obs: {}, atr: [null, null],
        ingresos: ingresos, meta: X.meta('ingresos', mes), retPDV: ret && ret.total ? ret.retornos / ret.total : null, retDet: ret };
      if (ret) Object.keys(ret.por).forEach(function (c) { var r = ret.por[c]; C.ret[c] = r.ordenes ? r.retornos / r.ordenes : 0; });
      repartir(); pintar(); msg.textContent = '';
    } catch (e) { msg.textContent = 'No se pudo calcular: ' + e.message + (/\.$/.test(e.message) ? '' : '.'); }
    listos();
  }
  function repartir() { var c = Object.keys(C.part); c.forEach(function (x) { C.part[x] = 100 / c.length; }); }

  function datos() {
    var per = personas(), ids = {}, rd = (C.retDet && C.retDet.por) || {};
    Object.keys(C.bd.horas).concat(Object.keys(C.part)).forEach(function (c) { ids[c] = true; });
    var tec = Object.keys(ids).map(function (c) {
      var p = per[c] || { cedula: c, nombre: c + ' (no está en el personal)', cat: '' };
      return { cedula: c, nombre: p.nombre, cat: p.cat, horasBD: C.bd.horas[c] || 0, retorno: C.ret[c] === undefined ? null : C.ret[c], disponibles: C.disp[c] || null, obs: C.obs[c] || '',
        ordenes: rd[c] ? rd[c].ordenes : null, retornos: rd[c] ? rd[c].retornos : null, retManual: !!C.retMan[c] };
    }).sort(function (a, b) { return b.horasBD - a.horasBD; });
    var L = Object.keys(per).map(function (c) { return per[c]; });
    return { mes: C.mes, E: C.E, tecnicos: tec, alistTotal: C.alistTotal, participacion: C.part, ingresos: C.ingresos, metaIngresos: C.meta, atributos: C.atr, retornoPDV: C.retPDV,
      recepcion: L.filter(function (p) { return es(p, 'RECEPCION') ? P.recepcion[p.cedula] !== false : P.recepcion[C.mes + '|' + p.cedula] === true; }),
      supervisores: L.filter(function (p) { return es(p, 'SUPERVISOR'); }) };
  }

  /* ---------- pantalla ---------- */
  function inp(attrs, v, etiqueta, w) {
    return '<input type="number" step="any" ' + attrs + ' value="' + (v === null || v === undefined ? '' : Math.round(v * 100) / 100) + '" aria-label="' + X.esc(etiqueta) + '" style="width:' + (w || 90) + 'px;text-align:right">';
  }
  function sel(attrs, ops, v, etiqueta) {
    return '<select ' + attrs + ' aria-label="' + X.esc(etiqueta) + '">' + ops.map(function (o) { return '<option value="' + o[0] + '"' + (o[0] === v ? ' selected' : '') + '>' + X.esc(o[1]) + '</option>'; }).join('') + '</select>';
  }
  function opcionesPersonal(sin) {
    var per = personas();
    return [['', 'Elegir persona…']].concat(Object.keys(per).filter(function (c) { return !sin[c]; }).map(function (c) { return [c, per[c].nombre]; }).sort(function (a, b) { return a[1].localeCompare(b[1]); }));
  }
  function out(k) { return '<span data-out="' + k + '"></span>'; }

  function pintar() {
    var d = datos(), per = personas();
    $('k-res').classList.remove('hidden');
    $('k-titulo').textContent = 'Técnicos · ' + X.mesLabel(C.mes, true);
    X.tabla('k-tec', ['Técnico', 'Categoría', 'Horas', 'Horas alist.', 'Total horas', 'Valor hora', 'Retorno', 'Comisión', 'Horas disp.', 'Eficiencia', 'Observaciones'], d.tecnicos.map(function (t) {
      var c = t.cedula;
      return { c: [X.esc(t.nombre), sel('data-cat="' + c + '"', [['', 'Sin categoría']].concat(K.CATEGORIAS.map(function (x) { return [x, x]; })), t.cat, 'Categoría de ' + t.nombre),
        X.n2(t.horasBD), out('ha' + c), out('ht' + c), out('v' + c), out('r' + c),
        '<strong>' + out('t' + c) + '</strong>', inp('data-disp="' + c + '" min="0"', t.disponibles, 'Horas disponibles de ' + t.nombre, 80), out('e' + c),
        '<input type="text" data-obs="' + c + '" value="' + X.esc(t.obs) + '" aria-label="Observaciones de ' + X.esc(t.nombre) + '" style="width:120px">'] };
    }).concat([{ cls: 'total', c: ['Total', '', '', out('sha'), out('sht'), '', '', out('st'), out('sd'), out('se'), ''] }]));

    X.tabla('k-ret', ['Técnico', 'Órdenes', 'Garantías del centro de servicio', 'Retorno %', 'Máximo', 'Resultado', 'Descuento'], d.tecnicos.map(function (t) {
      var c = t.cedula;
      return { c: [X.esc(t.nombre), t.ordenes === null ? '—' : X.n0(t.ordenes), t.retornos === null ? '—' : X.n0(t.retornos),
        inp('data-ret="' + c + '" min="0"', t.retorno === null ? null : t.retorno * 100, 'Retorno de ' + t.nombre, 80), out('rm'), '<span data-estado="' + c + '"></span>', out('dr' + c)] };
    }));
    $('k-alist-txt').textContent = X.n0(C.alistTotal) + ' motos alistadas × ' + String(C.E.horasAlist).replace('.', ',') + ' h = ' + X.n2(C.alistTotal * C.E.horasAlist) + ' horas para repartir.';
    X.tabla('k-alist', ['Alistador', 'Motos en la base', 'Participación', 'Horas', ''], Object.keys(C.part).map(function (c) {
      var n = (per[c] || {}).nombre || c;
      return { c: [X.esc(n), X.n0(C.alistPor[c] || 0), X.pct(C.part[c] / 100), out('pa' + c), '<button class="btn" type="button" data-quitar-al="' + c + '">Quitar</button>'] };
    }));
    $('k-add-al').innerHTML = opcionesPersonal(C.part).map(function (o) { return '<option value="' + o[0] + '">' + X.esc(o[1]) + '</option>'; }).join('');

    var enRec = {}; d.recepcion.forEach(function (p) { enRec[p.cedula] = true; });
    X.tabla('k-rec', ['Recepcionista', 'Formación', 'Base', 'Descuento', 'Comisión', ''], d.recepcion.map(function (p) {
      var c = p.cedula;
      return { c: [X.esc(p.nombre), sel('data-form="' + c + '"', [['ambas', K.FORMACION.ambas], ['una', K.FORMACION.una]], p.form, 'Formación de ' + p.nombre), out('rb' + c), out('rd' + c), '<strong>' + out('rt' + c) + '</strong>',
        '<button class="btn" type="button" data-quitar-rec="' + c + '">Quitar</button>'] };
    }));
    $('k-add-rec').innerHTML = opcionesPersonal(enRec).map(function (o) { return '<option value="' + o[0] + '">' + X.esc(o[1]) + '</option>'; }).join('');
    $('k-ing').value = C.ingresos || ''; $('k-meta').value = C.meta || ''; $('k-atr0').value = C.atr[0] === null ? '' : C.atr[0]; $('k-atr1').value = C.atr[1] === null ? '' : C.atr[1];
    $('k-retpdv').value = C.retPDV === null ? '' : Math.round(C.retPDV * 1e4) / 100;
    X.tabla('k-sup', ['Supervisor', 'Utilización MO', 'Por utilización', 'Retorno', 'Por retorno', 'Comisión'], d.supervisores.map(function (p) {
      var c = p.cedula; return { c: [X.esc(p.nombre), out('su'), out('sv' + c), out('sr'), out('sw' + c), '<strong>' + out('sx' + c) + '</strong>'] };
    }));
    actualizar();
  }

  function actualizar() {
    var d = datos(), R = K.calcular(d), o = {}, av = C.avisos.slice(), pe = X.pesos;
    R.tecnicos.forEach(function (t) {
      var c = t.cedula; o['ha' + c] = t.horasAlist ? X.n2(t.horasAlist) : '—'; o['ht' + c] = X.n2(t.horas); o['v' + c] = pe(t.valor); o['t' + c] = pe(t.total); o['e' + c] = X.pct(t.eficiencia);
      o['pa' + c] = X.n2(t.horasAlist); o['r' + c] = X.pct(t.retorno); o['dr' + c] = t.castigo ? '−' + X.pct(C.E.retDesc) : '—';
    });
    o.rm = X.pct(C.E.retMax); o.sha = X.n2(R.tecnicos.reduce(function (s, t) { return s + t.horasAlist; }, 0)); o.sht = X.n2(R.totalHoras); o.st = pe(R.totales.tecnicos); o.sd = X.n0(R.totalDisponibles); o.se = X.pct(R.utilizacion);
    R.recepcion.forEach(function (p) { var c = p.cedula; o['rb' + c] = pe(p.base); o['rd' + c] = p.fallas ? '−' + X.pct(p.fallas * C.E.atrDesc) : '—'; o['rt' + c] = pe(p.total); });
    o.su = X.pct(R.utilizacion); o.sr = C.retPDV === null ? '—' : X.pct(C.retPDV);
    R.supervisores.forEach(function (p) { var c = p.cedula; o['sv' + c] = pe(p.util); o['sw' + c] = pe(p.ret); o['sx' + c] = pe(p.total); });
    document.querySelectorAll('#v-comision [data-out]').forEach(function (e) { e.textContent = o[e.dataset.out] === undefined ? '—' : o[e.dataset.out]; });

    R.tecnicos.forEach(function (t) {
      var e = document.querySelector('[data-estado="' + t.cedula + '"]'), s = t.retorno === null;
      e.className = 'chip ' + (s ? 'muted' : t.castigo ? 'bad' : 'ok'); e.textContent = s ? 'Sin datos' : t.castigo ? 'Supera el máximo' : 'Cumple';
    });
    var sinCat = R.tecnicos.filter(function (t) { return !t.cat && t.horas > C.E.horasInicio; }), sum = 0;
    Object.keys(C.part).forEach(function (c) { sum += C.part[c]; });
    var sinOrd = R.tecnicos.filter(function (t) { return t.retorno === null && t.total > 0; });
    if (C.retDet && sinOrd.length) av.push(['', 'Sin órdenes en la base PDV, así que no tienen retorno que verificar: ' + sinOrd.map(function (t) { return t.nombre; }).join(', ') + '.']);
    if (sinCat.length) av.push(['bad', 'Falta la categoría de: ' + sinCat.map(function (t) { return t.nombre; }).join(', ') + '. Su comisión no está en el total.']);
    if (C.alistTotal && Math.abs(sum - 100) > 0.05) av.push(['bad', 'Hay motos alistadas, pero ningún alistador en la lista. Agrega a quienes alistaron.']);
    if (R.faltanDisponibles) av.push(['warn', 'Faltan horas disponibles de algún técnico. Sin ellas no se calcula la comisión del supervisor.']);
    if (R.cumplimiento === null) av.push(['warn', 'Faltan los ingresos del mes o la meta para calcular recepción.']);
    if (C.atr[0] === null || C.atr[1] === null) av.push(['warn', 'Escribe las calificaciones de los dos atributos de servicio. Vacías no generan descuento.']);
    var cast = R.tecnicos.filter(function (t) { return t.castigo; });
    if (cast.length) av.push(['warn', 'Con descuento por retorno mayor a ' + X.pct(C.E.retMax) + ': ' + cast.map(function (t) { return t.nombre; }).join(', ') + '.']);
    var dobles = R.recepcion.filter(function (p) { return R.tecnicos.some(function (t) { return t.cedula === p.cedula && t.total > 0; }); });
    if (dobles.length) av.push(['warn', 'Recibe comisión como técnico y como recepcionista: ' + dobles.map(function (p) { return p.nombre; }).join(', ') + '. Confirma que sea correcto.']);
    if (C.retPDV > C.E.supRetMin && C.retPDV < 0.06) av.push(['warn', 'El retorno del supervisor está entre 5 % y 6 %. El esquema no define ese rango; se paga el valor medio.']);
    $('k-avisos').innerHTML = av.map(function (a) { return '<div class="banner ' + a[0] + '">' + X.esc(a[1]) + '</div>'; }).join('');
    $('k-cumpl').textContent = 'Cumplimiento: ' + X.pct(R.cumplimiento);
    $('k-tiles').innerHTML = X.tile('Total comisión', pe(R.totales.total), X.mesLabel(C.mes, true), '') + X.tile('Técnicos', pe(R.totales.tecnicos), R.tecnicos.filter(function (t) { return t.total > 0; }).length + ' con comisión', '') +
      X.tile('Recepción', pe(R.totales.recepcion), R.recepcion.length + ' personas', '') + X.tile('Supervisor', pe(R.totales.supervisores), 'Utilización ' + X.pct(R.utilizacion), '');
    C.R = R; C.d = d;
  }

  function cargarExcelJS() {
    if (window.ExcelJS) return Promise.resolve(window.ExcelJS);
    return new Promise(function (ok, mal) {
      var s = document.createElement('script'); s.src = 'lib/exceljs.min.js';
      s.onload = function () { ok(window.ExcelJS); }; s.onerror = function () { s.remove(); mal(new Error('no cargó la librería de Excel; revisa tu conexión')); }; document.head.appendChild(s);
    });
  }
  async function descargar() {
    var b = $('k-xls'), m = $('k-xls-msg'); b.disabled = true; m.textContent = 'Armando Excel…';
    try {
      var J = await cargarExcelJS(); actualizar();
      var wb = K.excel(J, C.d, C.R, personas(), X.mesLabel(C.mes, true));
      await X.guardarArchivo('Comision_' + C.mes + '.xlsx', await wb.xlsx.writeBuffer()); m.textContent = '';
    } catch (e) { m.textContent = 'No se pudo descargar: ' + e.message + '.'; }
    b.disabled = false;
  }

  /* ---------- valores del esquema ---------- */
  var CAMPOS = [['YTA PLATA', 'Hora YTA Plata ($)', 't'], ['YTA BRONCE', 'Hora YTA Bronce ($)', 't'], ['YTA BASICO', 'Hora YTA Básico ($)', 't'], ['horasInicio', 'Horas desde las que se paga'], ['horasAlist', 'Horas por alistamiento'],
    ['retMax', 'Retorno máximo técnico (%)', 'p'], ['retDesc', 'Descuento por retorno (%)', 'p'],
    ['recAmbasMin', 'Recepción marca y técnica, 85 % ($)'], ['recAmbasMax', 'Recepción marca y técnica, 100 % ($)'], ['recUnaMin', 'Recepción una formación, 85 % ($)'], ['recUnaMax', 'Recepción una formación, 100 % ($)'],
    ['atrMin', 'Atributo de servicio mínimo'], ['atrDesc', 'Descuento por atributo (%)', 'p'], ['supMedio', 'Supervisor, nivel medio ($)'], ['supAlto', 'Supervisor, nivel alto ($)']];
  function pintarEsquema() {
    var y = ($('k-mes').value || '2026').slice(0, 4), E = esquema(y);
    $('k-esq-y').textContent = y;
    $('k-esq').innerHTML = CAMPOS.map(function (c) {
      var v = c[2] === 't' ? E.tarifas[c[0]] : c[2] === 'p' ? E[c[0]] * 100 : E[c[0]];
      return '<label style="display:grid;gap:4px"><span class="legend-note">' + c[1] + '</span>' + inp('data-esq="' + c[0] + '" data-t="' + (c[2] || '') + '" min="0"', v, c[1], 140) + '</label>';
    }).join('');
  }
  function guardarEsquema() {
    var y = $('k-esq-y').textContent, E = copia(esquema(y)), mal = false;
    document.querySelectorAll('[data-esq]').forEach(function (i) {
      if (i.value === '' || !(Number(i.value) >= 0)) { mal = true; return; }
      var v = Number(i.value), k = i.dataset.esq, t = i.dataset.t; if (t === 't') E.tarifas[k] = v; else E[k] = t === 'p' ? v / 100 : v;
    });
    if (mal) { $('k-esq-msg').textContent = 'Hay valores vacíos.'; return; }
    P.esquemas[y] = E; guardarLocal(); $('k-esq-msg').textContent = 'Valores de ' + y + ' guardados en este navegador.';
    if (C && C.mes.slice(0, 4) === y) { C.E = E; pintar(); }
  }

  function listos() { $('k-btn').disabled = !($('kf-bd').files.length && $('kf-alist').files.length); }
  function valor(i, div) { return i.value === '' ? null : Number(i.value) / (div || 1); }
  function montar() {
    montado = true;
    ARCH.forEach(function (a) {
      $('kf-' + a).addEventListener('change', function () {
        var f = this.files[0]; $('kd-' + a).classList.toggle('ready', !!f); $('kd-' + a).querySelector('.fname').textContent = f ? f.name : ''; listos();
      });
    });
    $('k-btn').addEventListener('click', calcular); $('k-xls').addEventListener('click', descargar); $('k-esq-btn').addEventListener('click', guardarEsquema);
    $('k-mes').addEventListener('change', pintarEsquema);
    $('k-res').addEventListener('change', function (ev) {
      var i = ev.target, s = i.dataset;
      if (s.cat !== undefined) recordar(s.cat, 'cat', i.value);
      else if (s.form !== undefined) recordar(s.form, 'form', i.value);
      else if (s.ret !== undefined) { var r = valor(i, 100); C.retMan[s.ret] = true; if (r === null) delete C.ret[s.ret]; else C.ret[s.ret] = r; }
      else if (s.disp !== undefined) C.disp[s.disp] = valor(i);
      else if (s.obs !== undefined) C.obs[s.obs] = i.value;
      else if (i.id === 'k-ing') C.ingresos = valor(i);
      else if (i.id === 'k-meta') C.meta = valor(i);
      else if (i.id === 'k-atr0') C.atr[0] = valor(i);
      else if (i.id === 'k-atr1') C.atr[1] = valor(i);
      else if (i.id === 'k-retpdv') C.retPDV = valor(i, 100);
      else if (i.id === 'k-add-al' && i.value) { C.part[i.value] = 0; repartir(); pintar(); return; }
      else if (i.id === 'k-add-rec' && i.value) { if (es(personas()[i.value], 'RECEPCION')) delete P.recepcion[i.value]; else P.recepcion[C.mes + '|' + i.value] = true; // el apoyo a recepción vale solo para ese mes
         guardarLocal(); pintar(); return; }
      actualizar();
    });
    $('k-res').addEventListener('click', function (ev) {
      var b = ev.target.closest('button'); if (!b) return;
      if (b.dataset.quitarAl) { delete C.part[b.dataset.quitarAl]; repartir(); pintar(); }
      if (b.dataset.quitarRec) { if (es(personas()[b.dataset.quitarRec], 'RECEPCION')) P.recepcion[b.dataset.quitarRec] = false; else delete P.recepcion[C.mes + '|' + b.dataset.quitarRec]; guardarLocal(); pintar(); }
    });
  }
  window.KPIComisionUI = { render: function (ctx) {
    X = ctx;
    if (!montado) montar();
    if (!$('k-mes').value && ctx.S.mes) $('k-mes').value = ctx.S.mes;
    if (!$('k-esq').children.length) pintarEsquema();
  } };
})();
