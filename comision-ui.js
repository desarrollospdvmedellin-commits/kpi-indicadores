/* Pestaña Comisiones. Las comisiones por persona NO se envían a Google Sheets (la página y su API son públicas):
   se calculan en este navegador y salen en el Excel. Categorías, formación y valores quedan en localStorage. */
(function () {
  'use strict';
  var K = window.KPIComision, X = null, CLAVE = 'kpi-comision-v1';
  var $ = function (id) { return document.getElementById(id); };
  var P = leerLocal();                       // {esquemas:{año}, personas:{ced}, recepcion:{ced:bool}, meses:{mes}}
  var C = null, montado = false;             // cálculo en pantalla

  function leerLocal() {
    var d = {}; try { d = JSON.parse(localStorage.getItem(CLAVE)) || {}; } catch (e) { d = {}; }
    d.esquemas = d.esquemas || {}; d.personas = d.personas || {}; d.recepcion = d.recepcion || {}; d.meses = d.meses || {}; return d;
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

  /* ---------- bases: llegan de "Cargar mes" ----------
     P.meses[mes].ins = resumen de cada base; .man = lo que se corrige a mano en esta pestaña. */
  function delMes(mes) { var m = P.meses[mes] = P.meses[mes] || {}; m.ins = m.ins || {}; m.man = m.man || {}; return m; }
  function hojaCon(wb, tipo) {
    for (var i = 0; i < wb.SheetNames.length; i++) {
      var r = X.filas(wb, wb.SheetNames[i]); if (K.sirve(tipo, r)) return r;
    }
    return null;
  }
  function hojaQueSirve(wb, tipo) { return hojaCon(wb, tipo) || X.filas(wb); }
  /* todo = false: solo llena lo que falta, para no borrar lo que se cambió en la tabla. */
  function importarPersonal(filas, y, todo) {
    var imp = K.leerPersonal(filas, esquema(y).tarifas), n = 0;
    imp.personas.forEach(function (p) {
      var q = P.personas[p.cedula];
      if (!q || todo) { P.personas[p.cedula] = { nombre: p.nombre, cargo: p.cargo, cat: p.cat, form: p.form }; n++; }
      else if (!q.cat && p.cat) { q.cat = p.cat; n++; }
    });
    guardarLocal(); return { n: n, avisos: imp.avisos };
  }
  /* libros: los que se subieron en "Cargar mes" (com, alist, pdv, horas); los que falten no se tocan. */
  function recibir(ctx, mes, libros) {
    X = ctx;
    var ins = {}, avisos = [];
    if (libros.com) {
      ins.bd = K.leerBD(hojaQueSirve(libros.com, 'bd'));
      if (!ins.bd.lineas) throw new Error('la base de comisión no tiene líneas con Tipo = Recurso');
      var lp = hojaCon(libros.com, 'personal');
      if (lp) avisos = importarPersonal(lp, mes.slice(0, 4), false).avisos;
    }
    if (libros.alist) ins.al = K.leerAlist(hojaQueSirve(libros.alist, 'alist'));
    if (libros.pdv) {
      var f = hojaQueSirve(libros.pdv, 'pdv'), per = personas(), base = window.KPI.procesarPDV(f);
      ins.ret = K.leerRetorno(f, Object.keys(per).map(function (c) { return per[c]; }).filter(function (p) { return es(p, 'TECNICO'); }));
      ins.ret.ingresos = base.ingresos.total; ins.ret.mes = base.mesDetectado;
    }
    if (libros.horas) {
      var hoja = window.KPI.hojaDelMes(libros.horas.SheetNames, mes);
      if (!hoja) throw new Error('el archivo de horas no tiene la hoja del mes');
      ins.horas = window.KPI.procesarHoras(X.filas(libros.horas, hoja)).map(function (t) { return { cedula: t.cedula, horas: t.horas }; });
    }
    var m = delMes(mes);
    Object.keys(ins).forEach(function (k) { m.ins[k] = ins[k]; });
    if (ins.al) delete m.man.al;
    if (ins.ret) ['ret', 'ingresos', 'retPDV'].forEach(function (k) { delete m.man[k]; });
    if (ins.horas) delete m.man.disp;
    guardarLocal(); $('k-mes').value = mes;
    return { falta: faltantes(mes), avisos: avisos };
  }
  function temoGuardado(mes) { var G = X.S.meses[mes]; return G && G.temo && G.temo.tecnicos && G.temo.tecnicos.length ? G.temo.tecnicos : null; }
  function faltantes(mes) {
    var ins = (P.meses[mes] || {}).ins || {}, f = [];
    if (!ins.bd) f.push('Base de datos de comisión');
    if (!ins.al && !temoGuardado(mes)) f.push('Service Item List IY');
    return f;
  }

  function construir() {
    var mes = $('k-mes').value; C = null;
    $('k-res').classList.add('hidden'); $('k-falta').classList.remove('hidden');
    if (!mes) { $('k-falta-txt').textContent = 'Elige el mes de la comisión.'; return; }
    var f = faltantes(mes);
    if (f.length) { $('k-falta-txt').textContent = 'Para calcular la comisión de ' + X.mesLabel(mes, true) + ' falta: ' + f.join(' y ') + '.'; return; }
    $('k-falta').classList.add('hidden');
    var m = delMes(mes), ins = m.ins, man = m.man, G = X.S.meses[mes], temo = temoGuardado(mes), per = personas(), avisos = [], al = ins.al;
    if (!al) {
      al = { por: {}, sinAlistador: 0, mes: null };
      temo.forEach(function (t) { if (t.alistamientos) al.por[t.cedula] = t.alistamientos; });
      avisos.push(['warn', 'Los alistamientos salen del mes guardado, que solo incluye a quienes están en la hoja de horas. Si alguien más alistó, sube el Service Item List IY en "Cargar mes".']);
    }
    [['La base de comisión', ins.bd.mes], ['El Service Item List', al.mes], ['La base PDV', ins.ret && ins.ret.mes]].forEach(function (a) {
      if (a[1] && a[1] !== mes) avisos.push(['bad', a[0] + ' tiene datos de ' + X.mesLabel(a[1], true) + ', pero el mes es ' + X.mesLabel(mes, true) + '.']);
    });
    var total = 0, part = {}, fuera = [];
    Object.keys(al.por).forEach(function (c) { if (per[c]) { total += al.por[c]; part[c] = 0; } else fuera.push(c + ' (' + al.por[c] + ')'); });
    if (fuera.length) avisos.push(['warn', 'Alistamientos de cédulas que no están en el personal y no se contaron: ' + fuera.join(', ') + '.']);
    if (al.sinAlistador) avisos.push(['warn', al.sinAlistador + ' motos no tienen alistador y no se contaron.']);
    if (man.al) { part = {}; man.al.forEach(function (c) { part[c] = 0; }); }

    var ret = ins.ret || null, retPDV = null, ingresos = null, disp = {};
    if (ret) {
      ingresos = ret.ingresos; retPDV = ret.total ? ret.retornos / ret.total : null;
      if (ret.sinAsignar.length) avisos.push(['warn', 'No se pudo identificar en la base PDV a: ' + ret.sinAsignar.join(', ') + '. Escribe el retorno a mano.']);
    } else {
      if (G) {
        ingresos = X.ing(G).total;
        if (G.control && G.control.ordenes && G.ingresos && G.ingresos['Garantía taller'] !== undefined) retPDV = G.ingresos['Garantía taller'] / G.control.ordenes;
      }
      avisos.push(['warn', 'Falta el retorno por técnico: sube la base PDV en "Cargar mes" o escríbelo a mano. Mientras esté vacío no hay descuento.']);
    }
    (ins.horas || temo || []).forEach(function (t) { disp[t.cedula] = t.horas; });

    C = { mes: mes, E: esquema(mes.slice(0, 4)), avisos: avisos, bd: ins.bd, alistTotal: total, alistPor: al.por, part: part, ret: {}, retMan: {}, disp: Object.assign(disp, man.disp), obs: man.obs || {}, atr: man.atr || [null, null],
      ingresos: 'ingresos' in man ? man.ingresos : ingresos, meta: 'meta' in man ? man.meta : X.meta('ingresos', mes), retPDV: 'retPDV' in man ? man.retPDV : retPDV, retDet: ret };
    if (ret) Object.keys(ret.por).forEach(function (c) { var r = ret.por[c]; C.ret[c] = r.ordenes ? r.retornos / r.ordenes : 0; });
    Object.keys(man.ret || {}).forEach(function (c) { C.retMan[c] = true; if (man.ret[c] === null) delete C.ret[c]; else C.ret[c] = man.ret[c]; });
    repartir(); pintar();
  }
  function aMano(campo, v, ced) {
    var man = delMes(C.mes).man;
    if (ced === undefined) man[campo] = v; else { man[campo] = man[campo] || {}; man[campo][ced] = v; }
    guardarLocal();
  }

  /* ---------- categorías del personal ---------- */
  function pintarPersonal() {
    var per = personas(), E = esquema(($('k-mes').value || '2026').slice(0, 4)), rol = function (p) { return es(p, 'TECNICO') ? 0 : es(p, 'RECEPCION') ? 1 : 2; };
    var L = Object.keys(per).map(function (c) { return per[c]; }).filter(function (p) { return rol(p) < 2 || p.cat; })
      .sort(function (a, b) { return rol(a) - rol(b) || a.nombre.localeCompare(b.nombre); });
    X.tabla('k-per', ['Persona', 'Cédula', 'Cargo', 'Categoría', 'Valor hora', 'Formación'], L.map(function (p) {
      var c = p.cedula, r = rol(p) === 1;
      return { c: [X.esc(p.nombre), X.esc(c), X.esc(p.cargo), r ? '—' : selCat(p), r ? '—' : X.pesos(p.cat ? E.tarifas[p.cat] : null), r ? selForm(p) : '—'] };
    }));
    var sin = L.filter(function (p) { return rol(p) === 0 && !p.cat; }).length;
    $('k-per-n').textContent = sin ? sin + (sin === 1 ? ' técnico sin categoría' : ' técnicos sin categoría') : 'Completas';
    $('k-per-n').className = 'chip ' + (sin ? 'warn' : 'ok');
  }
  function selCat(p) { return sel('data-cat="' + p.cedula + '"', [['', 'Sin categoría']].concat(K.CATEGORIAS.map(function (x) { return [x, x]; })), p.cat, 'Categoría de ' + p.nombre); }
  function selForm(p) { return sel('data-form="' + p.cedula + '"', [['ambas', K.FORMACION.ambas], ['una', K.FORMACION.una]], p.form, 'Formación de ' + p.nombre); }
  async function traerPersonal() {
    var i = $('k-per-f'), f = i.files[0], m = $('k-per-msg'); if (!f) return;
    m.textContent = 'Leyendo…';
    try {
      var filas = hojaCon(await X.leerLibro(f), 'personal');
      if (!filas) throw new Error('ninguna hoja tiene las columnas CEDULA, NOMBRE, CARGO, CURSO y VALOR');
      var r = importarPersonal(filas, ($('k-mes').value || '2026').slice(0, 4), true);
      m.textContent = r.n + ' personas actualizadas. ' + r.avisos.join(' ');
      pintarPersonal(); construir();
    } catch (e) { m.textContent = 'No se pudo leer: ' + e.message + '.'; }
    i.value = '';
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
      return { c: [X.esc(t.nombre), selCat(t),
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
      return { c: [X.esc(p.nombre), selForm(p), out('rb' + c), out('rd' + c), '<strong>' + out('rt' + c) + '</strong>',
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
    pintarPersonal();
  }

  function valor(i, div) { return i.value === '' ? null : Number(i.value) / (div || 1); }
  function cambioPersona(i) { // sirve para la tabla de categorías y para la de resultados
    var s = i.dataset;
    if (s.cat !== undefined) recordar(s.cat, 'cat', i.value); else if (s.form !== undefined) recordar(s.form, 'form', i.value); else return false;
    pintarPersonal(); if (C) pintar(); return true;
  }
  function montar() {
    montado = true;
    $('k-xls').addEventListener('click', descargar); $('k-esq-btn').addEventListener('click', guardarEsquema);
    $('k-mes').addEventListener('change', function () { pintarEsquema(); pintarPersonal(); construir(); });
    $('k-per').addEventListener('change', function (ev) { if (cambioPersona(ev.target)) $('k-per-msg').textContent = 'Guardado.'; });
    $('k-per-btn').addEventListener('click', function () { $('k-per-f').click(); });
    $('k-per-f').addEventListener('change', traerPersonal);
    $('k-res').addEventListener('change', function (ev) {
      var i = ev.target, s = i.dataset, v;
      if (cambioPersona(i)) return;
      if (s.ret !== undefined) { v = valor(i, 100); C.retMan[s.ret] = true; if (v === null) delete C.ret[s.ret]; else C.ret[s.ret] = v; aMano('ret', v, s.ret); }
      else if (s.disp !== undefined) aMano('disp', C.disp[s.disp] = valor(i), s.disp);
      else if (s.obs !== undefined) aMano('obs', C.obs[s.obs] = i.value, s.obs);
      else if (i.id === 'k-ing') aMano('ingresos', C.ingresos = valor(i));
      else if (i.id === 'k-meta') aMano('meta', C.meta = valor(i));
      else if (i.id === 'k-atr0' || i.id === 'k-atr1') { C.atr[i.id === 'k-atr0' ? 0 : 1] = valor(i); aMano('atr', C.atr); }
      else if (i.id === 'k-retpdv') aMano('retPDV', C.retPDV = valor(i, 100));
      else if (i.id === 'k-add-al' && i.value) { C.part[i.value] = 0; alistadores(); return; }
      else if (i.id === 'k-add-rec' && i.value) { if (es(personas()[i.value], 'RECEPCION')) delete P.recepcion[i.value]; else P.recepcion[C.mes + '|' + i.value] = true; // el apoyo a recepción vale solo para ese mes
         guardarLocal(); pintar(); return; }
      actualizar();
    });
    $('k-res').addEventListener('click', function (ev) {
      var b = ev.target.closest('button'); if (!b) return;
      if (b.dataset.quitarAl) { delete C.part[b.dataset.quitarAl]; alistadores(); }
      if (b.dataset.quitarRec) { if (es(personas()[b.dataset.quitarRec], 'RECEPCION')) P.recepcion[b.dataset.quitarRec] = false; else delete P.recepcion[C.mes + '|' + b.dataset.quitarRec]; guardarLocal(); pintar(); }
    });
  }
  function alistadores() { aMano('al', Object.keys(C.part)); repartir(); pintar(); }
  window.KPIComisionUI = { recibir: recibir, render: function (ctx) {
    X = ctx;
    if (!montado) montar();
    if (!$('k-mes').value) { // el último mes con base de comisión; si no hay, el que muestra el tablero
      var con = Object.keys(P.meses).filter(function (m) { return P.meses[m].ins && P.meses[m].ins.bd; }).sort().pop();
      if (con || ctx.S.mes) $('k-mes').value = con || ctx.S.mes;
    }
    pintarEsquema(); pintarPersonal(); construir();
  } };
})();
