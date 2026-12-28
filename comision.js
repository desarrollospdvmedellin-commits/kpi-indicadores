/* Comisión mensual del centro de servicio: lectura de bases, reglas y Excel.
   No guarda nada: la pantalla vive en comision-ui.js.
   Funciona en el navegador (window.KPIComision) y en Node (module.exports). */
(function (raiz) {
  'use strict';

  var CATEGORIAS = ['YTA PLATA', 'YTA BRONCE', 'YTA BASICO'];
  var FORMACION = { ambas: 'Marca y técnica', una: 'Solo una (marca o técnica)' };
  /* Valores del esquema 2026. Se cambian desde la pantalla, por año. */
  var ESQUEMA = {
    tarifas: { 'YTA PLATA': 12649, 'YTA BRONCE': 10651, 'YTA BASICO': 8654 },
    horasInicio: 85, horasAlist: 0.7,
    retMax: 0.07, retDesc: 0.15,
    recMin: 0.85, recMax: 1, recAmbasMin: 300000, recAmbasMax: 400000, recUnaMin: 200000, recUnaMax: 300000,
    atrMin: 4.6, atrDesc: 0.10,
    supUtilMin: 0.80, supUtilMax: 0.90, supRetMin: 0.05, supRetMax: 0.07, supMedio: 200000, supAlto: 300000
  };

  function txt(v) { return v === null || v === undefined ? '' : String(v).trim(); }
  function norm(s) { return txt(s).toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' '); }
  function ced(v) { return typeof v === 'number' ? String(Math.round(v)) : txt(v).replace(/\.0+$/, '').replace(/\D/g, ''); }
  function num(v) {
    if (typeof v === 'number') return isFinite(v) ? v : 0;
    var s = txt(v); if (!s) return 0;
    if (s.indexOf(',') >= 0) s = s.replace(/\./g, '').replace(',', '.');
    var n = Number(s); return isFinite(n) ? n : 0;
  }
  function mesDe(v) {
    var d = v instanceof Date ? new Date(v.getTime() + 60000) : null; // SheetJS puede dar unos segundos menos
    if (d) return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
    var m = /^(\d{4})-(\d{2})/.exec(txt(v)); return m ? m[1] + '-' + m[2] : null;
  }
  function masFrecuente(o) { return Object.keys(o).sort(function (a, b) { return o[b] - o[a]; })[0] || null; }

  /* Fila de encabezados que contiene todas las columnas pedidas; null si no está. */
  function buscar(rows, cols) {
    var pedidas = cols.map(norm);
    for (var i = 0; i < Math.min(rows.length, 40); i++) {
      var n = (rows[i] || []).map(norm);
      if (pedidas.every(function (c) { return n.indexOf(c) >= 0; })) return { fila: i, col: function (c) { return n.indexOf(norm(c)); } };
    }
    return null;
  }

  var COLS = {
    bd: ['Tipo movimiento', 'Tipo', 'Nº', 'Cantidad'],
    alist: ['Alistador', 'Fecha de Alistamiento'],
    pdv: ['Orden', 'SERVICIO', 'Técnico', 'Estado'],
    personal: ['CEDULA', 'NOMBRE', 'CARGO', 'CURSO', 'VALOR']
  };
  function sirve(tipo, rows) { return !!buscar(rows, COLS[tipo]); }
  function exigir(tipo, rows, nombre) {
    var h = buscar(rows, COLS[tipo]);
    if (!h) throw new Error('El archivo de ' + nombre + ' no tiene las columnas ' + COLS[tipo].join(', ') + '.');
    return h;
  }

  /* Base de comisión: horas por técnico = suma de Cantidad con Tipo = Recurso. */
  function leerBD(rows) {
    var h = exigir('bd', rows, 'base de datos de comisión');
    var cT = h.col('Tipo'), cN = h.col('Nº'), cQ = h.col('Cantidad'), cF = h.col('Fecha registro');
    var horas = {}, meses = {}, lineas = 0;
    for (var i = h.fila + 1; i < rows.length; i++) {
      var r = rows[i] || [];
      if (norm(r[cT]) !== 'RECURSO') continue;
      var c = ced(r[cN]); if (!c) continue;
      lineas++; horas[c] = (horas[c] || 0) + num(r[cQ]);
      var m = cF >= 0 ? mesDe(r[cF]) : null; if (m) meses[m] = (meses[m] || 0) + 1;
    }
    return { horas: horas, lineas: lineas, mes: masFrecuente(meses) };
  }

  function leerAlist(rows) {
    var h = exigir('alist', rows, 'Service Item List IY');
    var cA = h.col('Alistador'), cF = h.col('Fecha de Alistamiento'), por = {}, meses = {}, sin = 0;
    for (var i = h.fila + 1; i < rows.length; i++) {
      var r = rows[i] || []; if (!r.some(function (v) { return txt(v) !== ''; })) continue;
      var c = ced(r[cA]); if (!c) { sin++; continue; }
      por[c] = (por[c] || 0) + 1;
      var m = mesDe(r[cF]); if (m) meses[m] = (meses[m] || 0) + 1;
    }
    return { por: por, sinAlistador: sin, mes: masFrecuente(meses) };
  }

  /* La base PDV trae nombres, a veces incompletos ("SAMUEL"). Se asignan primero los más completos;
     un nombre corto queda con la única persona que falte por asignar. */
  function asignarNombres(nombres, personas) {
    var tok = function (s) { return norm(s).split(' ').filter(Boolean); };
    var out = {}, usados = {};
    nombres.slice().sort(function (a, b) { return tok(b).length - tok(a).length; }).forEach(function (n) {
      var t = tok(n);
      var cand = personas.filter(function (p) {
        var q = tok(p.nombre), c = t.filter(function (x) { return q.indexOf(x) >= 0; }).length;
        return c === t.length || (c === q.length && q.length >= 2);
      });
      if (cand.length > 1) cand = cand.filter(function (p) { return !usados[p.cedula]; });
      if (cand.length === 1) { out[n] = cand[0].cedula; usados[cand[0].cedula] = true; }
    });
    return out;
  }

  /* Retorno = órdenes de GARANTÍA DEL CENTRO DE SERVICIO / total de órdenes. */
  function leerRetorno(rows, tecnicos) {
    var h = exigir('pdv', rows, 'base PDV');
    var cO = h.col('Orden'), cS = h.col('SERVICIO'), cT = h.col('Técnico'), nom = {}, tot = 0, ret = 0;
    for (var i = h.fila + 1; i < rows.length; i++) {
      var r = rows[i] || []; if (txt(r[cO]) === '' || !isFinite(Number(r[cO]))) continue;
      var g = norm(r[cS]) === 'GARANTIA DEL CENTRO DE SERVICIO' ? 1 : 0, t = norm(r[cT]);
      tot++; ret += g;
      if (t) { nom[t] = nom[t] || { ordenes: 0, retornos: 0 }; nom[t].ordenes++; nom[t].retornos += g; }
    }
    var asig = asignarNombres(Object.keys(nom), tecnicos), por = {}, sin = [];
    Object.keys(nom).forEach(function (n) {
      var c = asig[n]; if (!c) { sin.push(n); return; }
      por[c] = por[c] || { ordenes: 0, retornos: 0 };
      por[c].ordenes += nom[n].ordenes; por[c].retornos += nom[n].retornos;
    });
    return { por: por, total: tot, retornos: ret, sinAsignar: sin };
  }

  /* Hoja "Informacion tecnicos". Si el curso y el valor no coinciden, manda el curso. */
  function leerPersonal(rows, tarifas) {
    var h = exigir('personal', rows, 'información de técnicos'), out = [], avisos = [];
    var c = {}; COLS.personal.forEach(function (x) { c[x] = h.col(x); });
    var cF = h.col('FORMACION');
    for (var i = h.fila + 1; i < rows.length; i++) {
      var r = rows[i] || [], id = ced(r[c.CEDULA]);
      if (!id || !txt(r[c.NOMBRE])) continue;
      var curso = norm(r[c.CURSO]).replace('BASICA', 'BASICO'), v = num(r[c.VALOR]);
      var porValor = CATEGORIAS.filter(function (k) { return v && Math.round(tarifas[k]) === Math.round(v); })[0];
      var porCurso = CATEGORIAS.indexOf(curso) >= 0 ? curso : '';
      if (porValor && porCurso && porValor !== porCurso) avisos.push(txt(r[c.NOMBRE]) + ' aparece como ' + porCurso + ' pero con el valor de ' + porValor + '. Se usa ' + porCurso + '.');
      var f = cF >= 0 ? norm(r[cF]) : '';
      out.push({ cedula: id, nombre: txt(r[c.NOMBRE]), cargo: txt(r[c.CARGO]), cat: porCurso || porValor || '',
        form: f ? (f.indexOf('SOLO') === 0 ? 'una' : 'ambas') : (/^FORMACION/.test(curso) && !/ Y /.test(curso) ? 'una' : 'ambas') });
    }
    return { personas: out, avisos: avisos };
  }

  /* ---------- reglas ---------- */
  function comisionTecnico(t, E) {
    var horas = t.horasBD + t.horasAlist, valor = E.tarifas[t.cat] || null;
    var base = valor === null ? null : Math.max(0, horas - E.horasInicio) * valor;
    var castigo = t.retorno !== null && t.retorno > E.retMax;
    return { horas: horas, valor: valor, base: base, castigo: castigo, total: base === null ? null : base * (castigo ? 1 - E.retDesc : 1),
      eficiencia: t.disponibles > 0 ? horas / t.disponibles : null };
  }
  function comisionRecepcion(form, cumplimiento, atributos, E) {
    if (cumplimiento === null) return { base: null, fallas: 0, total: null };
    var base = cumplimiento >= E.recMax ? (form === 'una' ? E.recUnaMax : E.recAmbasMax)
      : cumplimiento >= E.recMin ? (form === 'una' ? E.recUnaMin : E.recAmbasMin) : 0;
    var fallas = atributos.filter(function (a) { return a !== null && a < E.atrMin; }).length;
    return { base: base, fallas: fallas, total: base * (1 - E.atrDesc * fallas) };
  }
  function comisionSupervisor(utilizacion, retorno, E) {
    var u = utilizacion === null ? null : utilizacion > E.supUtilMax ? E.supAlto : utilizacion >= E.supUtilMin ? E.supMedio : 0;
    var r = retorno === null ? null : retorno <= E.supRetMin ? E.supAlto : retorno <= E.supRetMax ? E.supMedio : 0;
    return { util: u, ret: r, total: u === null || r === null ? null : u + r };
  }

  /* d: {mes, E, tecnicos[], alistTotal, participacion{ced:%}, ingresos, metaIngresos, atributos[2], recepcion[], supervisores[], retornoPDV} */
  function calcular(d) {
    var E = d.E, horasAl = d.alistTotal * E.horasAlist, R = { horasAlist: horasAl };
    R.tecnicos = d.tecnicos.map(function (t) {
      var x = Object.assign({}, t, { horasAlist: horasAl * (d.participacion[t.cedula] || 0) / 100 });
      return Object.assign(x, comisionTecnico(x, E));
    });
    var th = 0, td = 0, falta = false;
    R.tecnicos.forEach(function (t) { th += t.horas; td += t.disponibles || 0; if (!(t.disponibles > 0)) falta = true; });
    R.totalHoras = th; R.totalDisponibles = td; R.faltanDisponibles = falta;
    R.utilizacion = R.tecnicos.length && !falta ? th / td : null;
    R.cumplimiento = d.ingresos && d.metaIngresos ? d.ingresos / d.metaIngresos : null;
    R.recepcion = d.recepcion.map(function (p) { return Object.assign({}, p, comisionRecepcion(p.form, R.cumplimiento, d.atributos, E)); });
    R.supervisores = d.supervisores.map(function (p) { return Object.assign({}, p, comisionSupervisor(R.utilizacion, d.retornoPDV, E)); });
    var s = function (a) { return a.reduce(function (n, x) { return n + (x.total || 0); }, 0); };
    R.totales = { tecnicos: s(R.tecnicos), recepcion: s(R.recepcion), supervisores: s(R.supervisores) };
    R.totales.total = R.totales.tecnicos + R.totales.recepcion + R.totales.supervisores;
    return R;
  }

  /* ---------- Excel ---------- */
  function excel(ExcelJS, d, R, personas, etiqueta) {
    var E = d.E, wb = new ExcelJS.Workbook();
    wb.calcProperties.fullCalcOnLoad = true;
    var PESOS = '"$"#,##0;-"$"#,##0;"$"0', PCT = '0.0%', H = '#,##0.00';
    var borde = { style: 'thin', color: { argb: 'FFBFC7D6' } }, caja = { top: borde, left: borde, right: borde, bottom: borde };
    function cab(ws, f, vals) {
      vals.forEach(function (v, i) {
        var c = ws.getCell(f, i + 1); c.value = v; c.border = caja; c.font = { bold: true, name: 'Calibri', size: 11, color: { argb: 'FFFFFFFF' } };
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1747A6' } };
        c.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
      });
      ws.getRow(f).height = 32;
    }
    function fila(ws, f, vals, fmts) {
      vals.forEach(function (v, i) {
        var c = ws.getCell(f, i + 1); c.border = caja; if (v !== null && v !== undefined) c.value = v;
        if (fmts[i]) c.numFmt = fmts[i];
      });
    }
    function F(formula, result) { return { formula: formula, result: result === null || result === undefined ? '' : result }; }
    function titulo(ws, f, t, g) { ws.getCell(f, 1).value = t; ws.getCell(f, 1).font = { bold: true, size: g || 12 }; }
    function anchos(ws, a) { a.forEach(function (w, i) { ws.getColumn(i + 1).width = w; }); }

    var ws = wb.addWorksheet('Comision', { views: [{ showGridLines: false }], pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 } });
    var al = wb.addWorksheet('Alistadores'), pa = wb.addWorksheet('Parametros'), re = wb.addWorksheet('Retorno'), it = wb.addWorksheet('Informacion tecnicos');

    /* Parámetros (B = valor). ref guarda la celda de cada uno. */
    var ref = {}, defs = [
      ['PLATA', 'Valor hora YTA PLATA', E.tarifas['YTA PLATA'], PESOS], ['BRONCE', 'Valor hora YTA BRONCE', E.tarifas['YTA BRONCE'], PESOS], ['BASICO', 'Valor hora YTA BASICO', E.tarifas['YTA BASICO'], PESOS],
      ['hi', 'Horas desde las que se paga comisión', E.horasInicio, '0'], ['ha', 'Horas por alistamiento', E.horasAlist, '0.0'],
      ['rm', 'Retorno máximo del técnico', E.retMax, PCT], ['rd', 'Descuento por retorno', E.retDesc, PCT],
      ['in', 'Ingresos del mes (motos)', d.ingresos, '#,##0'], ['mi', 'Meta de ingresos (motos)', d.metaIngresos, '#,##0'],
      ['c1', 'Cumplimiento de ingresos, primer nivel', E.recMin, PCT], ['c2', 'Cumplimiento de ingresos, segundo nivel', E.recMax, PCT],
      ['a1', 'Recepción con marca y técnica, primer nivel', E.recAmbasMin, PESOS], ['a2', 'Recepción con marca y técnica, segundo nivel', E.recAmbasMax, PESOS],
      ['u1', 'Recepción con una sola formación, primer nivel', E.recUnaMin, PESOS], ['u2', 'Recepción con una sola formación, segundo nivel', E.recUnaMax, PESOS],
      ['t1', 'Atributo: explicación de los procedimientos', d.atributos[0], '0.00'], ['t2', 'Atributo: atención en la recepción', d.atributos[1], '0.00'],
      ['tm', 'Calificación mínima por atributo', E.atrMin, '0.0'], ['td', 'Descuento por cada atributo bajo la mínima', E.atrDesc, PCT],
      ['rp', 'Retorno total del centro de servicio', d.retornoPDV, '0.00%'],
      ['s1', 'Supervisor: utilización mínima', E.supUtilMin, PCT], ['s2', 'Supervisor: utilización alta (más de)', E.supUtilMax, PCT],
      ['s3', 'Supervisor: retorno bajo (hasta)', E.supRetMin, PCT], ['s4', 'Supervisor: retorno medio (hasta)', E.supRetMax, PCT],
      ['s5', 'Supervisor: valor nivel medio', E.supMedio, PESOS], ['s6', 'Supervisor: valor nivel alto', E.supAlto, PESOS]
    ];
    titulo(pa, 1, 'Parámetros de la comisión · ' + etiqueta, 14); cab(pa, 3, ['Parámetro', 'Valor']); anchos(pa, [50, 16]);
    defs.forEach(function (p, i) { fila(pa, 4 + i, [p[1], p[2]], [null, p[3]]); pa.getCell(4 + i, 2).font = { color: { argb: 'FF0000FF' } }; ref[p[0]] = 'Parametros!$B$' + (4 + i); });

    /* Alistadores */
    var part = Object.keys(d.participacion).filter(function (c) { return d.participacion[c] > 0; }), filaAl = {};
    titulo(al, 1, 'Alistamientos · ' + etiqueta, 14); anchos(al, [32, 38, 16, 14]);
    al.getCell('A3').value = 'Motos alistadas'; al.getCell('B3').value = d.alistTotal; al.getCell('B3').font = { color: { argb: 'FF0000FF' } };
    al.getCell('A4').value = 'Horas por alistamiento'; al.getCell('B4').value = F(ref.ha, E.horasAlist);
    al.getCell('A5').value = 'Total horas'; al.getCell('B5').value = F('B3*B4', R.horasAlist); al.getCell('B5').numFmt = H;
    ['B3', 'B4', 'B5'].forEach(function (c) { al.getCell(c).alignment = { horizontal: 'left' }; });
    cab(al, 7, ['CEDULA', 'NOMBRE', 'PARTICIPACION', 'HORAS']);
    part.forEach(function (c, i) {
      var f = 8 + i, p = personas[c] || {}; filaAl[c] = f;
      fila(al, f, [Number(c), p.nombre || c, F('1/COUNT($A$8:$A$' + (7 + part.length) + ')', d.participacion[c] / 100), F('$B$5*C' + f, R.horasAlist * d.participacion[c] / 100)], ['0', null, '0.0%', H]);
    });

    /* Verificación de retorno por técnico */
    titulo(re, 1, 'Verificación de retorno por técnico · ' + etiqueta, 14); anchos(re, [14, 38, 14, 24, 13, 13, 18, 14]);
    cab(re, 3, ['CEDULA', 'NOMBRE', 'ORDENES', 'GARANTIAS DEL CENTRO DE SERVICIO', 'RETORNO', 'MAXIMO', 'RESULTADO', 'DESCUENTO']);
    R.tecnicos.forEach(function (t, i) {
      var g = 4 + i, directo = t.retManual || !t.ordenes;
      fila(re, g, [Number(t.cedula), t.nombre, t.ordenes, t.retornos, directo ? t.retorno : F('D' + g + '/C' + g, t.retorno), F(ref.rm, E.retMax),
        F('IF(ISNUMBER(E' + g + '),IF(E' + g + '>F' + g + ',"SUPERA EL MAXIMO","CUMPLE"),"SIN DATOS")', t.retorno === null ? 'SIN DATOS' : t.castigo ? 'SUPERA EL MAXIMO' : 'CUMPLE'),
        F('IF(G' + g + '="SUPERA EL MAXIMO",' + ref.rd + ',0)', t.castigo ? E.retDesc : 0)], ['0', null, '#,##0', '#,##0', '0.0%', '0.0%', null, '0%']);
    });
    if (R.tecnicos.length) re.addConditionalFormatting({ ref: 'G4:G' + (3 + R.tecnicos.length), rules: [
      { type: 'cellIs', operator: 'equal', priority: 1, formulae: ['"SUPERA EL MAXIMO"'], style: { font: { bold: true, color: { argb: 'FFB8322A' } }, fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFF8E0DE' } } } },
      { type: 'cellIs', operator: 'equal', priority: 2, formulae: ['"CUMPLE"'], style: { font: { color: { argb: 'FF17804F' } }, fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFDFF2E8' } } } }] });

    /* Comisión */
    anchos(ws, [14, 38, 27, 16, 16, 16, 15, 16, 11, 14, 16, 14, 12, 26]);
    titulo(ws, 1, 'Comisión Centro de Servicio PDV Medellín · ' + etiqueta, 16);
    titulo(ws, 3, 'Técnicos');
    cab(ws, 4, ['CEDULA', 'NOMBRE', 'CATEGORIA', 'HORAS INICIALES', 'HORAS ALISTAMIENTO', 'TOTAL HORAS', 'VALOR HORA', 'COMISION BASE', 'RETORNO', 'DESCUENTO RETORNO', 'TOTAL COMISION', 'HORAS DISPONIBLES', 'EFICIENCIA', 'OBSERVACIONES']);
    var f0 = 5, f = f0, corto = { 'YTA PLATA': 'PLATA', 'YTA BRONCE': 'BRONCE', 'YTA BASICO': 'BASICO' };
    R.tecnicos.forEach(function (t, i) {
      fila(ws, f, [Number(t.cedula), t.nombre, t.cat || 'SIN CATEGORIA', t.horasBD, filaAl[t.cedula] ? F('Alistadores!D' + filaAl[t.cedula], t.horasAlist) : 0,
        F('D' + f + '+E' + f, t.horas), t.cat ? F(ref[corto[t.cat]], t.valor) : null,
        F('MAX(0,F' + f + '-' + ref.hi + ')*G' + f, t.base || 0), t.retorno === null ? null : F('Retorno!E' + (4 + i), t.retorno),
        F('IF(I' + f + '>' + ref.rm + ',-H' + f + '*' + ref.rd + ',0)', t.castigo ? -(t.base || 0) * E.retDesc : 0),
        F('H' + f + '+J' + f, t.total || 0), t.disponibles || null, F('IF(N(L' + f + ')>0,F' + f + '/L' + f + ',"")', t.eficiencia), t.obs || null],
      ['0', null, null, H, H, H, PESOS, PESOS, '0.0%', PESOS, PESOS, '#,##0.0', '0.0%', null]);
      ws.getCell(f, 11).font = { bold: true }; f++;
    });
    var f1 = Math.max(f - 1, f0), ft = f;
    fila(ws, ft, [null, 'TOTAL TECNICOS', null, F('SUM(D' + f0 + ':D' + f1 + ')', R.totalHoras - R.tecnicos.reduce(function (s, t) { return s + t.horasAlist; }, 0)),
      F('SUM(E' + f0 + ':E' + f1 + ')', R.tecnicos.reduce(function (s, t) { return s + t.horasAlist; }, 0)), F('SUM(F' + f0 + ':F' + f1 + ')', R.totalHoras), null, null, null, null,
      F('SUM(K' + f0 + ':K' + f1 + ')', R.totales.tecnicos), F('SUM(L' + f0 + ':L' + f1 + ')', R.totalDisponibles), F('IF(L' + ft + '>0,F' + ft + '/L' + ft + ',"")', R.totalDisponibles ? R.totalHoras / R.totalDisponibles : ''), null],
    [null, null, null, H, H, H, null, null, null, null, PESOS, '#,##0.0', '0.0%', null]);
    ws.getRow(ft).font = { bold: true };

    f = ft + 2; titulo(ws, f, 'Recepción'); f++;
    cab(ws, f, ['CEDULA', 'NOMBRE', 'FORMACION', 'CUMPL. INGRESOS', 'ATRIBUTOS BAJO META', 'COMISION BASE', 'DESCUENTO', 'TOTAL COMISION']); f++;
    var r0 = f;
    R.recepcion.forEach(function (p) {
      var c = 'D' + f, u = 'LEFT(C' + f + ',4)="Solo"';
      fila(ws, f, [Number(p.cedula), p.nombre, FORMACION[p.form], F('IF(N(' + ref.mi + ')>0,' + ref['in'] + '/' + ref.mi + ',0)', R.cumplimiento),
        F('IF(AND(ISNUMBER(' + ref.t1 + '),' + ref.t1 + '<' + ref.tm + '),1,0)+IF(AND(ISNUMBER(' + ref.t2 + '),' + ref.t2 + '<' + ref.tm + '),1,0)', p.fallas),
        F('IF(' + c + '>=' + ref.c2 + ',IF(' + u + ',' + ref.u2 + ',' + ref.a2 + '),IF(' + c + '>=' + ref.c1 + ',IF(' + u + ',' + ref.u1 + ',' + ref.a1 + '),0))', p.base || 0),
        F('-F' + f + '*E' + f + '*' + ref.td, -(p.base || 0) * p.fallas * E.atrDesc), F('F' + f + '+G' + f, p.total || 0)],
      ['0', null, null, '0.0%', '0', PESOS, PESOS, PESOS]);
      ws.getCell(f, 3).alignment = { wrapText: true, vertical: 'top' }; ws.getCell(f, 8).font = { bold: true }; f++;
    });
    var fr = f; fila(ws, fr, [null, 'TOTAL RECEPCION', null, null, null, null, null, F(R.recepcion.length ? 'SUM(H' + r0 + ':H' + (f - 1) + ')' : '0', R.totales.recepcion)], [null, null, null, null, null, null, null, PESOS]);
    ws.getRow(fr).font = { bold: true };

    f = fr + 2; titulo(ws, f, 'Supervisor'); f++;
    cab(ws, f, ['CEDULA', 'NOMBRE', '', 'UTILIZACION MANO DE OBRA', 'RETORNO', 'POR UTILIZACION', 'POR RETORNO', 'TOTAL COMISION']); f++;
    var s0 = f;
    R.supervisores.forEach(function (p) {
      fila(ws, f, [Number(p.cedula), p.nombre, null, F('M' + ft, R.utilizacion), F(ref.rp, d.retornoPDV),
        F('IF(N(D' + f + ')>' + ref.s2 + ',' + ref.s6 + ',IF(N(D' + f + ')>=' + ref.s1 + ',' + ref.s5 + ',0))', p.util || 0),
        F('IF(ISNUMBER(' + ref.rp + '),IF(E' + f + '<=' + ref.s3 + ',' + ref.s6 + ',IF(E' + f + '<=' + ref.s4 + ',' + ref.s5 + ',0)),0)', p.ret || 0),
        F('F' + f + '+G' + f, (p.util || 0) + (p.ret || 0))], ['0', null, null, '0.0%', '0.00%', PESOS, PESOS, PESOS]);
      ws.getCell(f, 8).font = { bold: true }; f++;
    });
    var ss = R.supervisores.length ? 'SUM(H' + s0 + ':H' + (f - 1) + ')' : '0';
    f++; fila(ws, f, [null, 'TOTAL COMISION DEL MES', null, null, null, null, null, F('K' + ft + '+H' + fr + '+' + ss, R.totales.total)], [null, null, null, null, null, null, null, PESOS]);
    ws.getRow(f).font = { bold: true, size: 12 };

    /* Información de técnicos: mismo formato del archivo original; sirve para volver a cargar las categorías. */
    ['CEDULA', 'NOMBRE', 'CARGO', 'CURSO', 'VALOR', 'FORMACION'].forEach(function (x, i, a) { if (!i) cab(it, 1, a); });
    anchos(it, [14, 40, 16, 16, 12, 28]);
    Object.keys(personas).forEach(function (c, i) {
      var p = personas[c];
      fila(it, 2 + i, [Number(c), p.nombre, p.cargo, p.cat || null, p.cat ? F(ref[corto[p.cat]], E.tarifas[p.cat]) : null, /RECEP/.test(norm(p.cargo)) ? FORMACION[p.form || 'ambas'] : null], ['0', null, null, null, PESOS, null]);
    });
    return wb;
  }

  var API = { CATEGORIAS: CATEGORIAS, FORMACION: FORMACION, ESQUEMA: ESQUEMA, norm: norm, ced: ced, sirve: sirve, leerBD: leerBD, leerAlist: leerAlist,
    leerRetorno: leerRetorno, leerPersonal: leerPersonal, asignarNombres: asignarNombres, comisionTecnico: comisionTecnico,
    comisionRecepcion: comisionRecepcion, comisionSupervisor: comisionSupervisor, calcular: calcular, excel: excel };
  if (typeof module !== 'undefined' && module.exports) module.exports = API; else raiz.KPIComision = API;
})(this);
