/* Motor de cálculo KPI PDV — replica las reglas confirmadas con la usuaria.
   Cada función recibe "rows": arreglo de filas (arreglos de celdas), como sale de
   XLSX.utils.sheet_to_json(ws, {header: 1, raw: true, defval: null}). */
(function (root) {
  'use strict';

  var TIPOS_PROMESA = ['TCS', 'Free', 'Paid', 'Warranty', 'Negocios especiales'];
  var LIMITE = { 'TCS': 0, 'Free': 1, 'Paid': 2, 'Warranty': 5, 'Negocios especiales': 2 };
  var RANGOS = ['0', '1', '2', '3', '4', '5', '6', '7', '8', 'Entre 9 y 60', 'Más de 60'];
  var MAP_PROMESA = {
    'SERVICIO RÁPIDO': 'TCS', 'MANTENIMIENTO PREVENTIVO': 'Free',
    'REPARACIÓN - SERVICIO CORRECTIVO': 'Paid', 'GARANTÍA DE FÁBRICA': 'Warranty',
    'GARANTÍA DEL CENTRO DE SERVICIO': 'Warranty', 'NEGOCIOS ESPECIALES': 'Negocios especiales'
  };
  var MAP_INGRESOS = {
    'SERVICIO RÁPIDO': 'TCS', 'MANTENIMIENTO PREVENTIVO': 'Free',
    'REPARACIÓN - SERVICIO CORRECTIVO': 'Paid', 'GARANTÍA DE FÁBRICA': 'Garantía fábrica',
    'GARANTÍA DEL CENTRO DE SERVICIO': 'Garantía taller', 'NEGOCIOS ESPECIALES': 'Negocios especiales'
  };
  var TIPOS_INGRESOS = ['Free', 'Paid', 'TCS', 'Garantía fábrica', 'Garantía taller', 'Negocios especiales'];
  var SERVICIOS_TALLER = ['GARANTIA', 'MTTO_GENE', 'MTTO_PERI', 'MTTO_PREP', '(vacío)'];
  var NEGOCIOS_TALLER = ['2000', '1000'];
  var HORAS_POR_ALISTAMIENTO = 0.7;
  var MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto',
    'septiembre', 'octubre', 'noviembre', 'diciembre'];

  function txt(v) { return v === null || v === undefined ? '' : String(v).trim(); }
  function num(v) {
    if (v === null || v === undefined || v === '') return 0;
    if (typeof v === 'number') return isFinite(v) ? v : 0;
    var s = String(v).trim();
    var n = Number(s);
    return isFinite(n) ? n : 0;
  }
  function cedula(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'number') return String(Math.round(v));
    var s = String(v).trim().replace(/\.0+$/, '');
    return s.replace(/\D/g, '');
  }
  function norm(s) {
    return txt(s).toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
  }
  function toDate(v) {
    if (v instanceof Date) return v;
    if (typeof v === 'number') return new Date(Math.round((v - 25569) * 86400000));
    if (!v) return null;
    var d = new Date(String(v).replace(' ', 'T'));
    return isNaN(d) ? null : d;
  }

  /* Encuentra la fila de encabezados: la primera que tenga una celda igual a "etiqueta". */
  function encabezado(rows, etiqueta) {
    var e = norm(etiqueta);
    for (var i = 0; i < Math.min(rows.length, 40); i++) {
      var r = rows[i] || [];
      for (var j = 0; j < r.length; j++) {
        if (norm(r[j]) === e) return { fila: i, col: j, nombres: r.map(norm) };
      }
    }
    throw new Error('No se encontró la columna "' + etiqueta + '". ¿Es el archivo correcto?');
  }
  function columna(h, nombre, obligatoria) {
    var i = h.nombres.indexOf(norm(nombre));
    if (i < 0 && obligatoria !== false) throw new Error('Falta la columna "' + nombre + '".');
    return i;
  }

  /* ---------- 1. Base PDV: Promesa de Entrega e Ingresos ---------- */
  function procesarPDV(rows) {
    var h = encabezado(rows, 'Orden');
    var cO = h.col, cF = columna(h, 'Fecha Ingreso'), cD = columna(h, 'Dias Transc.'),
      cS = columna(h, 'SERVICIO'), cE = columna(h, 'Estado');
    var promesa = {}, ingresos = {}, sinMapear = {}, meses = {}, n = 0;
    TIPOS_PROMESA.forEach(function (t) {
      promesa[t] = { dist: RANGOS.map(function () { return 0; }), total: 0, cumple: 0 };
    });
    TIPOS_INGRESOS.forEach(function (t) { ingresos[t] = 0; });
    for (var i = h.fila + 1; i < rows.length; i++) {
      var r = rows[i] || [];
      var orden = r[cO];
      if (orden === null || orden === undefined || orden === '' || !isFinite(Number(orden))) continue;
      n++;
      var serv = txt(r[cS]).toUpperCase();
      var f = toDate(r[cF]);
      if (f) { var k = f.getFullYear() + '-' + String(f.getMonth() + 1).padStart(2, '0'); meses[k] = (meses[k] || 0) + 1; }
      var ti = MAP_INGRESOS[serv];
      if (!ti) { sinMapear[serv] = (sinMapear[serv] || 0) + 1; continue; }
      ingresos[ti]++;
      if (txt(r[cE]).toUpperCase() !== 'ENTREGADA') continue;
      var tp = MAP_PROMESA[serv];
      var d = Math.trunc(num(r[cD]));
      var idx = d <= 8 ? d : (d <= 60 ? 9 : 10);
      promesa[tp].dist[idx]++;
      promesa[tp].total++;
      if (d <= LIMITE[tp]) promesa[tp].cumple++;
    }
    var mes = Object.keys(meses).sort(function (a, b) { return meses[b] - meses[a]; })[0] || null;
    ingresos.total = TIPOS_INGRESOS.reduce(function (s, t) { return s + ingresos[t]; }, 0);
    return { ordenes: n, mesDetectado: mes, sinMapear: sinMapear, promesa: promesa, ingresos: ingresos };
  }

  /* ---------- 2. Detalle de Facturación y Consumos por Técnico ---------- */
  var DET = ['Fecha envio', 'PSER', 'Recurso', 'Nombre Recurso', 'Tipo Servicio', 'Cod Tipo Trabajo',
    'MO_garantia', 'MO_facturado', 'MO_consumido', 'REP_garantia', 'REP_facturado', 'REP_consumido',
    'COS_garantia', 'COS_facturado', 'COS_consumido', 'Horas', 'Und', 'cm3', 'Negocio'];
  function procesarDetalle(rows) {
    var h = encabezado(rows, 'Fecha de Último envío');
    var c0 = h.col;
    var tot = { repTotal: 0, spareTCS: 0, laborTCS: 0, moPercibida: 0, moNoPercibida: 0 };
    var porTec = {}, n = 0;
    for (var i = h.fila + 1; i < rows.length; i++) {
      var r = rows[i] || [];
      var get = function (nombre) { return r[c0 + DET.indexOf(nombre)]; };
      var pser = get('PSER');
      if (pser === null || pser === undefined || pser === '') continue;
      n++;
      var tipo = txt(get('Tipo Servicio')) || '(vacío)';
      var neg = cedula(get('Negocio'));
      if (tipo === 'SERV_RAPI') {
        tot.spareTCS += num(get('REP_facturado'));
        tot.laborTCS += num(get('MO_facturado'));
      }
      if (SERVICIOS_TALLER.indexOf(tipo) >= 0 && NEGOCIOS_TALLER.indexOf(neg) >= 0) {
        var moF = num(get('MO_facturado')), moG = num(get('MO_garantia'));
        tot.repTotal += num(get('REP_facturado'));
        tot.moPercibida += moF;
        tot.moNoPercibida += moG;
        var ced = cedula(get('Recurso'));
        if (!porTec[ced]) porTec[ced] = { nombre: txt(get('Nombre Recurso')), moPercibida: 0, moNoPercibida: 0 };
        porTec[ced].moPercibida += moF;
        porTec[ced].moNoPercibida += moG;
      }
    }
    tot.spare = tot.repTotal - tot.spareTCS; // regla de la usuaria: total de repuestos − TCS
    return { lineas: n, totales: tot, porTecnico: porTec };
  }

  /* ---------- 3. Facturación Servicio Técnico sin IVA ---------- */
  function procesarFST(rows, listado) {
    var h = encabezado(rows, 'Location Code');
    var cT = columna(h, 'Tipo'), cV = columna(h, 'Total'), cC = columna(h, 'Code'), cN = columna(h, 'Name', false);
    var ok = {};
    listado.forEach(function (p) { ok[cedula(p.cedula)] = true; });
    var res = { labor: 0, other: 0, excluidos: {} };
    for (var i = h.fila + 1; i < rows.length; i++) {
      var r = rows[i] || [];
      var tipo = txt(r[cT]);
      if (tipo !== 'Mano de Obra' && tipo !== 'Costos') continue;
      var ced = cedula(r[cC]);
      var v = num(r[cV]);
      if (!ced) continue; // líneas sin técnico: se excluyen
      if (!ok[ced]) {
        var nom = (cN >= 0 ? txt(r[cN]) : '') || ced;
        res.excluidos[nom] = (res.excluidos[nom] || 0) + v;
        continue;
      }
      if (tipo === 'Mano de Obra') res.labor += v; else res.other += v;
    }
    return res;
  }

  /* ---------- 4. Horas disponibles (hoja del mes) ---------- */
  function hojaDelMes(nombresHojas, mes) {
    var m = MESES[Number(mes.slice(5, 7)) - 1];
    for (var i = 0; i < nombresHojas.length; i++) if (norm(nombresHojas[i]) === norm(m)) return nombresHojas[i];
    return null;
  }
  function procesarHoras(rows) {
    var h = encabezado(rows, 'No. De Cedula');
    var cC = h.col, cT = columna(h, 'Tipo'), cN = columna(h, 'Apellidos y nombre'),
      cR = columna(h, 'Rol mes', false), cH = columna(h, 'Total hrs mes');
    var out = [];
    for (var i = h.fila + 1; i < rows.length; i++) {
      var r = rows[i] || [];
      var ced = cedula(r[cC]);
      if (!ced) continue;
      out.push({ cedula: ced, tipo: txt(r[cT]).toUpperCase(), nombre: txt(r[cN]),
        rol: cR >= 0 ? txt(r[cR]) : '', horas: num(r[cH]) });
    }
    return out;
  }

  /* ---------- 5. Alistamientos (Service Item List) ---------- */
  function procesarAlistamientos(rows) {
    var h = encabezado(rows, 'Alistador');
    var c = h.col, out = {};
    for (var i = h.fila + 1; i < rows.length; i++) {
      var ced = cedula((rows[i] || [])[c]);
      if (ced) out[ced] = (out[ced] || 0) + 1;
    }
    return out;
  }

  /* ---------- TEMO y eficiencia ---------- */
  function calcularTEMO(horas, detalle, alist, tmo) {
    var tecnicos = horas.map(function (t) {
      var mo = detalle.porTecnico[t.cedula] || { moPercibida: 0, moNoPercibida: 0 };
      var total = mo.moPercibida + mo.moNoPercibida;
      var al = alist[t.cedula] || 0;
      var temo = t.horas > 0 ? total / t.horas : null;
      var ef = t.horas > 0 ? (total / tmo + al * HORAS_POR_ALISTAMIENTO) / t.horas : null;
      return { cedula: t.cedula, nombre: t.nombre, tipo: t.tipo, rol: t.rol, horas: t.horas,
        moPercibida: mo.moPercibida, moNoPercibida: mo.moNoPercibida, totalMO: total,
        alistamientos: al, temo: temo, eficiencia: ef };
    });
    function prom(grupo) {
      var v = tecnicos.filter(function (t) { return grupo.indexOf(t.tipo) >= 0 && t.temo > 0; })
        .map(function (t) { return t.temo; });
      return v.length ? v.reduce(function (a, b) { return a + b; }, 0) / v.length : null;
    }
    var ab = prom(['A', 'B']);
    return { tecnicos: tecnicos, temoAB: ab, temoC: prom(['C']), eficiencia: ab === null ? null : ab / tmo };
  }

  /* ---------- Mes completo ---------- */
  function calcularMes(entradas, cfg) {
    // entradas: {pdv, detalle, fst, horas, alist} (filas) + nps
    var pdv = procesarPDV(entradas.pdv);
    var det = procesarDetalle(entradas.detalle);
    var fst = procesarFST(entradas.fst, cfg.listado);
    var hor = procesarHoras(entradas.horas);
    var al = procesarAlistamientos(entradas.alist);
    var temo = calcularTEMO(hor, det, al, cfg.tmo);
    var conHoras = {};
    hor.forEach(function (t) { conHoras[t.cedula] = true; });
    var sinHoras = Object.keys(det.porTecnico).filter(function (c) {
      var p = det.porTecnico[c];
      return !conHoras[c] && (p.moPercibida + p.moNoPercibida) !== 0;
    }).map(function (c) {
      var p = det.porTecnico[c];
      return { cedula: c, nombre: p.nombre || c, totalMO: p.moPercibida + p.moNoPercibida };
    });
    return {
      fuente: 'bases',
      promesa: pdv.promesa,
      ingresos: pdv.ingresos,
      facturacion: {
        labor: fst.labor, other: fst.other, laborTCS: det.totales.laborTCS,
        repTotal: det.totales.repTotal, spareTCS: det.totales.spareTCS, spare: det.totales.spare,
        moPercibidaDetalle: det.totales.moPercibida, moNoPercibida: det.totales.moNoPercibida
      },
      temo: temo,
      nps: entradas.nps === '' || entradas.nps === null || entradas.nps === undefined ? null : Number(entradas.nps),
      control: {
        ordenes: pdv.ordenes, mesDetectado: pdv.mesDetectado, sinMapear: pdv.sinMapear,
        lineasDetalle: det.lineas, excluidosFST: fst.excluidos, sinHoras: sinHoras
      }
    };
  }

  var API = { calcularMes: calcularMes, procesarPDV: procesarPDV, procesarDetalle: procesarDetalle,
    procesarFST: procesarFST, procesarHoras: procesarHoras, procesarAlistamientos: procesarAlistamientos,
    calcularTEMO: calcularTEMO, hojaDelMes: hojaDelMes, RANGOS: RANGOS, LIMITE: LIMITE,
    TIPOS_PROMESA: TIPOS_PROMESA, TIPOS_INGRESOS: TIPOS_INGRESOS, MESES: MESES };
  if (typeof module !== 'undefined' && module.exports) module.exports = API; else root.KPI = API;
})(this);
