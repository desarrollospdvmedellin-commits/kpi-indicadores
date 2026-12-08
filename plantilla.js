/* Llena la plantilla KPI_PDV (el Excel oficial con sus gráficos y fórmulas)
   con los meses calculados desde las bases. Solo escribe las celdas de datos;
   las fórmulas y los gráficos de la plantilla se actualizan solos al abrir el archivo.
   Funciona en el navegador (window.KPIPlantilla) y en Node (module.exports). */
(function (raiz) {
  'use strict';

  /* ---------- utilidades de celdas ---------- */
  function colNum(letras) { var n = 0; for (var i = 0; i < letras.length; i++) n = n * 26 + letras.charCodeAt(i) - 64; return n; }
  function colLet(n) { var s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; }
  function partir(ref) { var m = /^([A-Z]+)(\d+)$/.exec(ref); return { c: colNum(m[1]), r: Number(m[2]) }; }
  function esc(t) { return String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  function desesc(t) { return String(t).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&'); }
  function attr(a, n) { var m = new RegExp('\\b' + n + '="([^"]*)"').exec(a); return m ? m[1] : null; }

  /* Desplaza las referencias relativas de una fórmula (para expandir fórmulas compartidas). */
  function desplazar(f, dr, dc) {
    return f.split(/("[^"]*"|'[^']*')/).map(function (p, i) {
      if (i % 2) return p;
      return p.replace(/(^|[^A-Za-z0-9_.$])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])/g, function (t, pre, d1, c, d2, r) {
        var cc = d1 ? c : colLet(colNum(c) + dc), rr = d2 ? r : String(Number(r) + dr);
        return pre + d1 + cc + d2 + rr;
      });
    }).join('');
  }

  /* ---------- hoja: lectura y escritura del XML ---------- */
  function Hoja(xml) {
    var ini = xml.indexOf('<sheetData'), finTag = xml.indexOf('>', ini);
    this.vacia = xml.charAt(finTag - 1) === '/';
    this.antes = xml.slice(0, ini);
    var fin = this.vacia ? finTag + 1 : xml.indexOf('</sheetData>') + '</sheetData>'.length;
    this.despues = xml.slice(fin);
    var cuerpo = this.vacia ? '' : xml.slice(finTag + 1, xml.indexOf('</sheetData>'));
    this.filas = {};
    var reF = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g, m;
    while ((m = reF.exec(cuerpo))) {
      var r = Number(attr(m[1], 'r')), fila = { attrs: m[1], celdas: {}, cambio: false };
      var reC = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, c;
      while ((c = reC.exec(m[2] || ''))) fila.celdas[partir(attr(c[1], 'r')).c] = c[0];
      this.filas[r] = fila;
    }
  }
  Hoja.prototype.leer = function (ref) {
    var p = partir(ref), f = this.filas[p.r], x = f && f.celdas[p.c];
    if (!x) return null;
    var a = /^<c\b([^>]*?)\/?>/.exec(x)[1], fm = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(x), v = /<v>([\s\S]*?)<\/v>/.exec(x);
    return { s: attr(a, 's'), t: attr(a, 't'), fAttrs: fm ? fm[1] : null, f: fm && fm[2] !== undefined ? desesc(fm[2]) : null, v: v ? desesc(v[1]) : null, xml: x };
  };
  Hoja.prototype.estilo = function (ref) { var c = this.leer(ref); return c ? c.s : null; };
  Hoja.prototype._poner = function (ref, xml) {
    var p = partir(ref);
    if (!this.filas[p.r]) this.filas[p.r] = { attrs: ' r="' + p.r + '"', celdas: {}, cambio: true };
    this.filas[p.r].celdas[p.c] = xml; this.filas[p.r].cambio = true;
  };
  /* Antes de reemplazar la celda principal de una fórmula compartida, se escribe la fórmula
     completa en cada celda que dependía de ella. */
  Hoja.prototype._soltarCompartida = function (ref, actual) {
    if (!actual || !actual.fAttrs || attr(actual.fAttrs, 't') !== 'shared' || attr(actual.fAttrs, 'ref') === null) return;
    var si = attr(actual.fAttrs, 'si'), base = partir(ref), self = this;
    Object.keys(this.filas).forEach(function (r) {
      var fila = self.filas[r];
      Object.keys(fila.celdas).forEach(function (c) {
        var x = fila.celdas[c];
        if (x.indexOf('t="shared"') < 0) return;
        var fm = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(x);
        if (!fm || attr(fm[1], 'si') !== si || (Number(r) === base.r && Number(c) === base.c)) return;
        var nueva = desplazar(actual.f, Number(r) - base.r, Number(c) - base.c);
        var a = /^<c\b([^>]*?)\/?>/.exec(x)[1].replace(/\st="[^"]*"/, '');
        fila.celdas[c] = '<c' + a + '><f>' + esc(nueva) + '</f></c>'; fila.cambio = true;
      });
    });
  };
  /* valor: número, texto, {f: 'fórmula sin ='} o null (celda vacía). opt.s fuerza el estilo. */
  Hoja.prototype.poner = function (ref, valor, opt) {
    var actual = this.leer(ref);
    this._soltarCompartida(ref, actual);
    var s = (opt && opt.s !== undefined && opt.s !== null) ? opt.s : (actual ? actual.s : null);
    var a = ' r="' + ref + '"' + (s !== null && s !== undefined ? ' s="' + s + '"' : '');
    var x;
    if (valor === null || valor === undefined || valor === '') x = '<c' + a + '/>';
    else if (typeof valor === 'number') x = isFinite(valor) ? '<c' + a + '><v>' + valor + '</v></c>' : '<c' + a + '/>';
    else if (typeof valor === 'object' && valor.f) x = '<c' + a + '><f>' + esc(valor.f) + '</f></c>';
    else x = '<c' + a + ' t="inlineStr"><is><t xml:space="preserve">' + esc(valor) + '</t></is></c>';
    this._poner(ref, x);
  };
  /* Quita los resultados guardados de las fórmulas para que Excel no muestre cifras viejas. */
  Hoja.prototype.limpiarCache = function () {
    var self = this;
    Object.keys(this.filas).forEach(function (r) {
      var fila = self.filas[r];
      Object.keys(fila.celdas).forEach(function (c) {
        var x = fila.celdas[c];
        if (x.indexOf('<f') < 0 || x.indexOf('<v>') < 0) return;
        var a = /^<c\b([^>]*?)\/?>/.exec(x)[1].replace(/\st="[^"]*"/, '');
        fila.celdas[c] = '<c' + a + '>' + x.replace(/^<c\b[^>]*>/, '').replace(/<v>[\s\S]*?<\/v>/, '').replace(/<\/c>$/, '') + '</c>';
      });
    });
  };
  Hoja.prototype.xml = function () {
    var self = this, rs = Object.keys(this.filas).map(Number).sort(function (a, b) { return a - b; });
    var cuerpo = rs.map(function (r) {
      var f = self.filas[r], cs = Object.keys(f.celdas).map(Number).sort(function (a, b) { return a - b; });
      var at = f.cambio ? f.attrs.replace(/\sspans="[^"]*"/, '') : f.attrs;
      return cs.length ? '<row' + at + '>' + cs.map(function (c) { return f.celdas[c]; }).join('') + '</row>' : '<row' + at + '/>';
    }).join('');
    return this.antes + '<sheetData>' + cuerpo + '</sheetData>' + this.despues;
  };

  /* ---------- libro ---------- */
  async function abrirLibro(zip) {
    var wb = await zip.file('xl/workbook.xml').async('string');
    var rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    var destinos = {}, m, re = /<Relationship\b[^>]*>/g;
    while ((m = re.exec(rels))) destinos[attr(m[0], 'Id')] = attr(m[0], 'Target');
    var rutas = {}; re = /<sheet\b[^>]*>/g;
    while ((m = re.exec(wb))) {
      var t = destinos[attr(m[0], 'r:id')];
      rutas[desesc(attr(m[0], 'name'))] = 'xl/' + t.replace(/^\/?xl\//, '');
    }
    var hojas = {}, cs = null;
    return {
      rutas: rutas,
      cadenas: async function () {
        if (cs) return cs;
        cs = []; var f = zip.file('xl/sharedStrings.xml'); if (!f) return cs;
        var x = await f.async('string'), re2 = /<si>([\s\S]*?)<\/si>/g, mm;
        while ((mm = re2.exec(x))) cs.push(desesc((mm[1].match(/<t\b[^>]*>([\s\S]*?)<\/t>/g) || []).map(function (t) { return t.replace(/<[^>]+>/g, ''); }).join('')).trim());
        return cs;
      },
      hoja: async function (nombre) {
        if (!rutas[nombre]) throw new Error('La plantilla no tiene la hoja "' + nombre + '".');
        if (!hojas[nombre]) hojas[nombre] = new Hoja(await zip.file(rutas[nombre]).async('string'));
        return hojas[nombre];
      },
      guardar: async function () {
        for (var n in rutas) { var h = await this.hoja(n); h.limpiarCache(); zip.file(rutas[n], h.xml()); }
        // Excel recalcula todo al abrir; se borra la cadena de cálculo vieja.
        var w = wb.replace(/<calcPr\b[^>]*\/>/, function (c) { return c.replace(/\s*fullCalcOnLoad="[^"]*"/, '').replace('<calcPr', '<calcPr fullCalcOnLoad="1"'); });
        zip.file('xl/workbook.xml', w);
        if (zip.file('xl/calcChain.xml')) {
          zip.remove('xl/calcChain.xml');
          zip.file('xl/_rels/workbook.xml.rels', rels.replace(/<Relationship\b[^>]*calcChain[^>]*\/>/, ''));
          var ct = await zip.file('[Content_Types].xml').async('string');
          zip.file('[Content_Types].xml', ct.replace(/<Override\b[^>]*calcChain[^>]*\/>/, ''));
        }
      }
    };
  }

  /* ---------- mapa de la plantilla ---------- */
  var MES_MAY = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];
  // Primera fila (TCS) de cada bloque de Promesa de Entrega.
  var PROMESA_FILA = [23, 51, 79, 108, 135, 163, 191, 219, 247, 275, 303, 331];
  var PROMESA_TIPOS = ['TCS', 'Free', 'Paid', 'Warranty'];
  var FILA_NEG_MODELO = 252; // fila de Negocios especiales de septiembre, sirve de modelo de formato
  // Bloques de técnicos de la hoja TEMO (septiembre a diciembre).
  var TEMO_BLOQUE = {
    8: { tmo: 345, ab: [359, 367], cHdr: 370, c: [371, 379], tot: 381 },
    9: { tmo: 387, ab: [401, 410], cHdr: 413, c: [414, 423], tot: 425 },
    10: { tmo: 431, ab: [445, 453], cHdr: 454, c: [455, 463], tot: 465 },
    11: { tmo: 471, ab: [485, 493], cHdr: 495, c: [496, 504], tot: 506 }
  };
  var TEMO_MODELO_AB = 359, TEMO_MODELO_C = 371;

  function num(v) { return typeof v === 'number' && isFinite(v) ? v : 0; }

  /* datos = { anio, meses: {'2026-09': doc, ...}, tmo: function(k), nombre: function(cedula, nombreBase) }
     Devuelve { avisos: [...] } y deja el zip modificado. */
  async function llenar(zip, datos) {
    var L = await abrirLibro(zip), avisos = [];
    // Nombres de técnicos tal como ya están escritos en la hoja TEMO, por cédula.
    var hTemo = await L.hoja('TEMO'), cadenas = await L.cadenas(), nombresPlantilla = {};
    var texto = function (c) { return !c || c.v === null ? '' : (c.t === 's' ? cadenas[Number(c.v)] || '' : c.v); };
    Object.keys(hTemo.filas).map(Number).sort(function (a, z) { return a - z; }).forEach(function (r) {
      var ced = String(texto(hTemo.leer('C' + r))).replace(/\D/g, ''), nom = String(texto(hTemo.leer('D' + r))).trim();
      if (ced && nom && /^[A-ZÁÉÍÓÚÑ ]+$/.test(nom)) nombresPlantilla[ced] = nom;
    });
    var claves = Object.keys(datos.meses).filter(function (k) { return k.slice(0, 4) === String(datos.anio); }).sort();

    for (var n = 0; n < claves.length; n++) {
      var k = claves[n], m = datos.meses[k], i = Number(k.slice(5, 7)) - 1;
      var colE = colLet(5 + i), colB = colLet(2 + i), tmo = datos.tmo(k);

      // NPS: se escribe para cualquier mes que lo tenga.
      if (typeof m.nps === 'number') (await L.hoja('NPS.')).poner(colB + '3', m.nps);

      if (m.fuente !== 'bases') continue; // enero–agosto quedan tal como están en la plantilla

      /* Ingresos MC */
      var ing = m.ingresos || {}, hI = await L.hoja('Ingresos MC');
      var warranty = ing.Warranty !== undefined ? ing.Warranty : num(ing['Garantía fábrica']) + num(ing['Garantía taller']);
      hI.poner(colE + '34', num(ing.Free)); hI.poner(colE + '35', num(ing.Paid)); hI.poner(colE + '36', warranty);
      hI.poner(colE + '37', num(ing.TCS)); hI.poner(colE + '38', num(ing['Negocios especiales']));
      var totalIng = num(ing.Free) + num(ing.Paid) + warranty + num(ing.TCS) + num(ing['Negocios especiales']);

      /* Facturación Total */
      var f = m.facturacion || {}, hF = await L.hoja('Facturación Total');
      hF.poner(colE + '13', num(f.laborTCS)); hF.poner(colE + '14', num(f.other));
      hF.poner(colE + '16', num(f.spare)); hF.poner(colE + '17', num(f.spareTCS));

      /* total presumuesto (columna B = enero) */
      var hP = await L.hoja('total presumuesto '), sJ = function (fila) { return hP.estilo('J' + fila); };
      hP.poner(colB + '22', totalIng, { s: sJ(22) }); hP.poner(colB + '23', num(f.repTotal), { s: sJ(23) }); hP.poner(colB + '24', num(f.labor), { s: sJ(24) });
      hP.poner(colB + '26', { f: '+' + colB + '23+' + colB + '24' }, { s: sJ(26) });
      hP.poner(colB + '27', { f: '+' + colB + '26/' + colB + '17' }, { s: sJ(27) });
      hP.poner(colB + '28', { f: '+' + colB + '22/' + colB + '20' }, { s: sJ(28) });
      hP.poner(colB + '29', { f: '+' + colB + '23/' + colB + '18' }, { s: sJ(29) });
      hP.poner(colB + '30', { f: '+' + colB + '24/' + colB + '19' }, { s: sJ(30) });

      /* Promesa de Entrega */
      var hPr = await L.hoja('Promesa de Entrega'), r0 = PROMESA_FILA[i], pr = m.promesa || {};
      PROMESA_TIPOS.forEach(function (t, j) {
        var d = (pr[t] && pr[t].dist) || [];
        for (var c = 0; c < 11; c++) hPr.poner(colLet(3 + c) + (r0 + j), d[c] ? d[c] : null);
      });
      var neg = pr['Negocios especiales'], rn = r0 + 5;
      if (neg && neg.total) {
        hPr.poner('B' + rn, 'Negocios especiales', { s: hPr.estilo('B' + FILA_NEG_MODELO) });
        for (var c2 = 0; c2 < 11; c2++) hPr.poner(colLet(3 + c2) + rn, neg.dist[c2] ? neg.dist[c2] : null, { s: hPr.estilo(colLet(3 + c2) + FILA_NEG_MODELO) });
        hPr.poner('N' + rn, { f: 'SUM(C' + rn + ':M' + rn + ')' }, { s: hPr.estilo('N' + FILA_NEG_MODELO) });
        hPr.poner('O' + rn, { f: '(C' + rn + '+D' + rn + '+E' + rn + ')/N' + rn }, { s: hPr.estilo('O' + FILA_NEG_MODELO) });
        hPr.poner('P' + rn, 'Menos de 2 días (no suma en el total)', { s: hPr.estilo('P' + FILA_NEG_MODELO) });
      }

      /* TEMO, eXCEL temo, Eficiencia y Cumplimiento de Presupuesto */
      var b = TEMO_BLOQUE[i], tec = ((m.temo || {}).tecnicos || []).map(function (t) { return Object.assign({}, t); });
      if (!b) { avisos.push('La plantilla no tiene bloque TEMO para ' + MES_MAY[i] + '.'); continue; }
      tec.forEach(function (t) {
        var ced = String(t.cedula || '').replace(/\D/g, '');
        t.nombreXls = (ced && nombresPlantilla[ced]) || (datos.nombre ? datos.nombre(t.cedula, t.nombre) : t.nombre);
      });

      // Tabla de MO por técnico (eXCEL temo): nombre, MO no percibida, MO percibida.
      var hX = await L.hoja('eXCEL temo'), x0 = 1 + 4 * i, xA = colLet(x0), xB = colLet(x0 + 1), xC = colLet(x0 + 2);
      var mA = 'AK', mB = 'AL', mC = 'AM'; // octubre sirve de modelo de formato
      hX.poner(xA + '1', MES_MAY[i], { s: hX.estilo(mA + '1') });
      hX.poner(xB + '2', 'NO PERCIBIDA', { s: hX.estilo(mB + '2') }); hX.poner(xC + '2', 'MO PERCIBIDA', { s: hX.estilo(mC + '2') });
      hX.poner(xA + '3', 'Etiquetas de fila', { s: hX.estilo(mA + '3') });
      hX.poner(xB + '3', 'Suma de Otorgado por Garantía', { s: hX.estilo(mB + '3') }); hX.poner(xC + '3', 'Suma de Facturado', { s: hX.estilo(mC + '3') });
      var lista = tec.filter(function (t) { return t.nombreXls; }).sort(function (a, z) { return a.nombreXls < z.nombreXls ? -1 : 1; });
      for (var rr = 4; rr <= 45; rr++) { hX.poner(xA + rr, null); hX.poner(xB + rr, null); hX.poner(xC + rr, null); }
      lista.forEach(function (t, j) {
        var fila = 4 + j;
        hX.poner(xA + fila, t.nombreXls, { s: hX.estilo(mA + '5') });
        hX.poner(xB + fila, num(t.moNoPercibida), { s: hX.estilo(mB + '5') });
        hX.poner(xC + fila, num(t.moPercibida), { s: hX.estilo(mC + '5') });
      });
      var xTot = 4 + lista.length;
      hX.poner(xA + xTot, 'Total general', { s: hX.estilo(mA + '22') });
      hX.poner(xB + xTot, { f: 'SUM(' + xB + '4:' + xB + (xTot - 1) + ')' }, { s: hX.estilo(mB + '22') });
      hX.poner(xC + xTot, { f: 'SUM(' + xC + '4:' + xC + (xTot - 1) + ')' }, { s: hX.estilo(mC + '22') });
      var rango = "'eXCEL temo'!$" + xA + '$4:$' + xC + '$' + xTot;

      var hT = await L.hoja('TEMO'), efCol = 'Eficiencia!$' + colE + '$4';
      hT.poner('M' + b.tmo, tmo);
      hT.poner('E' + b.cHdr, 'Horas Disponibles', { s: hT.estilo('E' + (TEMO_MODELO_C - 1)) });
      hT.poner('F' + b.cHdr, 'Alistamientos', { s: hT.estilo('F' + (TEMO_MODELO_C - 1)) });
      var grupos = [
        { filas: b.ab, lista: tec.filter(function (t) { return t.tipo === 'A' || t.tipo === 'B'; }), modelo: TEMO_MODELO_AB, esC: false },
        { filas: b.c, lista: tec.filter(function (t) { return t.tipo === 'C'; }), modelo: TEMO_MODELO_C, esC: true }
      ];
      grupos.forEach(function (g) {
        var cupo = g.filas[1] - g.filas[0] + 1;
        if (g.lista.length > cupo) avisos.push(MES_MAY[i] + ': no cupieron en la hoja TEMO ' + g.lista.slice(cupo).map(function (t) { return t.nombreXls; }).join(', ') + '.');
        for (var j = 0; j < cupo; j++) {
          var r = g.filas[0] + j, t = g.lista[j], s = function (col) { return hT.estilo(col + g.modelo); };
          if (!t) { 'BCDEFGHIJK'.split('').forEach(function (col) { hT.poner(col + r, null); }); continue; }
          var ced = String(t.cedula || '').replace(/\D/g, '');
          hT.poner('B' + r, t.tipo, { s: s('B') });
          hT.poner('C' + r, ced ? Number(ced) : null, { s: s('C') });
          hT.poner('D' + r, t.nombreXls, { s: s('D') });
          hT.poner('E' + r, num(t.horas), { s: s('E') });
          hT.poner('F' + r, g.esC && t.alistamientos ? t.alistamientos : null, { s: s('F') });
          hT.poner('G' + r, { f: 'IFERROR(VLOOKUP(D' + r + ',' + rango + ',3,FALSE),0)' }, { s: s('G') });
          hT.poner('H' + r, { f: '+G' + r + '+I' + r }, { s: s('H') });
          hT.poner('I' + r, { f: 'IFERROR(VLOOKUP(D' + r + ',' + rango + ',2,FALSE),0)' }, { s: s('I') });
          hT.poner('J' + r, { f: 'IF(E' + r + '>0,H' + r + '/E' + r + ',"")' }, { s: s('J') });
          hT.poner('K' + r, { f: g.esC ? 'IF(E' + r + '>0,(H' + r + '/' + efCol + '+F' + r + '*0.7)/E' + r + ',"")' : 'IF(E' + r + '>0,J' + r + '/' + efCol + ',"")' }, { s: s('K') });
        }
      });
      var h0 = b.ab[0] - 1, cFin = b.c[1] + 1;
      hT.poner('G' + b.tot, { f: '+SUM(G' + h0 + ':G' + cFin + ')' });
      hT.poner('I' + b.tot, { f: 'SUM(H' + h0 + ':H' + cFin + ')' });
      hT.poner('G' + (b.tot + 1), { f: 'AVERAGEIF(J' + b.ab[0] + ':J' + b.ab[1] + ',">0")' });
      hT.poner('I' + (b.tot + 1), { f: 'SUM(I' + h0 + ':I' + cFin + ')' });
      hT.poner('G' + (b.tot + 2), { f: 'AVERAGEIF(J' + b.c[0] + ':J' + b.c[1] + ',">0")' });

      var hE = await L.hoja('Eficiencia');
      hE.poner(colE + '3', { f: '+TEMO!G' + (b.tot + 1) }); hE.poner(colE + '4', tmo);

      var hC = await L.hoja('Cumplimiento de Presupuesto');
      hC.poner(colE + '3', num(f.labor)); // MO oficial del reporte Facturación Servicio Técnico
      hC.poner(colE + '5', { f: '+TEMO!I' + (b.tot + 1) }, { s: hC.estilo('N5') });
    }
    await L.guardar();
    return { avisos: avisos };
  }

  var api = { llenar: llenar, _desplazar: desplazar };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else raiz.KPIPlantilla = api;
})(this);
