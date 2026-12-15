/* Llena las plantillas originales de proforma (privado / gobierno) con los datos
   de una cotización. Funciona en el navegador (window.buildProformaWorkbook) y en Node. */
(function (root) {
  "use strict";

  var MONEY = '"B/. "#,##0.00';
  var MONEY_ROW = '"B/. "#,##0.00;"-B/. "#,##0.00;""';

  var LAYOUT = {
    privado: {
      itemStart: 18, itemEnd: 30, lastRow: 47,
      // la fecha se mueve a F4:G4 (combinada) para que quepa "18 de noviembre de 2026"
      date: "F4", numLabel: "E5", numCell: "F5", numMerge: "F5:G5", numLabelStyleFrom: "E4", numCellStyleFrom: "F4",
      fields: {
        cotizadoA: "C11", contacto: "C12", telefonos: "C13", correo: "C14", direccion: "C15",
        cedulaRuc: "G11", vendedor: "G12", formaPago: "G13", validez: "G14"
      },
      totals: { sub: 33, desc: 34, sub2: 35, itbms: 36, total: 37 },
      below: {}
    },
    gobierno: {
      itemStart: 18, itemEnd: 35, lastRow: 49,
      date: "F4", numLabel: "E5", numCell: "F5", numMerge: "F5:G5", numLabelStyleFrom: "E4", numCellStyleFrom: "F4",
      fields: {
        entidad: "C11", contacto: "C12", direccion: "C13", telefono: "C14", email: "C15",
        vendedor: "G11", formaPago: "G12", validez: "G13", ruc: "G14"
      },
      totals: { sub: 37, desc: 38, sub2: 39, itbms: 40, total: 41 },
      // filas de "Condiciones de la oferta" (columna C) que están debajo de los productos
      below: {
        marca: 38, paisOrigen: 39, casaProductora: 40, condicionPago: 41,
        garantia: 42, tiempoEntrega: 43, lugarEntrega: 44
      }
    }
  };

  function cloneStyle(s) { return JSON.parse(JSON.stringify(s || {})); }

  function parseRange(r) {
    var m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(r);
    return m ? { c1: m[1], r1: +m[2], c2: m[3], r2: +m[4] } : null;
  }

  function mergeList(ws) {
    // ExcelJS guarda las combinaciones en ws._merges (clave = celda maestra)
    var out = [];
    var merges = ws._merges || {};
    Object.keys(merges).forEach(function (k) {
      var m = merges[k];
      var range = m && (m.range || (m.model && m.model.range) || (typeof m.toString === "function" ? m.toString() : null));
      if (typeof range !== "string" && m && m.tl !== undefined) {
        range = m.tl + ":" + m.br;
      }
      if (typeof range === "string" && range.indexOf(":") > 0) out.push(range.replace(/\$/g, ""));
    });
    return out;
  }

  function estimateLines(text, perLine) {
    return String(text).split("\n").reduce(function (s, p) {
      return s + Math.max(1, Math.ceil(p.length / perLine));
    }, 0);
  }

  function toExcelDate(iso) {
    var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso || "");
    if (!m) { var d = new Date(); return new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate())); }
    return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
  }

  /**
   * q = { tipo, numero, rev, fechaISO, values:{...}, lines:[{codigo,desc,cant,precio}],
   *       notas, totals:{subtotal, descuento, sub2, itbms, total}, embed: string|null }
   */
  function fillProforma(wb, q) {
    var L = JSON.parse(JSON.stringify(LAYOUT[q.tipo === "gobierno" ? "gobierno" : "privado"]));
    var ws = wb.worksheets[0];
    ws.name = "Proforma";
    // Sin cuadrícula de fondo (la plantilla de gobierno guarda esta opción en un formato
    // que la librería no reconoce, por eso se fija aquí para ambas).
    ws.views = [{ state: "normal", showGridLines: false, zoomScale: 100, zoomScaleNormal: 100 }];
    var v = q.values || {};
    var lines = (q.lines || []).filter(function (l) { return l && (l.codigo || l.desc || Number(l.precio)); });
    var notas = (q.notas || "").trim();

    // ---- cuántas filas de productos + notas necesitamos ----
    var DESC_CHARS = 58;      // caracteres aprox. por línea en DESCRIPCIÓN (C:D, Arial 9)
    var NOTE_CHARS = 118;     // caracteres aprox. por línea en el bloque de notas (B:G, Arial 8.5)
    var noteRows = 0;
    if (notas) {
      var nl = estimateLines("Notas: " + notas, NOTE_CHARS);
      noteRows = Math.max(1, Math.ceil((nl * 11.5 + 5) / 18));
    }
    var available = L.itemEnd - L.itemStart + 1;
    var needed = lines.length + noteRows;
    var extra = Math.max(0, needed - available);

    if (extra > 0) {
      // Se insertan filas después de la penúltima fila de productos (copiando su formato),
      // así la última fila conserva el borde de cierre de la tabla.
      var srcRow = L.itemEnd - 1;
      // 1) descombinar todo lo que queda debajo del punto de inserción
      var belowMerges = mergeList(ws).filter(function (r) {
        var p = parseRange(r); return p && p.r1 > srcRow;
      });
      belowMerges.forEach(function (r) { ws.unMergeCells(r); });
      // 2) insertar filas
      ws.duplicateRow(srcRow, extra, true);
      // 3) volver a combinar, desplazado
      belowMerges.forEach(function (r) {
        var p = parseRange(r);
        ws.mergeCells(p.c1 + (p.r1 + extra) + ":" + p.c2 + (p.r2 + extra));
      });
      // 4) combinar DESCRIPCIÓN (C:D) en las filas nuevas
      for (var nr = srcRow + 1; nr <= srcRow + extra; nr++) {
        try { ws.mergeCells("C" + nr + ":D" + nr); } catch (e) {}
        ws.getRow(nr).height = 18;
      }
      // 5) desplazar referencias
      L.itemEnd += extra;
      L.lastRow += extra;
      Object.keys(L.totals).forEach(function (k) { L.totals[k] += extra; });
      Object.keys(L.below).forEach(function (k) { L.below[k] += extra; });
    }

    // ---- encabezado: fecha y número de cotización ----
    if (q.tipo !== "gobierno") {
      // privado: "Fecha:" pasa a E4 y la fecha ocupa F4:G4 (como en la plantilla de gobierno)
      var lblSt = cloneStyle(ws.getCell("F4").style);
      var valSt = cloneStyle(ws.getCell("G4").style);
      var e4 = ws.getCell("E4"); e4.style = lblSt; e4.value = "Fecha:";
      var f4 = ws.getCell("F4"); f4.value = null; f4.style = valSt;
      ws.getCell("G4").value = null;
      try { ws.mergeCells("F4:G4"); } catch (e) {}
    }
    var dc = ws.getCell(L.date);
    dc.style = cloneStyle(dc.style);
    dc.value = toExcelDate(q.fechaISO);
    dc.numFmt = "yyyy-mm-dd";   // mismo formato que el número de cotización (año-mes-día)
    var numLabel = ws.getCell(L.numLabel);
    numLabel.style = cloneStyle(ws.getCell(L.numLabelStyleFrom).style);
    numLabel.value = "Cotización N°:";
    if (L.numMerge) { try { ws.mergeCells(L.numMerge); } catch (e) {} }
    var numCell = ws.getCell(L.numCell);
    numCell.style = cloneStyle(ws.getCell(L.numCellStyleFrom).style);
    numCell.numFmt = "@";
    numCell.value = (q.numero || "") + (q.rev ? "  ·  Rev. " + q.rev : "");

    // ---- datos del cliente y condiciones ----
    Object.keys(L.fields).forEach(function (k) {
      var val = v[k];
      if (val !== undefined && val !== null && String(val).trim() !== "") {
        ws.getCell(L.fields[k]).value = String(val);
      } else if (["vendedor", "formaPago", "validez"].indexOf(k) === -1) {
        ws.getCell(L.fields[k]).value = null;
      }
    });

    // ---- gobierno: condiciones de la oferta (+ lugar de entrega) ----
    if (q.tipo === "gobierno") {
      var labelStyle = cloneStyle(ws.getCell("B" + L.below.tiempoEntrega).style);
      var valueStyle = cloneStyle(ws.getCell("C" + L.below.tiempoEntrega).style);
      var lugarRow = L.below.lugarEntrega;
      var lb = ws.getCell("B" + lugarRow); lb.style = labelStyle; lb.value = "Lugar de entrega:";
      var lc = ws.getCell("C" + lugarRow); lc.style = valueStyle;
      Object.keys(L.below).forEach(function (k) {
        var val = v[k];
        if (val !== undefined && val !== null && String(val).trim() !== "") {
          ws.getCell("C" + L.below[k]).value = String(val);
        } else if (k === "lugarEntrega") {
          ws.getCell("C" + L.below[k]).value = null;
        }
      });
    }

    // ---- productos ----
    var row = L.itemStart;
    lines.forEach(function (l) {
      var cant = Number(l.cant) || 0, precio = Number(l.precio) || 0;
      ws.getCell("B" + row).value = l.codigo ? String(l.codigo) : null;
      var cd = ws.getCell("C" + row);
      cd.value = l.desc ? String(l.desc) : null;
      // los estilos de ExcelJS se comparten entre celdas: se clonan antes de modificarlos
      cd.style = cloneStyle(cd.style);
      cd.alignment = Object.assign({}, cd.alignment, { wrapText: true, vertical: "middle" });
      ws.getCell("E" + row).value = cant;
      var fp = ws.getCell("F" + row); fp.value = precio;
      fp.style = cloneStyle(fp.style); fp.numFmt = MONEY;
      var g = ws.getCell("G" + row);
      g.value = { formula: "E" + row + "*F" + row, result: Math.round(cant * precio * 100) / 100 };
      g.style = cloneStyle(g.style); g.numFmt = MONEY_ROW;
      var dl = estimateLines(l.desc || "", DESC_CHARS);
      ws.getRow(row).height = dl > 1 ? Math.max(18, dl * 11.5 + 5) : 18;
      row++;
    });

    // ---- notas: bloque combinado debajo de los productos ----
    if (noteRows > 0) {
      var ns = row, ne = row + noteRows - 1;
      for (var r = ns; r <= ne; r++) {
        // la columna TOTAL de esas filas no debe tener fórmula ni fondo gris
        ws.getCell("G" + r).value = null;
        try { ws.unMergeCells("C" + r + ":D" + r); } catch (e) {}
      }
      ws.mergeCells("B" + ns + ":G" + ne);
      var nc = ws.getCell("B" + ns);
      nc.style = cloneStyle(nc.style);
      nc.value = { richText: [
        { font: { name: "Arial", size: 8.5, bold: true, color: { argb: "FFC5000B" } }, text: "Notas: " },
        { font: { name: "Arial", size: 8.5, color: { argb: "FF262626" } }, text: notas }
      ] };
      nc.alignment = { wrapText: true, vertical: "top", horizontal: "left", indent: 0 };
      nc.fill = { type: "pattern", pattern: "none" };
      row = ne + 1;
    }

    // ---- filas vacías restantes: fórmula con resultado 0 en caché ----
    for (var er = row; er <= L.itemEnd; er++) {
      var ge = ws.getCell("G" + er);
      ge.value = { formula: "E" + er + "*F" + er, result: 0 };
    }

    // ---- totales (el descuento va como monto, nunca como porcentaje) ----
    var t = q.totals || {};
    var T = L.totals;
    ws.getCell("G" + T.sub).value = { formula: "SUM(G" + L.itemStart + ":G" + L.itemEnd + ")", result: t.subtotal || 0 };
    ws.getCell("G" + T.desc).value = -(Math.round((t.descuento || 0) * 100) / 100);
    ws.getCell("G" + T.sub2).value = { formula: "G" + T.sub + "+G" + T.desc, result: t.sub2 || 0 };
    ws.getCell("G" + T.itbms).value = { formula: "ROUND(G" + T.sub2 + "*7%,2)", result: Math.round((t.itbms || 0) * 100) / 100 };
    ws.getCell("G" + T.total).value = { formula: "G" + T.sub2 + "+G" + T.itbms, result: Math.round((t.total || 0) * 100) / 100 };

    // ---- página: carta, todo en una hoja ----
    ws.pageSetup = Object.assign({}, ws.pageSetup, {
      paperSize: 1, orientation: "portrait",
      fitToPage: true, fitToWidth: 1, fitToHeight: 1,
      horizontalCentered: true,
      printArea: "A1:H" + L.lastRow,
      margins: { left: 0.4, right: 0.4, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 }
    });

    // ---- datos ocultos para poder reabrir la cotización desde este Excel ----
    if (q.embed) {
      var hs = wb.addWorksheet("_cotizador");
      hs.state = "veryHidden";
      var CH = 30000;
      for (var i = 0, k = 1; i < q.embed.length; i += CH, k++) {
        hs.getCell("A" + k).value = q.embed.slice(i, i + CH);
      }
    }

    wb.calcProperties = Object.assign({}, wb.calcProperties, { fullCalcOnLoad: true });
    return wb;
  }

  /** Lee los datos ocultos de un Excel exportado por el cotizador (o null). */
  function readEmbedded(wb) {
    var hs = wb.getWorksheet("_cotizador");
    if (!hs) return null;
    var parts = [];
    for (var k = 1; k < 1000; k++) {
      var c = hs.getCell("A" + k).value;
      if (c === null || c === undefined || c === "") break;
      parts.push(String(c));
    }
    try { return JSON.parse(parts.join("")); } catch (e) { return null; }
  }

  var api = { fillProforma: fillProforma, readEmbedded: readEmbedded, LAYOUT: LAYOUT };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.ProformaExcel = api;
})(typeof window !== "undefined" ? window : this);
