import ExcelJS from "exceljs";
import path from "node:path";

const BRAND = "FF962E33";
const DARK = "FF1E2227";
const GRAY = "FFD9D4CC";
const PAPER = "FFF3F0EB";
const thin = { style: "thin", color: { argb: GRAY } };
const border = { top: thin, left: thin, bottom: thin, right: thin };
const fill = argb => ({ type: "pattern", pattern: "solid", fgColor: { argb } });

const wb = new ExcelJS.Workbook();
wb.creator = "GSA ITE Anual";

function title(ws, ref, text, sub, lastCol) {
  ws.mergeCells(ref);
  const c = ws.getCell(ref.split(":")[0]);
  c.value = text;
  c.font = { name: "Calibri", size: 16, bold: true, color: { argb: "FFFFFFFF" } };
  c.fill = fill(BRAND);
  c.alignment = { vertical: "middle", indent: 1 };
  ws.getRow(1).height = 34;
  if (sub) {
    ws.mergeCells(`A2:${lastCol}2`);
    ws.getCell("A2").value = sub;
    ws.getCell("A2").font = { name: "Calibri", size: 10, color: { argb: "FF555555" } };
    ws.getCell("A2").alignment = { vertical: "middle", indent: 1 };
  }
}

function field(ws, r, label, value, lastCol = "D") {
  const lc = ws.getCell(`A${r}`);
  lc.value = label;
  lc.font = { name: "Calibri", size: 10, bold: true, color: { argb: "FF555555" } };
  lc.fill = fill(PAPER);
  lc.border = border;
  ws.mergeCells(`B${r}:${lastCol}${r}`);
  for (let c = 2; c <= ws.getColumn(lastCol).number; c++) ws.getCell(r, c).border = border;
  const vc = ws.getCell(`B${r}`);
  vc.value = value;
  vc.font = { name: "Calibri", size: 10 };
  vc.alignment = { vertical: "middle", indent: 1 };
}

/* Datos generales */
const dg = wb.addWorksheet("Datos generales", { views: [{ showGridLines: false }] });
dg.columns = [{ width: 32 }, { width: 26 }, { width: 22 }, { width: 22 }];
title(dg, "A1:D1", "TOMA DE DATOS · ITE ESTANTERÍAS 2025", "Plantilla de ejemplo · GSA · Gestión de Sistemas de Almacenaje", "D");
field(dg, 4, "Cliente", "Logística Ejemplo S.L.");
field(dg, 5, "Centro / almacén", "Almacén Valencia");
field(dg, 6, "Dirección", "Pol. Ind. Norte, C/ Ejemplo 12, Valencia");
field(dg, 7, "Fecha de inspección", new Date(2025, 5, 12));
field(dg, 8, "Técnico inspector", "Técnico GSA");
field(dg, 9, "Normativa aplicada", "UNE 58014:2010 · UNE-EN 15635");
field(dg, 11, "Tipo de estantería", "Paletización convencional");
field(dg, 12, "Altura máxima (m)", 10.5);
field(dg, 13, "Nº de zonas", 2);
field(dg, 14, "Pasillo de trabajo (m)", 3.6);
field(dg, 16, "Observaciones generales", "Almacén en buen estado general. Revisar señalización de pasillos.");
dg.getCell("B7").numFmt = "dd/mm/yyyy";
dg.getCell("B12").numFmt = "0.0";
dg.mergeCells("A17:D19");
dg.getCell("A17").value =
  "Columnas: Zona · Estantería · Nivel · Ubicación · Componente · Daño · Severidad (Rojo/Naranja/Amarillo/Verde) · Acción · Observaciones. Actualizar los valores de este año directamente en este Excel.";
dg.getCell("A17").alignment = { wrapText: true, vertical: "top" };
dg.getCell("A17").font = { name: "Calibri", size: 9, italic: true, color: { argb: "FF777777" } };

/* Hojas por zona */
const headers = ["Zona", "Estantería", "Nivel", "Ubicación", "Componente", "Daño", "Severidad", "Acción", "Observaciones"];
const widths = [8, 11, 8, 11, 22, 24, 12, 26, 36];
const rows = {
  "Zona 1": [
    [1, 3, 4, "Cuerpo B", "Larguero", "Abolladura", "Amarillo", "Vigilar en próxima inspección", "~15 mm, sin pérdida de carga"],
    [1, 7, 2, "Frente", "Protección de montante", "Falta de protección", "Naranja", "Instalar protección", "Columna expuesta a impactos"],
    [1, 12, 1, "Placa base", "Placa de base", "Corrosión / óxido", "Amarillo", "Tratar corrosión", "Manchas en base de montante"],
  ],
  "Zona 2": [
    [2, 2, 3, "Lado A", "Montante", "Abolladura", "Rojo", "Descargar y precintar", "~60 mm, afecta al pandeo. Descargar nivel 3"],
    [2, 5, 2, "Frente", "Barra de seguridad de larguero", "Falta de barra de seguridad", "Naranja", "Instalar barra de seguridad", "2 largueros sin barra"],
    [2, 9, 4, "Cuerpo A", "Larguero", "Larguero desplazado", "Amarillo", "Comprobar enclavamiento", "Separación de 5 mm respecto al conector"],
    [2, 9, 1, "Pasillo", "Señalización de carga", "Falta de señalización", "Verde", "Sin acción", "Cartel pendiente de actualizar por el cliente"],
  ],
};

for (const [name, data] of Object.entries(rows)) {
  const ws = wb.addWorksheet(name, { properties: { tabColor: { argb: "FF1E2227" } }, views: [{ showGridLines: false }] });
  ws.columns = widths.map(w => ({ width: w }));
  title(ws, "A1:I1", `REGISTRO DE DAÑOS · ${name.toUpperCase()} · ITE 2025`, "Logística Ejemplo S.L. — Almacén Valencia", "I");
  headers.forEach((h, i) => {
    const c = ws.getCell(4, i + 1);
    c.value = h;
    c.font = { name: "Calibri", size: 10, bold: true, color: { argb: "FFFFFFFF" } };
    c.fill = fill(DARK);
    c.alignment = { vertical: "middle", wrapText: true };
    c.border = border;
  });
  ws.getRow(4).height = 24;
  data.forEach((row, ri) => {
    row.forEach((v, ci) => {
      const c = ws.getCell(5 + ri, ci + 1);
      c.value = v;
      c.font = { name: "Calibri", size: 10 };
      c.border = border;
      c.alignment = { vertical: "middle", wrapText: true };
    });
  });
  // filas vacías para rellenar en la inspección del próximo año
  for (let ri = data.length; ri < data.length + 10; ri++) {
    for (let ci = 1; ci <= headers.length; ci++) ws.getCell(5 + ri, ci).border = border;
  }
  ws.views = [{ showGridLines: false, state: "frozen", ySplit: 4 }];
}

/* Resumen con fórmulas */
const rs = wb.addWorksheet("Resumen", { views: [{ showGridLines: false }] });
rs.columns = [{ width: 26 }, { width: 14 }, { width: 14 }, { width: 14 }];
title(rs, "A1:D1", "RESUMEN ITE 2025", "Logística Ejemplo S.L. — Almacén Valencia", "D");
["Severidad", "Zona 1", "Zona 2", "Total"].forEach((h, i) => {
  const c = rs.getCell(4, i + 1);
  c.value = h;
  c.font = { bold: true, color: { argb: "FFFFFFFF" } };
  c.fill = fill(DARK);
  c.border = border;
  c.alignment = { horizontal: "center" };
});
["Rojo", "Naranja", "Amarillo", "Verde"].forEach((s, i) => {
  const r = 5 + i;
  rs.getCell(r, 1).value = s;
  rs.getCell(r, 1).border = border;
  for (let z = 0; z < 2; z++) {
    const sheet = `'Zona ${z + 1}'`;
    rs.getCell(r, 2 + z).value = { formula: `COUNTIF(${sheet}!$G$5:$G$100,A${r})` };
    rs.getCell(r, 2 + z).border = border;
    rs.getCell(r, 2 + z).alignment = { horizontal: "center" };
  }
  rs.getCell(r, 4).value = { formula: `SUM(B${r}:C${r})` };
  rs.getCell(r, 4).border = border;
  rs.getCell(r, 4).alignment = { horizontal: "center" };
  rs.getCell(r, 4).font = { bold: true };
});

const out = path.resolve("client/public/ejemplo-ITE-2025.xlsx");
await wb.xlsx.writeFile(out);
console.log("ok", out);
