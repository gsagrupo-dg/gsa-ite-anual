/** PDF del Anexo II, con la misma maquetación que el que se monta a mano. */
import { jsPDF, GState } from "jspdf";
import type { AnexoModel, AnexoRow, AnexoSheetModel, Img } from "./anexo";

const W = 595.28;
const H = 841.89;
const X = 54;
const TW = W - X - 36;
const BOTTOM = H - 48;
const BLUE: [number, number, number] = [157, 195, 230];
const FOOTER = "Este documento es propiedad de G.S.A., S.L., y por tanto queda prohibida su reproducción total o parcial";

type Doc = jsPDF;

function image(doc: Doc, img: Img, x: number, y: number, w: number, h: number) {
  doc.addImage(img.bytes, img.bytes[0] === 0x89 ? "PNG" : "JPEG", x, y, w, h);
}

/** Imagen ajustada y centrada en una caja; devuelve la altura que ocupa. */
function fit(doc: Doc, img: Img, x: number, y: number, boxW: number, boxH: number, framed = false) {
  const k = Math.min(boxW / img.width, boxH / img.height);
  const w = img.width * k;
  const h = img.height * k;
  const left = x + (boxW - w) / 2;
  if (framed) {
    doc.setFillColor(170, 170, 170);
    doc.rect(left - 1, y + 2, w + 6, h + 4, "F");
    doc.setFillColor(255, 255, 255);
    doc.rect(left - 3, y - 3, w + 6, h + 6, "F");
  }
  image(doc, img, left, y, w, h);
  return h;
}

function text(doc: Doc, value: string, x: number, y: number, size = 8, bold = false, align: "left" | "center" | "right" = "left") {
  doc.setFont("helvetica", bold ? "bold" : "normal");
  doc.setFontSize(size);
  doc.text(value, x, y, { align });
}

function letterhead(doc: Doc, model: AnexoModel) {
  if (model.logo) fit(doc, model.logo, X, 24, 141.75, 66);
  const right = W - 40;
  text(doc, "Nº INFORME;", right, 44, 9, false, "right");
  doc.setLineWidth(0.5);
  doc.line(right - doc.getTextWidth("Nº INFORME;"), 46, right, 46);
  text(doc, model.informe, right, 56, 9, false, "right");
  text(doc, "INSPECCIÓN TÉCNICA DE ALMACENES", right, 68, 9, false, "right");
}

function cover(doc: Doc, model: AnexoModel) {
  if (model.watermark) {
    doc.saveGraphicsState();
    doc.setGState(new GState({ opacity: 0.14 }));
    fit(doc, model.watermark, 34, 170, 528, 528);
    doc.restoreGraphicsState();
  }
  letterhead(doc, model);
  text(doc, "ANEXO II", W / 2, 170, 18, true, "center");
  text(doc, "DETALLE RESULTADOS INSPECCIÓN", W / 2, 205, 15, true, "center");
  if (model.clientLogo) fit(doc, model.clientLogo, W / 2 - 100, 235, 200, 90);
  text(doc, model.client, W / 2, 365, 15, true, "center");
  text(doc, model.centre, W / 2, 386, 15, false, "center");
  let photoBottom = 0;
  if (model.cover) photoBottom = 425 + fit(doc, model.cover, W / 2 - 150, 425, 300, 250, true);
  if (model.stamp) fit(doc, model.stamp, 100, (photoBottom || 640) - 45, 80, 80);
}

function band(doc: Doc, y: number, label: string) {
  doc.setFillColor(...BLUE);
  doc.rect(X, y, TW, 14, "FD");
  text(doc, label, X + TW / 2, y + 10, 8, true, "center");
  return y + 14;
}

function field(doc: Doc, label: string, value: string, x: number, y: number) {
  text(doc, label, x, y, 7, true);
  const at = x + doc.getTextWidth(label) + 4;
  text(doc, value, at, y, 7.5);
}

function location(doc: Doc, model: AnexoModel, shelf: AnexoSheetModel) {
  const c = shelf.cells;
  text(doc, model.client, X, 128, 9, true);
  text(doc, model.centre, X + 260, 128, 9, true);
  if (model.clientLogo) fit(doc, model.clientLogo, W - 150, 100, 105, 45);

  doc.setLineWidth(0.6);
  let y = band(doc, 158, "LOCALIZACIÓN, TIPO ESTANTERÍA");
  doc.rect(X, y, TW, 38);
  field(doc, "ZONA:", c.C8 ?? "", X + 6, y + 11);
  field(doc, "ESTANTERÍAS Nº:", c.C9 ?? "", X + 6, y + 22);
  field(doc, "Nº MÓDULOS:", c.C10 ?? "", X + 6, y + 33);
  field(doc, "DISTRIBUCIÓN:", c.F10 ?? "", X + 110, y + 33);
  field(doc, "TIPO ESTANTERÍA:", c.N8 ?? "", X + 320, y + 11);
  text(doc, c.K9 ?? "", X + 320, y + 22, 7.5);
  y = band(doc, y + 38, "GEOMETRÍA ESTANTERÍA (mm.)");
  doc.rect(X, y, TW, 30);
  const col = (label: string, value: string, x: number) => {
    text(doc, label, x, y + 11, 7, true, "center");
    text(doc, value, x, y + 24, 7.5, false, "center");
  };
  text(doc, "BASTIDOR:", X + 6, y + 24, 7, true);
  col("ALTURA", c.C13 ?? "", X + 90);
  col("ANCHURA", c.E13 ?? "", X + 150);
  col("PERFIL", c.H13 ?? "", X + 225);
  text(doc, "LARGUERO:", X + 285, y + 24, 7, true);
  col("PERFIL", c.M13 ?? "", X + 380);
  col("LONGITUD", c.O13 ?? "", X + 455);
  y += 30;
  doc.rect(X, y, TW, 28);
  text(doc, "NIVELES (mm)", X + 6, y + 18, 7, true);
  ["C17", "D17", "E17", "F17", "G17", "H17", "I17"].forEach((ref, i) => {
    if (!c[ref]) return;
    text(doc, i ? `${i}º` : "SUELO", X + 100 + i * 42, y + 11, 7, true, "center");
    text(doc, c[ref], X + 100 + i * 42, y + 22, 7.5, false, "center");
  });
  return y + 28;
}

function columns(hasSection: boolean): { key: keyof AnexoRow; title: string; w: number }[] {
  const cols: { key: keyof AnexoRow; title: string; w: number }[] = [
    { key: "estado", title: "ESTADO", w: 40 },
    { key: "dano", title: "PTO. INSPECCIÓN / TIPO DAÑO", w: 150 },
    { key: "medida", title: "MEDIDA (mm)", w: 48 },
    { key: "seccion", title: "SECCIÓN", w: 44 },
    { key: "modulo", title: "Nº MÓDULO", w: 48 },
    { key: "dt", title: "D/T", w: 24 },
    { key: "lado", title: "Dch. /Izq.", w: 30 },
    { key: "nivel", title: "NIVEL", w: 32 },
    { key: "unidades", title: "UNID.", w: 28 },
    { key: "foto", title: "FOTO/INFO", w: 48 },
  ];
  const used = cols.filter(c => hasSection || c.key !== "seccion");
  const total = used.reduce((a, c) => a + c.w, 0);
  return used.map(c => ({ ...c, w: (c.w * TW) / total }));
}

function tableRow(doc: Doc, y: number, cols: ReturnType<typeof columns>, values: string[], header = false) {
  doc.setFont("helvetica", header ? "bold" : "normal");
  doc.setFontSize(header ? 6.5 : 7);
  const lines: string[][] = cols.map((c, i) => doc.splitTextToSize(values[i] ?? "", c.w - 4));
  const h = Math.max(header ? 22 : 13, Math.max(...lines.map(l => l.length)) * 8.5 + 4);
  let x = X;
  cols.forEach((c, i) => {
    if (header) {
      doc.setFillColor(...BLUE);
      doc.rect(x, y, c.w, h, "FD");
    } else doc.rect(x, y, c.w, h);
    const center = header || c.key !== "dano";
    const top = y + h / 2 - ((lines[i].length - 1) * 8.5) / 2 + 2.5;
    doc.text(lines[i], center ? x + c.w / 2 : x + 3, top, { align: center ? "center" : "left", lineHeightFactor: 1.2 });
    x += c.w;
  });
  return y + h;
}

function label(doc: Doc, value: string, x: number, y: number) {
  text(doc, value, x, y, 9, false, "center");
}

/** Dibuja una estantería: ficha, no conformidades y fotos. */
function shelfPages(doc: Doc, model: AnexoModel, shelf: AnexoSheetModel) {
  const newPage = () => {
    doc.addPage();
    letterhead(doc, model);
  };
  newPage();
  const cols = columns(shelf.hasSection);
  const head = (y: number) => tableRow(doc, band(doc, y, "DESCRIPCIÓN NO CONFORMIDADES"), cols, cols.map(c => c.title), true);
  let y = head(location(doc, model, shelf));
  for (const row of shelf.rows) {
    if (y > BOTTOM - 24) {
      newPage();
      y = head(110);
    }
    y = tableRow(doc, y, cols, cols.map(c => row[c.key]));
  }

  const { general, details } = shelf;
  const beside = details.length <= 4 && BOTTOM - y >= 250;
  if (general) {
    if (BOTTOM - y < 180) {
      newPage();
      y = 110;
    }
    const boxH = Math.min(300, BOTTOM - y - 40);
    if (beside && details.length) fit(doc, general, X, y + 30, 240, boxH, true);
    else fit(doc, general, X + 60, y + 30, TW - 120, boxH, true);
  }
  if (beside) {
    details.forEach((d, i) => {
      const perRow = general ? 2 : 3;
      const boxW = general ? 112 : 150;
      const x = (general ? X + 260 : X + 10) + (i % perRow) * (boxW + 12);
      const top = y + 40 + Math.floor(i / perRow) * 150;
      label(doc, d.label, x + boxW / 2, top - 8);
      fit(doc, d.img, x, top, boxW, 125, true);
    });
    return;
  }
  details.forEach((d, i) => {
    const pos = i % 9;
    if (!pos) {
      newPage();
      band(doc, 110, "IMG");
    }
    const x = X + 12 + (pos % 3) * 170;
    const top = 160 + Math.floor(pos / 3) * 205;
    label(doc, d.label, x + 75, top - 8);
    fit(doc, d.img, x, top, 150, 170, true);
  });
}

export function anexoPdf(model: AnexoModel): Uint8Array {
  const doc = new jsPDF({ unit: "pt", format: "a4", compress: true });
  cover(doc, model);
  for (const shelf of model.shelves) shelfPages(doc, model, shelf);
  const pages = doc.getNumberOfPages();
  for (let i = 1; i <= pages; i++) {
    doc.setPage(i);
    text(doc, FOOTER, X, H - 24, 7);
    text(doc, String(i), W - 40, H - 24, 8, false, "right");
  }
  return new Uint8Array(doc.output("arraybuffer"));
}
