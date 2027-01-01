/**
 * Actualiza el Anexo II (Excel) de la ITE anterior con los datos de este año.
 * Edita directamente el XML del libro para conservar logos, marca de agua y formato.
 */
import JSZip from "jszip";
import type { AnexoFields, CellEdit, InspectionElement, Severity, SheetEdits } from "./types";

export interface Img {
  bytes: Uint8Array;
  width: number;
  height: number;
  /** Giro (grados) y recorte (0-1) con que Excel muestra la imagen. */
  rot?: number;
  crop?: { l: number; t: number; r: number; b: number };
}

export interface ShelfInput {
  /** Hoja existente en el Excel anterior; null para una estantería nueva. */
  sheet: string | null;
  cells: Record<string, string>;
  general?: Img | null;
  rows: { element: InspectionElement; photos: Img[] }[];
}

export interface AnexoInput {
  template: ArrayBuffer | Uint8Array;
  informe?: string;
  /** Fecha de inspección, yyyy-mm-dd. */
  fecha?: string;
  cover?: Img | null;
  shelves: ShelfInput[];
  cellEdits?: SheetEdits;
}

export interface AnexoRow {
  estado: string;
  dano: string;
  medida: string;
  seccion: string;
  modulo: string;
  dt: string;
  lado: string;
  nivel: string;
  unidades: string;
  foto: string;
}

export interface AnexoSheetModel {
  name: string;
  cells: Record<string, string>;
  hasSection: boolean;
  rows: AnexoRow[];
  general: Img | null;
  details: { img: Img; label: string }[];
}

export interface AnexoModel {
  informe: string;
  client: string;
  centre: string;
  logo: Img | null;
  watermark: Img | null;
  clientLogo: Img | null;
  /** Sello de GSA sobre la foto de portada. */
  stamp: Img | null;
  cover: Img | null;
  shelves: AnexoSheetModel[];
}

export const HEADER_REFS = [
  "C8", "C9", "C10", "F10", "N8", "K9", "C13", "E13", "H13", "M13", "O13",
  "C17", "D17", "E17", "F17", "G17", "H17", "I17",
];

const COLS = "ABCDEFGHIJKLMNOPQRST";
const EMU_ROW = 190500;
const INTERNAL = "DATOS INTERNOS. NO IMPRMIR";
const FOOTER = "Este documento es propiedad de G.S.A., S.L., y por tanto queda prohibida su reproducción total o parcial";

export function severityFromText(value: string): Severity {
  const v = value.toLowerCase();
  if (v.includes("rojo") || v.includes("red")) return "rojo";
  if (v.includes("naranja") || v.includes("orange")) return "naranja";
  if (v.includes("verde") || v.includes("green")) return "verde";
  return "amarillo";
}

export function statusText(e: Pick<InspectionElement, "severidad" | "anexo">) {
  const raw = e.anexo?.estadoTexto;
  if (raw !== undefined && severityFromText(raw) === e.severidad) return raw;
  return e.severidad === "rojo" ? "ROJO" : e.severidad === "verde" ? "VERDE" : "AMBAR";
}

export function damageText(e: Pick<InspectionElement, "componente" | "dano">) {
  const { componente: c, dano: d } = e;
  return c && d && c !== d ? `${c} ${d}` : d || c;
}

/** Columnas (1 = A, 0 = no existe) a partir de los títulos de la fila ESTADO. */
export function anexoColumns(titles: string[]) {
  const t = titles.map(x => x.trim().toUpperCase());
  const find = (test: (s: string) => boolean, fallback: number) => {
    const i = t.findIndex(s => s && test(s));
    return i >= 0 ? i + 1 : fallback;
  };
  return {
    estado: find(s => s === "ESTADO", 1),
    dano: find(s => s.startsWith("PTO"), 2),
    medida: find(s => s.startsWith("MEDIDA"), 7),
    seccion: find(s => s.startsWith("SECC"), 0),
    modulo: find(s => s.includes("MÓDULO") || s.includes("MODULO"), 9),
    dt: find(s => s === "D/T", 12),
    lado: find(s => s.startsWith("DCH"), 13),
    nivel: find(s => s.startsWith("NIVEL"), 14),
    unidades: find(s => s.startsWith("UNID"), 15),
    foto: find(s => s.startsWith("FOTO"), 16),
  };
}

/* ---------- XML ---------- */

const escapeXml = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const unescapeXml = (s: string) =>
  s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(+n)).replace(/&amp;/g, "&");
const attr = (tag: string, name: string) => new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1];
const textRuns = (xml: string) => Array.from(xml.matchAll(/<t(?: [^>]*)?>([\s\S]*?)<\/t>/g), m => unescapeXml(m[1])).join("");

const colIndex = (c: string) => Array.from(c).reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const splitRef = (ref: string) => {
  const m = /^([A-Z]+)(\d+)$/.exec(ref)!;
  return { col: colIndex(m[1]), row: +m[2] };
};

const cellRe = (ref: string) => new RegExp(`<c r="${ref}"(?: [^>]*?)?(?:/>|>[\\s\\S]*?</c>)`);

function readCell(xml: string, ref: string, shared: string[]): string {
  const cell = cellRe(ref).exec(xml)?.[0];
  if (!cell) return "";
  const type = attr(cell.slice(0, cell.indexOf(">") + 1), "t");
  if (type === "inlineStr") return textRuns(cell).trim();
  const v = /<v>([\s\S]*?)<\/v>/.exec(cell)?.[1];
  if (v === undefined) return "";
  return (type === "s" ? shared[+v] ?? "" : unescapeXml(v)).trim();
}

const styleOf = (xml: string, ref: string) => {
  const cell = cellRe(ref).exec(xml)?.[0];
  return cell ? attr(cell.slice(0, cell.indexOf(">") + 1), "s") : undefined;
};

function ensureRow(xml: string, row: number): string {
  if (new RegExp(`<row r="${row}"[ />]`).test(xml)) return xml;
  xml = xml.replace("<sheetData/>", "<sheetData></sheetData>");
  const later = Array.from(xml.matchAll(/<row r="(\d+)"/g)).find(m => +m[1] > row);
  const at = later ? later.index! : xml.indexOf("</sheetData>");
  return `${xml.slice(0, at)}<row r="${row}"></row>${xml.slice(at)}`;
}

/** Escribe una celda conservando su estilo. Los números se guardan como número. */
function setCell(xml: string, ref: string, value: string | number | null, style?: string): string {
  const { col, row } = splitRef(ref);
  const found = cellRe(ref).exec(xml);
  const s = style ?? styleOf(xml, ref);
  const sa = s ? ` s="${s}"` : "";
  const text = value === null ? "" : String(value);
  const cell = !text
    ? `<c r="${ref}"${sa}/>`
    : typeof value === "number" || /^-?(0|[1-9]\d{0,8})(\.\d+)?$/.test(text)
      ? `<c r="${ref}"${sa}><v>${text}</v></c>`
      : `<c r="${ref}"${sa} t="inlineStr"><is><t xml:space="preserve">${escapeXml(text)}</t></is></c>`;
  if (found) return xml.slice(0, found.index) + cell + xml.slice(found.index + found[0].length);
  xml = ensureRow(xml, row);
  const rm = new RegExp(`<row r="${row}"(?: [^>]*?)?(?:/>|>[\\s\\S]*?</row>)`).exec(xml)!;
  let r = rm[0];
  if (r.endsWith("/>")) r = `${r.slice(0, -2)}></row>`;
  const later = Array.from(r.matchAll(/<c r="([A-Z]+)\d+"/g)).find(m => colIndex(m[1]) > col);
  const at = later ? later.index! : r.lastIndexOf("</row>");
  r = r.slice(0, at) + cell + r.slice(at);
  return xml.slice(0, rm.index) + r + xml.slice(rm.index + rm[0].length);
}

const merges = (xml: string) =>
  Array.from(xml.matchAll(/<mergeCell ref="([A-Z]+\d+):([A-Z]+\d+)"\s*\/>/g), m => ({ from: splitRef(m[1]), to: splitRef(m[2]), tag: m[0] }));

function setMerges(xml: string, keep: (m: ReturnType<typeof merges>[number]) => boolean, add: string[]) {
  const tags = [...merges(xml).filter(keep).map(m => m.tag), ...add.map(ref => `<mergeCell ref="${ref}"/>`)];
  const block = tags.length ? `<mergeCells count="${tags.length}">${tags.join("")}</mergeCells>` : "";
  if (/<mergeCells[\s\S]*?<\/mergeCells>/.test(xml)) return xml.replace(/<mergeCells[\s\S]*?<\/mergeCells>/, block);
  return xml.replace("</sheetData>", `</sheetData>${block}`);
}

/* ---------- Libro ---------- */

type Zip = JSZip;

async function read(zip: Zip, path: string) {
  return (await zip.file(path)?.async("string")) ?? "";
}

const dirOf = (p: string) => p.slice(0, p.lastIndexOf("/"));
const relsPath = (p: string) => `${dirOf(p)}/_rels/${p.slice(p.lastIndexOf("/") + 1)}.rels`;

function resolve(base: string, target: string) {
  if (target.startsWith("/")) return target.slice(1);
  const parts = dirOf(base).split("/");
  for (const seg of target.split("/")) {
    if (seg === "..") parts.pop();
    else if (seg !== ".") parts.push(seg);
  }
  return parts.join("/");
}

async function relations(zip: Zip, part: string) {
  const xml = await read(zip, relsPath(part));
  return Array.from(xml.matchAll(/<Relationship\s[^>]*?\/>/g), m => ({
    id: attr(m[0], "Id")!,
    type: attr(m[0], "Type")!.split("/").pop()!,
    target: attr(m[0], "Target")!,
    path: resolve(part, attr(m[0], "Target")!),
    tag: m[0],
  }));
}

async function workbookSheets(zip: Zip) {
  const wb = await read(zip, "xl/workbook.xml");
  const rels = await relations(zip, "xl/workbook.xml");
  return Array.from(wb.matchAll(/<sheet\s[^>]*?\/>/g), m => {
    const name = unescapeXml(attr(m[0], "name")!);
    const rid = attr(m[0], "r:id")!;
    return { name, rid, sheetId: +attr(m[0], "sheetId")!, path: rels.find(r => r.id === rid)!.path };
  });
}

async function sharedStrings(zip: Zip) {
  const xml = await read(zip, "xl/sharedStrings.xml");
  return Array.from(xml.matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g), m => textRuns((m[1] ?? "").replace(/<rPh[\s\S]*?<\/rPh>/g, "")));
}

const isEquipment = (xml: string, shared: string[]) =>
  readCell(xml, "A7", shared).toUpperCase().includes("LOCALIZACIÓN") && readCell(xml, "A18", shared).toUpperCase().includes("NO CONFORMIDADES");

const REPORT_NUMBER = /\d{2}\/\d{5}\/\d{2}\/\d{2}\/[A-Z]/;

async function load(template: ArrayBuffer | Uint8Array) {
  const zip = await JSZip.loadAsync(template);
  const shared = await sharedStrings(zip);
  const sheets = await workbookSheets(zip);
  const equipment: { name: string; path: string; xml: string }[] = [];
  for (const s of sheets) {
    const xml = await read(zip, s.path);
    if (isEquipment(xml, shared)) equipment.push({ name: s.name, path: s.path, xml });
  }
  return { zip, shared, sheets, equipment };
}

/** Estanterías y nº de informe del Excel anterior, para rellenar la pantalla. */
export async function readTemplate(template: ArrayBuffer | Uint8Array) {
  const { shared, equipment } = await load(template);
  return {
    informe: equipment.map(e => REPORT_NUMBER.exec(unescapeXml(e.xml))?.[0]).find(Boolean) ?? "",
    shelves: equipment.map(e => ({
      sheet: e.name,
      cells: Object.fromEntries(HEADER_REFS.map(ref => [ref, readCell(e.xml, ref, shared)])),
    })),
  };
}

/* ---------- Imágenes ---------- */

export function imageSize(b: Uint8Array): { width: number; height: number } {
  const u16 = (o: number) => (b[o] << 8) | b[o + 1];
  if (b[0] === 0x89) return { width: (u16(16) << 16) | u16(18), height: (u16(20) << 16) | u16(22) };
  if (b[0] === 0xff && b[1] === 0xd8) {
    let p = 2;
    while (p + 9 < b.length && b[p] === 0xff) {
      const m = b[p + 1];
      if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { width: u16(p + 7), height: u16(p + 5) };
      p += 2 + u16(p + 2);
    }
  }
  return { width: 4, height: 3 };
}

const ANCHOR = /<xdr:(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b[\s\S]*?<\/xdr:\1>/g;

async function pictures(zip: Zip, drawing: string) {
  const xml = await read(zip, drawing);
  const rels = await relations(zip, drawing);
  const out: { xml: string; row: number; area: number; rid: string; img: Img }[] = [];
  for (const m of Array.from(xml.matchAll(ANCHOR))) {
    const a = m[0];
    const rid = attr(/<a:blip\b[^>]*>/.exec(a)?.[0] ?? "", "r:embed");
    const media = rels.find(r => r.id === rid);
    const file = media && zip.file(media.path);
    if (!rid || !file) continue;
    const bytes = await file.async("uint8array");
    const ext = /<a:ext cx="(\d+)" cy="(\d+)"/.exec(a);
    const rect = /<a:srcRect\b[^>]*>/.exec(a)?.[0] ?? "";
    const frac = (n: string) => +(attr(rect, n) ?? 0) / 100000;
    out.push({
      xml: a,
      rid,
      row: +(/<xdr:from>[\s\S]*?<xdr:row>(\d+)</.exec(a)?.[1] ?? 0),
      area: ext ? +ext[1] * +ext[2] : 0,
      img: {
        bytes,
        ...imageSize(bytes),
        rot: +(attr(/<a:xfrm\b[^>]*>/.exec(a)?.[0] ?? "", "rot") ?? 0) / 60000,
        crop: rect ? { l: frac("l"), t: frac("t"), r: frac("r"), b: frac("b") } : undefined,
      },
    });
  }
  return out;
}

/** Añade imágenes y rótulos a un dibujo. */
class Drawing {
  private anchors: string[] = [];
  private rels: string[] = [];
  private n = 0;
  constructor(private zip: Zip, private path: string, private prefix: string) {}

  private media(img: Img) {
    const id = `rIdG${++this.n}`;
    const name = `${this.prefix}_${this.n}.${img.bytes[0] === 0x89 ? "png" : "jpeg"}`;
    this.zip.file(`xl/media/${name}`, img.bytes);
    this.rels.push(`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${name}"/>`);
    return id;
  }

  picture(img: Img, col: number, colOff: number, row: number, w: number, h: number) {
    const rid = this.media(img);
    const id = 500 + this.n;
    this.anchors.push(
      `<xdr:oneCellAnchor><xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>${colOff}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="${w}" cy="${h}"/>` +
        `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="Foto ${id}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
        `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="38100"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln>` +
        `<a:effectLst><a:outerShdw blurRad="63500" dist="38100" dir="2700000" algn="tl"><a:srgbClr val="000000"><a:alpha val="45000"/></a:srgbClr></a:outerShdw></a:effectLst></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`,
    );
  }

  label(text: string, col: number, colOff: number, row: number, w: number) {
    const id = 900 + this.anchors.length;
    const h = Math.round(1.5 * EMU_ROW);
    this.anchors.push(
      `<xdr:oneCellAnchor><xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>${colOff}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="${w}" cy="${h}"/>` +
        `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="Num ${id}"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>` +
        `<xdr:txBody><a:bodyPr wrap="square" anchor="ctr"/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="es-ES" sz="1000"/><a:t>${escapeXml(text)}</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>`,
    );
  }

  /** Quita las imágenes indicadas y guarda las nuevas (antes o después de las que quedan). */
  async save(remove: { xml: string }[], first = false) {
    let xml = await read(this.zip, this.path);
    for (const r of remove) xml = xml.replace(r.xml, () => "");
    const added = this.anchors.join("");
    xml = first && /<xdr:(two|one|absolute)/.test(xml)
      ? xml.replace(/<xdr:(two|one|absolute)/, m => added + m)
      : xml.replace("</xdr:wsDr>", () => `${added}</xdr:wsDr>`);
    this.zip.file(this.path, xml);
    let rels = await read(this.zip, relsPath(this.path));
    if (!rels) rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    for (const r of remove) {
      const rid = attr(/<a:blip\b[^>]*>/.exec(r.xml)?.[0] ?? "", "r:embed");
      if (rid && !xml.includes(`"${rid}"`)) rels = rels.replace(new RegExp(`<Relationship [^>]*Id="${rid}"[^>]*/>`), "");
    }
    this.zip.file(relsPath(this.path), rels.replace("</Relationships>", `${this.rels.join("")}</Relationships>`));
  }
}

function columnWidths(xml: string) {
  const widths = new Array<number>(30).fill(Math.round(10.7 * 7 * 9525));
  for (const m of Array.from(xml.matchAll(/<col\s[^>]*?\/>/g))) {
    for (let i = +attr(m[0], "min")!; i <= Math.min(+attr(m[0], "max")!, widths.length); i++) {
      widths[i - 1] = Math.round((+attr(m[0], "width")! * 7 + 5) * 9525);
    }
  }
  return widths;
}

/** Caja dentro del ancho A:Q, en fracciones; devuelve columna, desplazamiento y tamaño ajustado. */
function place(widths: number[], img: Img, xFrac: number, wFrac: number, rows: number) {
  const total = widths.slice(0, 17).reduce((a, b) => a + b, 0);
  const boxW = total * wFrac;
  const k = Math.min(boxW / img.width, (rows * EMU_ROW) / img.height);
  const w = Math.round(img.width * k);
  const h = Math.round(img.height * k);
  let x = Math.round(total * xFrac + (boxW - w) / 2);
  let col = 0;
  while (x >= widths[col]) x -= widths[col++];
  return { col, off: x, w, h };
}

/* ---------- Estanterías nuevas ---------- */

async function cloneSheet(zip: Zip, template: { path: string; xml: string }, baseName: string) {
  const sheets = await workbookSheets(zip);
  let n = 1;
  let i = 2;
  while (zip.file(`xl/worksheets/sheet${n}.xml`)) n++;
  const base = baseName.replace(/\s*\(\d+\)$/, "");
  while (sheets.some(s => s.name === `${base} (${i})`)) i++;
  const name = `${base} (${i})`;
  const path = `xl/worksheets/sheet${n}.xml`;
  let types = await read(zip, "[Content_Types].xml");
  const override = (part: string, type: string) => {
    types = types.replace("</Types>", `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.${type}+xml"/></Types>`);
  };

  const rels: string[] = [];
  for (const rel of await relations(zip, template.path)) {
    if (rel.type !== "drawing" && rel.type !== "vmlDrawing") continue;
    const ext = rel.type === "drawing" ? "xml" : "vml";
    let k = 1;
    while (zip.file(`xl/drawings/${rel.type}${k}.${ext}`)) k++;
    const copy = `xl/drawings/${rel.type}${k}.${ext}`;
    zip.file(copy, await zip.file(rel.path)!.async("uint8array"));
    const own = await read(zip, relsPath(rel.path));
    if (own) zip.file(relsPath(copy), own);
    if (rel.type === "drawing") override(copy, "drawing");
    rels.push(rel.tag.replace(rel.target, `../drawings/${rel.type}${k}.${ext}`));
  }
  const xml = template.xml
    .replace(/ xr:uid="[^"]*"/g, "")
    .replace(/ codeName="[^"]*"/g, "")
    .replace(/(<pageSetup\b[^>]*?) r:id="[^"]*"/, "$1")
    .replace(/ tabSelected="[^"]*"/g, "");
  zip.file(path, xml);
  zip.file(relsPath(path), `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join("")}</Relationships>`);
  override(path, "spreadsheetml.worksheet");
  zip.file("[Content_Types].xml", types);

  let k = 1;
  const wbRels = await read(zip, relsPath("xl/workbook.xml"));
  while (wbRels.includes(`Id="rId${k}"`)) k++;
  zip.file(relsPath("xl/workbook.xml"), wbRels.replace("</Relationships>", `<Relationship Id="rId${k}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${n}.xml"/></Relationships>`));
  const sheetId = Math.max(...sheets.map(s => s.sheetId)) + 1;
  zip.file("xl/workbook.xml", (await read(zip, "xl/workbook.xml")).replace("</sheets>", `<sheet name="${escapeXml(name)}" sheetId="${sheetId}" r:id="rId${k}"/></sheets>`));
  return { name, path, xml };
}

/* ---------- Página ---------- */

function pageSetup(xml: string, breaks: number[]) {
  if (!/<pageSetUpPr\b/.test(xml)) {
    if (/<sheetPr\b[^>]*\/>/.test(xml)) xml = xml.replace(/<sheetPr\b([^>]*?)\/>/, '<sheetPr$1><pageSetUpPr fitToPage="1"/></sheetPr>');
    else if (xml.includes("</sheetPr>")) xml = xml.replace("</sheetPr>", '<pageSetUpPr fitToPage="1"/></sheetPr>');
    else xml = xml.replace("<dimension ", '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ');
  } else {
    xml = xml.replace(/<pageSetUpPr\b[^>]*\/>/, '<pageSetUpPr fitToPage="1"/>');
  }
  xml = xml.replace(/<pageSetup\b[^>]*?\/>/, tag => tag.replace(/ fitTo(Width|Height)="\d+"/g, "").replace("/>", ' fitToWidth="1" fitToHeight="0"/>'));
  xml = xml.replace(/<rowBreaks[\s\S]*?<\/rowBreaks>/, "");
  if (breaks.length) {
    const block = `<rowBreaks count="${breaks.length}" manualBreakCount="${breaks.length}">${breaks.map(b => `<brk id="${b}" max="16383" man="1"/>`).join("")}</rowBreaks>`;
    xml = xml.replace(/<(drawing|legacyDrawing|legacyDrawingHF)\s/, m => block + m);
  }
  return xml;
}

function footer(xml: string) {
  const value = `<oddFooter>&amp;L&amp;7${escapeXml(FOOTER)}&amp;R&amp;8&amp;P</oddFooter>`;
  if (/<oddFooter[^>]*>[\s\S]*?&amp;G[\s\S]*?<\/oddFooter>/.test(xml)) return xml;
  if (/<oddFooter[\s\S]*?<\/oddFooter>|<oddFooter\/>/.test(xml)) return xml.replace(/<oddFooter[\s\S]*?<\/oddFooter>|<oddFooter\/>/, () => value);
  return xml.replace("</oddHeader>", () => `</oddHeader>${value}`);
}

async function printNames(zip: Zip, sheetName: string, lastRow: number, titles: boolean) {
  const sheets = await workbookSheets(zip);
  const id = sheets.findIndex(s => s.name === sheetName);
  const ref = `'${sheetName.replace(/'/g, "''")}'`;
  let wb = await read(zip, "xl/workbook.xml");
  if (!wb.includes("<definedNames>")) wb = wb.replace("</sheets>", "</sheets><definedNames></definedNames>");
  wb = wb.replace(new RegExp(`<definedName name="_xlnm\\.Print_(Area|Titles)" localSheetId="${id}"[^>]*>[\\s\\S]*?</definedName>`, "g"), "");
  const names =
    `<definedName name="_xlnm.Print_Area" localSheetId="${id}">${escapeXml(ref)}!$A$1:$Q$${lastRow}</definedName>` +
    (titles ? `<definedName name="_xlnm.Print_Titles" localSheetId="${id}">${escapeXml(ref)}!$1:$6</definedName>` : "");
  zip.file("xl/workbook.xml", wb.replace("</definedNames>", () => `${names}</definedNames>`));
}

/* ---------- Generación ---------- */

const PAGE_ROWS = 44; // filas que caben en la primera página
const IMG_BLOCK = 38; // filas de cada página "IMG" (3 filas de 3 fotos)

function toRow(element: InspectionElement, foto: string): AnexoRow {
  const a: AnexoFields = element.anexo ?? {};
  return {
    estado: statusText(element),
    dano: damageText(element),
    medida: a.medida ?? "",
    seccion: a.seccion ?? "",
    modulo: a.modulo ?? "",
    dt: a.dt ?? "",
    lado: a.lado ?? "",
    nivel: element.nivel,
    unidades: a.unidades ?? "",
    foto: foto || a.info || "",
  };
}

const continues = (e: InspectionElement) => e.estado === "abierto" || e.estado === "por_revisar";

export async function buildAnexo(input: AnexoInput): Promise<{ xlsx: Uint8Array; model: AnexoModel }> {
  const { zip, shared, sheets, equipment } = await load(input.template);
  if (!equipment.length) throw new Error("El Excel no es un Anexo II: no tiene hojas de estantería.");
  const portada = sheets.find(s => s.name === "PORTADA");
  const portadaXml = portada ? await read(zip, portada.path) : "";
  const model: AnexoModel = {
    informe: input.informe ?? "",
    client: readCell(portadaXml, "A18", shared),
    centre: readCell(portadaXml, "A20", shared),
    logo: null,
    watermark: null,
    clientLogo: null,
    stamp: null,
    cover: null,
    shelves: [],
  };

  // Logo y marca de agua de la cabecera (dibujo VML).
  const withHeader = portada ?? equipment[0];
  const vml = (await relations(zip, withHeader.path)).filter(r => r.type === "vmlDrawing");
  for (const v of vml) {
    const shapes = await read(zip, v.path);
    const images = await relations(zip, v.path);
    for (const m of Array.from(shapes.matchAll(/<v:shape id="(LH|CH)"[\s\S]*?<\/v:shape>/g))) {
      const rid = /o:relid="([^"]+)"/.exec(m[0])?.[1];
      const media = images.find(r => r.id === rid);
      if (!media) continue;
      const bytes = await zip.file(media.path)!.async("uint8array");
      model[m[1] === "LH" ? "logo" : "watermark"] = { bytes, ...imageSize(bytes) };
    }
  }

  // Estanterías nuevas: copia de la primera hoja, antes de modificar nada.
  const targets: { shelf: ShelfInput; name: string; path: string }[] = [];
  for (const shelf of input.shelves) {
    const existing = equipment.find(e => e.name === shelf.sheet);
    const sheet = existing ?? (await cloneSheet(zip, equipment[0], equipment[0].name));
    targets.push({ shelf, name: sheet.name, path: sheet.path });
  }

  // Estilos de fila: de una hoja cuya tabla ya tenga las celdas combinadas y con borde.
  const model21 = equipment.find(e => merges(e.xml).some(m => m.from.row === 21 && m.from.col === 2));
  const tableStyles = model21 ? Array.from(COLS.slice(0, 17), c => styleOf(model21.xml, `${c}21`)) : null;

  let prefix = 0;
  for (const { shelf, name, path } of targets) {
    let xml = await read(zip, path);
    const isNew = !equipment.some(e => e.path === path);

    // Correcciones hechas a mano en la pestaña Excel y cabecera de la estantería.
    for (const [key, edit] of Object.entries(input.cellEdits?.[name] ?? {}) as [string, CellEdit][]) {
      const [r, c] = key.split(":").map(Number);
      xml = setCell(xml, `${COLS[c - 1]}${r}`, edit.value);
    }
    for (const [ref, value] of Object.entries(shelf.cells)) {
      if (value !== readCell(xml, ref, shared)) xml = setCell(xml, ref, value);
    }

    // Tabla de no conformidades.
    let header = 19;
    for (let r = 15; r <= 30; r++) if (readCell(xml, `A${r}`, shared).toUpperCase() === "ESTADO") header = r;
    const first = header + 2;
    const covered = merges(xml).filter(m => m.from.row === header);
    const titles = Array.from(COLS, c => readCell(xml, `${c}${header}`, shared));
    const cols = anexoColumns(titles);
    const span = (col: number) => covered.find(m => m.from.col === col)?.to.col ?? col;
    const photoCol = span(cols.foto);
    const styles = tableStyles ?? Array.from(COLS.slice(0, 17), c => styleOf(xml, `${c}${first}`));

    let photo = 0;
    const rows: AnexoRow[] = [];
    const details: AnexoSheetModel["details"] = [];
    for (const { element, photos } of shelf.rows.filter(r => continues(r.element))) {
      const numbers = photos.map(img => {
        details.push({ img, label: String(++photo) });
        return photo;
      });
      const foto = numbers.length > 2 ? `${numbers[0]}-${numbers[numbers.length - 1]}` : numbers.join(", ");
      rows.push(toRow(element, foto));
    }

    // Vaciar la tabla anterior (y cualquier rótulo suelto bajo ella).
    for (const m of Array.from(xml.matchAll(/<c r="([A-Z]+)(\d+)"/g))) {
      if (+m[2] >= first) xml = setCell(xml, m[1] + m[2], null);
    }
    const added: string[] = [];
    rows.forEach((row, i) => {
      const n = first + i;
      const values: Record<number, string> = {};
      const put = (col: number, v: string) => {
        if (col) values[col] = v;
      };
      put(cols.estado, row.estado);
      put(cols.dano, row.dano);
      put(cols.medida, row.medida);
      put(cols.seccion, row.seccion);
      put(cols.modulo, row.modulo);
      put(cols.dt, row.dt);
      put(cols.lado, row.lado);
      put(cols.nivel, row.nivel);
      put(cols.unidades, row.unidades);
      values[photoCol] = row.foto;
      styles.forEach((style, c) => {
        xml = setCell(xml, `${COLS[c]}${n}`, values[c + 1] ?? null, style);
      });
      for (const m of covered) {
        if (m.from.col !== cols.foto && m.to.col > m.from.col) added.push(`${COLS[m.from.col - 1]}${n}:${COLS[m.to.col - 1]}${n}`);
      }
    });

    // Fotos: la general en la hoja; los detalles al lado o en páginas "IMG".
    const drawingRel = (await relations(zip, path)).find(r => r.type === "drawing");
    const old = drawingRel ? await pictures(zip, drawingRel.path) : [];
    const clientLogo = old.find(p => p.row < 20);
    if (clientLogo && !model.clientLogo) model.clientLogo = clientLogo.img;
    const oldPhotos = old.filter(p => p.row >= 20).sort((a, b) => b.area - a.area);
    // Sin foto general nueva se conserva la mayor del año anterior (las estanterías nuevas, no).
    const keep = shelf.general || isNew ? undefined : oldPhotos[0];
    const general = shelf.general ?? keep?.img ?? null;

    const widths = columnWidths(xml);
    const lastData = first + rows.length - 1;
    const top = Math.max(27, lastData + 4);
    const beside = !keep && details.length <= 4 && top <= PAGE_ROWS - 14;
    const drawing = drawingRel ? new Drawing(zip, drawingRel.path, `g${++prefix}`) : null;
    const breaks: number[] = [];
    let last = Math.max(49, lastData + 2);

    if (drawing && shelf.general) {
      const height = Math.max(10, Math.min(18, PAGE_ROWS + 1 - top));
      const p = beside && details.length ? place(widths, shelf.general, 0.06, 0.44, height) : place(widths, shelf.general, 0.2, 0.6, height);
      drawing.picture(shelf.general, p.col, p.off, top, p.w, p.h);
    }
    if (drawing && beside) {
      details.forEach((d, i) => {
        const p = general
          ? place(widths, d.img, 0.55 + (i % 2) * 0.22, 0.2, 7)
          : place(widths, d.img, 0.06 + (i % 3) * 0.31, 0.26, 9);
        const row = top + 2 + (general ? Math.floor(i / 2) : Math.floor(i / 3)) * (general ? 9 : 11);
        drawing.picture(d.img, p.col, p.off, row, p.w, p.h);
        drawing.label(d.label, p.col, p.off, row - 2, p.w);
      });
    } else if (drawing && details.length) {
      const start = Math.max(PAGE_ROWS + 1, lastData + 3);
      const barStyle = styleOf(xml, "A7");
      for (let page = 0; page * 9 < details.length; page++) {
        const bar = start + page * IMG_BLOCK;
        breaks.push(bar - 1);
        for (let r = bar; r < bar + IMG_BLOCK; r++) xml = ensureRow(xml, r);
        for (let c = 0; c < 17; c++) xml = setCell(xml, `${COLS[c]}${bar}`, c ? null : "IMG", barStyle);
        added.push(`A${bar}:Q${bar}`);
        details.slice(page * 9, page * 9 + 9).forEach((d, i) => {
          const p = place(widths, d.img, 0.06 + (i % 3) * 0.31, 0.26, 9);
          const row = bar + 6 + Math.floor(i / 3) * 11;
          drawing.picture(d.img, p.col, p.off, row, p.w, p.h);
          drawing.label(d.label, p.col, p.off, row - 2, p.w);
        });
        last = bar + IMG_BLOCK - 1;
      }
    }
    await drawing?.save(oldPhotos.filter(p => p !== keep));

    xml = setMerges(xml, m => m.from.row < first, added);
    xml = footer(pageSetup(xml, breaks));
    if (input.informe) xml = xml.replace(/<oddHeader[\s\S]*?<\/oddHeader>/, h => h.replace(new RegExp(REPORT_NUMBER, "g"), escapeXml(input.informe!)));
    xml = xml.replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="A1:Q${Math.max(last, 59)}"/>`);
    zip.file(path, xml);
    await printNames(zip, name, last, breaks.length > 0);

    model.informe ||= REPORT_NUMBER.exec(unescapeXml(xml))?.[0] ?? "";
    const strings = await sharedStrings(zip);
    model.shelves.push({
      name,
      cells: Object.fromEntries(HEADER_REFS.map(ref => [ref, readCell(xml, ref, strings)])),
      hasSection: cols.seccion > 0,
      rows,
      general,
      details,
    });
  }

  // Portada: foto nueva detrás del sello.
  if (portada) {
    const drawingRel = (await relations(zip, portada.path)).find(r => r.type === "drawing");
    if (drawingRel) {
      const old = await pictures(zip, drawingRel.path);
      model.clientLogo ??= old.find(p => p.row < 20)?.img ?? null;
      const photo = old.filter(p => p.row >= 20).sort((a, b) => b.area - a.area)[0];
      model.cover = input.cover ?? photo?.img ?? null;
      model.stamp = old.find(p => p.row >= 20 && p !== photo)?.img ?? null;
      if (input.cover) {
        const drawing = new Drawing(zip, drawingRel.path, "portada");
        const p = place(columnWidths(portadaXml), input.cover, 0.12, 0.42, 14);
        drawing.picture(input.cover, p.col, p.off, 23, p.w, p.h);
        await drawing.save(photo ? [photo] : [], true);
      }
    }
    zip.file(portada.path, footer(portadaXml));
  }

  // Hoja interna: informe y fecha de inspección.
  const internal = sheets.find(s => s.name === INTERNAL);
  if (internal) {
    let xml = await read(zip, internal.path);
    for (const m of Array.from(xml.matchAll(/<c r="([A-Z]+)(\d+)"/g))) {
      const label = readCell(xml, m[1] + m[2], shared).toUpperCase();
      if (input.informe && label.includes("CONTRATO") && !REPORT_NUMBER.test(label)) xml = setCell(xml, `H${m[2]}`, input.informe);
      if (input.fecha && label.includes("INSPECCIÓN REALIZA")) {
        xml = setCell(xml, `H${m[2]}`, (Date.parse(`${input.fecha}T00:00:00Z`) - Date.UTC(1899, 11, 30)) / 86400000);
      }
      if (input.fecha && label.includes("INFORME REALIZADO")) xml = setCell(xml, `H${m[2]}`, null);
    }
    zip.file(internal.path, xml);
  }

  await tidy(zip);
  return { xlsx: await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }), model };
}

/** Quita la cadena de cálculo y las imágenes sin uso, y declara los tipos de imagen. */
async function tidy(zip: Zip) {
  let types = await read(zip, "[Content_Types].xml");
  zip.remove("xl/calcChain.xml");
  types = types.replace(/<Override PartName="\/xl\/calcChain\.xml"[^>]*\/>/, "");
  const wbRels = await read(zip, relsPath("xl/workbook.xml"));
  zip.file(relsPath("xl/workbook.xml"), wbRels.replace(/<Relationship [^>]*Target="calcChain\.xml"[^>]*\/>/, ""));
  for (const [ext, mime] of [["jpeg", "image/jpeg"], ["png", "image/png"]]) {
    if (!types.includes(`Extension="${ext}"`)) types = types.replace("<Default ", `<Default Extension="${ext}" ContentType="${mime}"/><Default `);
  }
  zip.file("[Content_Types].xml", types);
  let used = "";
  for (const name of Object.keys(zip.files)) if (name.endsWith(".rels")) used += await read(zip, name);
  for (const name of Object.keys(zip.files)) {
    if (name.startsWith("xl/media/") && !zip.files[name].dir && !used.includes(name.slice("xl/media/".length))) zip.remove(name);
  }
}
