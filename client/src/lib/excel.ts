import ExcelJS from "exceljs";
import type { Workbook, Worksheet } from "exceljs";
import { diffWorkbooks, isResultSheet, compareInspections, type ExcelDiffRow, type ElementComparison } from "./compare";
import { editKey, parseInput } from "./grid";
import { forExcel, safeFilename } from "./images";
import {
  CHANGE_TYPES,
  SEVERITIES,
  SEVERITY_ORDER,
  STATUSES,
  changeTypeInfo,
  elementLocation,
  severityInfo,
  type ChangeType,
  type Inspection,
  type InspectionElement,
  type Photo,
  type Project,
  type SheetEdits,
} from "./types";

/* ---------- Constantes visuales ---------- */

const BRAND = "FF962E33";
const DARK = "FF1E2227";
const GRAY = "FFD9D4CC";
const PAPER = "FFF3F0EB";
const EDIT_HIGHLIGHT = "FFFFF59D";
const DIFF_HIGHLIGHT = "FFDDEBF7";

export const SHEET_NAMES = {
  summary: "ITE Resumen",
  comparison: "ITE Comparativa",
  registry: "ITE Registro daños",
  photos: "ITE Fotografías",
  excelChanges: "ITE Cambios Excel",
};

const fill = (argb: string): ExcelJS.Fill => ({ type: "pattern", pattern: "solid", fgColor: { argb } });
const thin = { style: "thin" as const, color: { argb: GRAY } };
const borderAll = { top: thin, left: thin, bottom: thin, right: thin };

function pad2(n: number) {
  return n < 10 ? `0${n}` : String(n);
}

export function formatFecha(iso: string) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso);
  if (!m) return iso;
  return `${m[3]}/${m[2]}/${m[1]}`;
}

function todayLabel() {
  const d = new Date();
  return `${pad2(d.getDate())}/${pad2(d.getMonth() + 1)}/${d.getFullYear()}`;
}

export function formatPhotoDateTime(timestamp: number) {
  const d = new Date(timestamp);
  return `${pad2(d.getDate())}/${pad2(d.getMonth() + 1)}/${d.getFullYear()} ${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
}

/* ---------- Carga y edición ---------- */

export async function loadWorkbook(buffer: ArrayBuffer): Promise<Workbook> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  return wb;
}

export function findSheet(wb: Workbook, name: string) {
  return wb.worksheets.find(ws => ws.name === name) ?? wb.worksheets.find(ws => ws.name.trim().toLowerCase() === name.trim().toLowerCase());
}

export function applyCellEdits(wb: Workbook, edits: SheetEdits, opts: { highlight: boolean; year?: number }) {
  for (const [sheetName, cells] of Object.entries(edits)) {
    const ws = findSheet(wb, sheetName);
    if (!ws) continue;
    for (const [key, edit] of Object.entries(cells)) {
      const [r, c] = key.split(":").map(Number);
      if (!r || !c) continue;
      const cell = ws.getCell(r, c);
      try {
        cell.value = parseInput(edit.value, edit.previousKind);
      } catch {
        cell.value = edit.value;
      }
      if (opts.highlight) {
        cell.fill = fill(EDIT_HIGHLIGHT);
        if (opts.year) {
          cell.note = {
            texts: [{ text: `Actualizado en la ITE ${opts.year}. Valor anterior: ${edit.previous || "(vacío)"}` }],
          };
        }
      }
    }
  }
}

export function highlightDiffCells(wb: Workbook, diff: ExcelDiffRow[], edits: SheetEdits) {
  for (const d of diff) {
    if (d.row === 0) continue;
    const ws = findSheet(wb, d.sheet);
    if (!ws) continue;
    if (edits[d.sheet]?.[editKey(d.row, d.col)]) continue; // ya resaltado como editado
    const cell = ws.getCell(d.row, d.col);
    cell.fill = fill(DIFF_HIGHLIGHT);
    cell.note = { texts: [{ text: `Distinto en el Excel anterior: ${d.previous || "(vacío)"}` }] };
  }
}

export interface PreparedPhoto {
  photo: Photo;
  base64: string;
  width: number;
  height: number;
}

export async function preparePhotos(photos: Photo[], onProgress?: (done: number, total: number) => void): Promise<Map<string, PreparedPhoto>> {
  const map = new Map<string, PreparedPhoto>();
  let done = 0;
  for (const p of photos) {
    try {
      const img = await forExcel(p.blob);
      map.set(p.id, { photo: p, ...img });
    } catch {
      /* foto ilegible: se omite */
    }
    done++;
    onProgress?.(done, photos.length);
  }
  return map;
}

function insertAnchoredPhotos(wb: Workbook, inspection: Inspection, prepared: Map<string, PreparedPhoto>) {
  for (const ap of inspection.anchoredPhotos) {
    const img = prepared.get(ap.photoId);
    if (!img) continue;
    const ws = findSheet(wb, ap.sheet);
    if (!ws) continue;
    const id = wb.addImage({ base64: img.base64, extension: "jpeg" });
    ws.addImage(id, {
      tl: { col: ap.col - 1 + 0.08, row: ap.row - 1 + 0.08 },
      ext: { width: ap.width, height: ap.height },
      editAs: "oneCell",
    });
  }
}

/* ---------- Hojas de resultados ---------- */

function styleTitle(ws: Worksheet, ref: string, title: string, subtitle?: string) {
  const range = ref.includes(":") ? ref : `${ref}:${ref}`;
  ws.mergeCells(range);
  const cell = ws.getCell(ref.split(":")[0]);
  cell.value = title;
  cell.font = { name: "Calibri", size: 16, bold: true, color: { argb: "FFFFFFFF" } };
  cell.fill = fill(BRAND);
  cell.alignment = { vertical: "middle", indent: 1 };
  const r = Number(/(\d+)/.exec(ref)?.[1] ?? 1);
  ws.getRow(r).height = 34;
  if (subtitle) {
    const subRef = range.replace(/^A(\d+).*/, `A${r + 1}`);
    ws.mergeCells(`${subRef}:H${r + 1}`);
    const sub = ws.getCell(subRef);
    sub.value = subtitle;
    sub.font = { name: "Calibri", size: 11, color: { argb: "FF555555" } };
    sub.alignment = { vertical: "middle", indent: 1 };
    ws.getRow(r + 1).height = 20;
  }
}

function sectionLabel(ws: Worksheet, row: number, text: string, lastCol = "H") {
  ws.mergeCells(`A${row}:${lastCol}${row}`);
  const c = ws.getCell(`A${row}`);
  c.value = text;
  c.font = { name: "Calibri", size: 11, bold: true, color: { argb: BRAND } };
  c.border = { bottom: { style: "medium", color: { argb: BRAND } } };
  ws.getRow(row).height = 22;
}

function headerCells(ws: Worksheet, row: number, values: string[], fromCol = 1) {
  values.forEach((v, i) => {
    const c = ws.getCell(row, fromCol + i);
    c.value = v;
    c.font = { name: "Calibri", size: 10, bold: true, color: { argb: "FFFFFFFF" } };
    c.fill = fill(DARK);
    c.alignment = { vertical: "middle", wrapText: true };
    c.border = borderAll;
  });
  ws.getRow(row).height = 26;
}

function bodyCell(ws: Worksheet, r: number, c: number, value: string | number | null, opts: { bold?: boolean; fillArgb?: string; colorArgb?: string; wrap?: boolean } = {}) {
  const cell = ws.getCell(r, c);
  cell.value = value;
  cell.font = { name: "Calibri", size: 10, bold: opts.bold, color: { argb: opts.colorArgb ?? "FF1E2227" } };
  cell.border = borderAll;
  cell.alignment = { vertical: "middle", wrapText: opts.wrap ?? true };
  if (opts.fillArgb) cell.fill = fill(opts.fillArgb);
  return cell;
}

function fieldBlock(ws: Worksheet, startRow: number, fields: [string, string][], lastCol = "H") {
  let r = startRow;
  for (const [label, value] of fields) {
    const lc = ws.getCell(`A${r}`);
    lc.value = label;
    lc.font = { name: "Calibri", size: 10, bold: true, color: { argb: "FF555555" } };
    lc.fill = fill(PAPER);
    lc.border = borderAll;
    ws.mergeCells(`B${r}:${lastCol}${r}`);
    for (let c = 2; c <= 8; c++) ws.getCell(r, c).border = borderAll;
    const vc = ws.getCell(`B${r}`);
    vc.value = value;
    vc.font = { name: "Calibri", size: 10 };
    vc.alignment = { vertical: "middle", wrapText: true, indent: 1 };
    r++;
  }
  return r;
}

interface BuildContext {
  project: Project;
  inspection: Inspection;
  prevInspection: Inspection | null;
  baseName: string | null;
  prepared: Map<string, PreparedPhoto>;
  comparisons: ElementComparison[] | null;
  elementComparison: Map<string, ChangeType>;
  diff: ExcelDiffRow[];
  options: ExportOptions;
}

function buildSummarySheet(wb: Workbook, ctx: BuildContext) {
  const { project, inspection, prevInspection, comparisons, diff, options } = ctx;
  const ws = wb.addWorksheet(SHEET_NAMES.summary, { properties: { tabColor: { argb: BRAND } }, views: [{ showGridLines: false }] });
  ws.columns = [{ width: 30 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 16 }, { width: 20 }];
  styleTitle(ws, "A1:H1", `INSPECCIÓN TÉCNICA DE ESTANTERÍAS · ITE ${inspection.year}`, `${project.cliente} — ${project.centro}`);

  const r = fieldBlock(ws, 4, [
    ["Cliente", project.cliente],
    ["Centro / almacén", project.centro],
    ["Dirección", project.direccion || "—"],
    ["Fecha de inspección", formatFecha(inspection.fecha)],
    ["Técnico inspector", inspection.tecnico || project.tecnico || "—"],
    ["Normativa aplicada", project.normas],
    ["Excel base", ctx.baseName ?? "Libro nuevo generado por GSA ITE Anual"],
  ]);

  const elements = inspection.elements;
  const active = elements.filter(e => e.estado === "abierto" || e.estado === "por_revisar");
  let row = r + 1;
  sectionLabel(ws, row++, `01 · RESULTADOS · ${elements.length} DAÑOS REGISTRADOS · ${active.length} ACTIVOS`);
  headerCells(ws, row, ["Severidad", "Activos", "Reparados / OK", "Zonas afectadas", "Criterio"]);
  ws.mergeCells(`E${row}:H${row}`);
  ws.getCell(`E${row}`).value = "Criterio";
  row++;
  for (const s of SEVERITIES) {
    const act = active.filter(e => e.severidad === s.id);
    const done = elements.filter(e => e.severidad === s.id && (e.estado === "reparado" || e.estado === "ok"));
    const zonas = Array.from(new Set(act.map(e => e.zona).filter(Boolean))).sort();
    bodyCell(ws, row, 1, s.label, { bold: true, fillArgb: s.color.replace("#", "FF"), colorArgb: "FFFFFFFF" });
    bodyCell(ws, row, 2, act.length);
    bodyCell(ws, row, 3, done.length);
    bodyCell(ws, row, 4, zonas.length ? zonas.join(", ") : "—");
    ws.mergeCells(`E${row}:H${row}`);
    bodyCell(ws, row, 5, s.description);
    for (let c = 6; c <= 8; c++) ws.getCell(row, c).border = borderAll;
    row++;
  }

  row++;
  sectionLabel(ws, row++, "02 · ESTADO DE LA INSPECCIÓN");
  headerCells(ws, row, ["Estado", "Daños", "Descripción"]);
  ws.mergeCells(`C${row}:H${row}`);
  row++;
  const statusDesc: Record<string, string> = {
    por_revisar: "Daños heredados del año anterior pendientes de comprobar.",
    abierto: "Daño comprobado este año y todavía sin corregir.",
    reparado: "Daño comprobado y corregido por el cliente.",
    ok: "Revisado y sin daño actualmente.",
  };
  for (const s of STATUSES) {
    const n = elements.filter(e => e.estado === s.id).length;
    bodyCell(ws, row, 1, s.label, { bold: true, fillArgb: s.soft.replace("#", "FF") });
    bodyCell(ws, row, 2, n);
    ws.mergeCells(`C${row}:H${row}`);
    bodyCell(ws, row, 3, statusDesc[s.id]);
    for (let c = 4; c <= 8; c++) ws.getCell(row, c).border = borderAll;
    row++;
  }

  if (comparisons && prevInspection && options.includeCompare) {
    row++;
    sectionLabel(ws, row++, `03 · CAMBIOS RESPECTO A ITE ${prevInspection.year}`);
    headerCells(ws, row, ["Tipo de cambio", "Daños", "Descripción"]);
    ws.mergeCells(`C${row}:H${row}`);
    row++;
    for (const ct of CHANGE_TYPES) {
      if (ct.id === "no_localizado") continue;
      const n = comparisons.filter(c => c.type === ct.id).length;
      bodyCell(ws, row, 1, ct.label, { bold: true, fillArgb: ct.soft.replace("#", "FF"), colorArgb: ct.color.replace("#", "FF") });
      bodyCell(ws, row, 2, n);
      ws.mergeCells(`C${row}:H${row}`);
      bodyCell(ws, row, 3, ct.description);
      for (let c = 4; c <= 8; c++) ws.getCell(row, c).border = borderAll;
      row++;
    }
  }

  if (options.includeRegistry) {
    row++;
    sectionLabel(ws, row++, "04 · DAÑOS ACTIVOS POR ZONA");
    headerCells(ws, row, ["Zona", "Rojo", "Naranja", "Amarillo", "Verde", "Total activos"]);
    row++;
    const zonas = Array.from(new Set(elements.map(e => e.zona.trim()).filter(Boolean))).sort((a, b) => a.localeCompare(b, "es", { numeric: true }));
    for (const z of zonas) {
      const inZ = active.filter(e => e.zona.trim() === z);
      bodyCell(ws, row, 1, z, { bold: true });
      let total = 0;
      SEVERITY_ORDER.forEach((sv, i) => {
        const n = inZ.filter(e => e.severidad === sv).length;
        total += n;
        bodyCell(ws, row, 2 + i, n, n > 0 && sv === "rojo" ? { bold: true, colorArgb: "FFC62828" } : {});
      });
      bodyCell(ws, row, 6, total, { bold: true });
      row++;
    }
    if (!zonas.length) {
      bodyCell(ws, row++, 1, "Sin zonas registradas");
    }
  }

  row++;
  sectionLabel(ws, row++, "05 · CONTROL DEL EXCEL");
  row = fieldBlock(
    ws,
    row,
    [
      ["Celdas editadas este año", String(Object.values(inspection.cellEdits).reduce((n, s) => n + Object.keys(s).length, 0))],
      ["Fotos ancladas a celdas", String(inspection.anchoredPhotos.length)],
      ["Cambios detectados vs Excel anterior", prevInspection && options.includeCompare ? String(diff.length) : "—"],
      ["Notas", inspection.notas || "—"],
    ],
  );

  row++;
  ws.mergeCells(`A${row}:H${row}`);
  const foot = ws.getCell(`A${row}`);
  foot.value = `Generado por GSA ITE Anual el ${todayLabel()}. Las celdas en amarillo se han actualizado en esta ITE; las azules difieren del Excel anterior.`;
  foot.font = { name: "Calibri", size: 9, italic: true, color: { argb: "FF777777" } };
  foot.alignment = { wrapText: true, vertical: "top" };
  ws.getRow(row).height = 30;
  return ws;
}

function comparisonType(comparisons: ElementComparison[] | null) {
  const map = new Map<string, ChangeType>();
  comparisons?.forEach(c => {
    if (c.current) map.set(c.current.id, c.type);
  });
  return map;
}

function severityLabel(id: string) {
  return severityInfo(id as InspectionElement["severidad"]).short;
}

function buildComparisonSheet(wb: Workbook, ctx: BuildContext) {
  const { inspection, prevInspection, comparisons } = ctx;
  if (!comparisons || !prevInspection) return;
  const ws = wb.addWorksheet(SHEET_NAMES.comparison, { properties: { tabColor: { argb: BRAND } }, views: [{ showGridLines: false }] });
  ws.columns = [
    { width: 14 },
    { width: 12 },
    { width: 11 },
    { width: 8 },
    { width: 10 },
    { width: 22 },
    { width: 26 },
    { width: 12 },
    { width: 26 },
    { width: 12 },
    { width: 13 },
    { width: 28 },
    { width: 32 },
  ];
  styleTitle(ws, "A1:M1", `COMPARATIVA ANUAL · ITE ${prevInspection.year} → ITE ${inspection.year}`, `${ctx.project.cliente} — ${ctx.project.centro}`);
  const counts = CHANGE_TYPES.map(ct => `${ct.label}: ${comparisons.filter(c => c.type === ct.id).length}`).join("   ·   ");
  ws.mergeCells("A3:M3");
  ws.getCell("A3").value = counts;
  ws.getCell("A3").font = { name: "Calibri", size: 10, bold: true };
  ws.getCell("A3").alignment = { wrapText: true };
  ws.getRow(3).height = 30;

  headerCells(ws, 5, [
    "Tipo de cambio",
    "Zona",
    "Estantería",
    "Nivel",
    "Ubicación",
    "Componente",
    `Daño ${prevInspection.year}`,
    `Severidad ${prevInspection.year}`,
    `Daño ${inspection.year}`,
    `Severidad ${inspection.year}`,
    `Estado ${inspection.year}`,
    `Acción ${inspection.year}`,
    "Observaciones",
  ]);
  let row = 6;
  for (const c of comparisons) {
    if (c.type === "no_localizado") continue;
    const info = changeTypeInfo(c.type);
    const cur = c.current;
    const prev = c.previous;
    bodyCell(ws, row, 1, info.label, { bold: true, fillArgb: info.soft.replace("#", "FF"), colorArgb: info.color.replace("#", "FF") });
    const base = cur ?? prev!;
    bodyCell(ws, row, 2, base.zona);
    bodyCell(ws, row, 3, base.estanteria);
    bodyCell(ws, row, 4, base.nivel);
    bodyCell(ws, row, 5, base.ubicacion);
    bodyCell(ws, row, 6, base.componente);
    bodyCell(ws, row, 7, prev?.dano ?? "");
    if (prev) bodyCell(ws, row, 8, severityLabel(prev.severidad), { fillArgb: severityInfo(prev.severidad).soft.replace("#", "FF") });
    else bodyCell(ws, row, 8, "");
    bodyCell(ws, row, 9, cur?.dano ?? (c.type === "reparado" ? "Corregido / no localizado" : ""));
    if (cur) bodyCell(ws, row, 10, severityLabel(cur.severidad), { fillArgb: severityInfo(cur.severidad).soft.replace("#", "FF") });
    else bodyCell(ws, row, 10, "");
    bodyCell(ws, row, 11, cur ? STATUSES.find(s => s.id === cur.estado)?.label ?? "" : "—");
    bodyCell(ws, row, 12, cur?.accion ?? "");
    bodyCell(ws, row, 13, cur?.observaciones || prev?.observaciones || "");
    row++;
  }
  if (row === 6) bodyCell(ws, 6, 1, "Sin cambios registrados");
}

function buildRegistrySheet(wb: Workbook, ctx: BuildContext) {
  const { inspection, prepared, prevInspection } = ctx;
  const ws = wb.addWorksheet(SHEET_NAMES.registry, { properties: { tabColor: { argb: "FF1E2227" } }, views: [{ showGridLines: false }] });
  ws.columns = [
    { width: 12 },
    { width: 11 },
    { width: 8 },
    { width: 10 },
    { width: 24 },
    { width: 24 },
    { width: 12 },
    { width: 26 },
    { width: 13 },
    { width: 14 },
    { width: 40 },
    { width: 24 },
    { width: 24 },
    { width: 24 },
  ];
  styleTitle(ws, "A1:N1", `REGISTRO DE DAÑOS · ITE ${inspection.year}`, `${ctx.project.cliente} — ${ctx.project.centro} · ${inspection.elements.length} registros`);
  headerCells(ws, 3, [
    "Zona",
    "Estantería",
    "Nivel",
    "Ubicación",
    "Componente",
    "Daño",
    "Severidad",
    "Acción recomendada",
    "Estado",
    prevInspection ? `Vs. ITE ${prevInspection.year}` : "Fecha registro",
    "Observaciones",
    "Foto 1",
    "Foto 2",
    "Foto 3",
  ]);
  ws.getRow(3).height = 30;
  const sorted = [...inspection.elements].sort((a, b) => {
    const za = a.zona.localeCompare(b.zona, "es", { numeric: true });
    if (za) return za;
    const ea = a.estanteria.localeCompare(b.estanteria, "es", { numeric: true });
    if (ea) return ea;
    return a.createdAt - b.createdAt;
  });
  let row = 4;
  for (const e of sorted) {
    const s = severityInfo(e.severidad);
    const st = STATUSES.find(x => x.id === e.estado)!;
    bodyCell(ws, row, 1, e.zona);
    bodyCell(ws, row, 2, e.estanteria);
    bodyCell(ws, row, 3, e.nivel);
    bodyCell(ws, row, 4, e.ubicacion);
    bodyCell(ws, row, 5, e.componente);
    bodyCell(ws, row, 6, e.dano);
    bodyCell(ws, row, 7, s.short, { bold: true, fillArgb: s.color.replace("#", "FF"), colorArgb: "FFFFFFFF" });
    bodyCell(ws, row, 8, e.accion);
    bodyCell(ws, row, 9, st.label, { fillArgb: st.soft.replace("#", "FF"), colorArgb: st.color.replace("#", "FF") });
    const ct = ctx.elementComparison.get(e.id);
    if (prevInspection) {
      const info = ct ? changeTypeInfo(ct) : null;
      bodyCell(ws, row, 10, info?.label ?? "—", info ? { bold: true, fillArgb: info.soft.replace("#", "FF"), colorArgb: info.color.replace("#", "FF") } : {});
    } else {
      bodyCell(ws, row, 10, formatFecha(new Date(e.createdAt).toISOString().slice(0, 10)));
    }
    bodyCell(ws, row, 11, e.observaciones);
    const imgs = e.photoIds.map(id => prepared.get(id)).filter(Boolean) as PreparedPhoto[];
    imgs.slice(0, 3).forEach((img, i) => {
      const id = wb.addImage({ base64: img.base64, extension: "jpeg" });
      ws.addImage(id, { tl: { col: 11 + i + 0.06, row: row - 1 + 0.12 }, ext: { width: 140, height: Math.round((140 * img.height) / Math.max(1, img.width)) }, editAs: "oneCell" });
    });
    ws.getRow(row).height = imgs.length ? 108 : 22;
    row++;
  }
  if (!sorted.length) bodyCell(ws, 4, 1, "Sin daños registrados");
}

function photoCaption(p: Photo, idx: number, el: InspectionElement | null) {
  const parts = [`FOTO ${pad2(idx + 1)}`, `Registrada: ${formatPhotoDateTime(p.takenAt)}`];
  if (el) parts.push(elementLocation(el), el.dano, severityInfo(el.severidad).short);
  if (p.caption) parts.push(p.caption);
  return parts.filter(Boolean).join(" · ");
}

function buildPhotosSheet(wb: Workbook, ctx: BuildContext) {
  const { inspection, prepared } = ctx;
  const photos = Array.from(prepared.values());
  if (!photos.length) return;
  const ws = wb.addWorksheet(SHEET_NAMES.photos, { properties: { tabColor: { argb: "FF1E2227" } }, views: [{ showGridLines: false }] });
  ws.columns = [{ width: 30 }, { width: 46 }, { width: 2 }, { width: 30 }, { width: 46 }];
  styleTitle(ws, "A1:E1", `FOTOGRAFÍAS · ITE ${inspection.year}`, `${ctx.project.cliente} — ${ctx.project.centro} · ${photos.length} fotografías`);
  const elById = new Map(inspection.elements.map(e => [e.id, e]));
  let row = 3;
  for (let i = 0; i < photos.length; i += 2) {
    for (let k = 0; k < 2; k++) {
      const ph = photos[i + k];
      if (!ph) break;
      const col = k === 0 ? 1 : 4;
      const captionCol = col + 1;
      const el = ph.photo.elementId ? elById.get(ph.photo.elementId) ?? null : null;
      const imgWidth = 210;
      const imgHeight = Math.round((imgWidth * ph.height) / Math.max(1, ph.width));
      const id = wb.addImage({ base64: ph.base64, extension: "jpeg" });
      ws.addImage(id, { tl: { col: col - 1 + 0.08, row: row - 1 + 0.06 }, ext: { width: imgWidth, height: imgHeight }, editAs: "oneCell" });
      const cap = ws.getCell(row, captionCol);
      cap.value = photoCaption(ph.photo, i + k, el);
      cap.font = { name: "Calibri", size: 10 };
      cap.alignment = { wrapText: true, vertical: "top" };
      cap.border = borderAll;
    }
    ws.getRow(row).height = 165;
    row++;
  }
}

function buildExcelChangesSheet(wb: Workbook, ctx: BuildContext) {
  const { diff, prevInspection, inspection } = ctx;
  const ws = wb.addWorksheet(SHEET_NAMES.excelChanges, { properties: { tabColor: { argb: BRAND } }, views: [{ showGridLines: false }] });
  ws.columns = [{ width: 22 }, { width: 10 }, { width: 44 }, { width: 44 }, { width: 14 }];
  styleTitle(ws, "A1:E1", `CAMBIOS EN EL EXCEL · ITE ${prevInspection?.year} → ITE ${inspection.year}`, `${diff.length} diferencias detectadas celda a celda`);
  headerCells(ws, 3, ["Hoja", "Celda", `Valor ITE ${prevInspection?.year}`, `Valor ITE ${inspection.year}`, "Tipo"]);
  const typeLabel: Record<string, string> = {
    modificado: "Modificado",
    nuevo: "Nuevo",
    eliminado: "Eliminado",
    hoja_nueva: "Hoja nueva",
    hoja_eliminada: "Hoja eliminada",
  };
  let row = 4;
  const limit = 5000;
  for (const d of diff.slice(0, limit)) {
    bodyCell(ws, row, 1, d.sheet);
    bodyCell(ws, row, 2, d.cell);
    bodyCell(ws, row, 3, d.previous);
    bodyCell(ws, row, 4, d.current, d.type === "nuevo" ? { fillArgb: "FFFFF59D" } : {});
    bodyCell(ws, row, 5, typeLabel[d.type] ?? d.type, {
      colorArgb: d.type === "eliminado" ? "FFC62828" : d.type === "nuevo" ? "FF2E7D32" : "FF1E2227",
      bold: true,
    });
    row++;
  }
  if (diff.length > limit) {
    bodyCell(ws, row, 1, `… y ${diff.length - limit} diferencias más`);
  }
  if (!diff.length) bodyCell(ws, 4, 1, "Sin diferencias con el Excel anterior");
}

export function removeResultSheets(wb: Workbook) {
  for (const ws of [...wb.worksheets]) {
    if (isResultSheet(ws.name)) wb.removeWorksheet(ws.id);
  }
}

function moveResultSheetsFirst(wb: Workbook) {
  // ExcelJS ordena las hojas por `orderNo` al escribirlas.
  const results = wb.worksheets.filter(ws => isResultSheet(ws.name));
  results.forEach((ws, i) => {
    (ws as unknown as { orderNo: number }).orderNo = i - results.length;
  });
}

export function createDefaultWorkbook(project: Project, inspection: Inspection): Workbook {
  const wb = new ExcelJS.Workbook();
  wb.creator = "GSA ITE Anual";
  wb.created = new Date();
  const ws = wb.addWorksheet("Datos ITE", { properties: { tabColor: { argb: "FF1E2227" } }, views: [{ showGridLines: false }] });
  ws.columns = [{ width: 30 }, { width: 30 }, { width: 30 }, { width: 20 }];
  styleTitle(ws, "A1:D1", `TOMA DE DATOS · ITE ${inspection.year}`, `${project.cliente} — ${project.centro}`);
  ws.mergeCells("A3:D3");
  ws.getCell("A3").value = "Este libro se ha creado desde GSA ITE Anual porque no se ha subido un Excel. Puedes descargarlo, rellenarlo en Excel y volver a subirlo como Excel de trabajo; las celdas editadas aquí se mantienen.";
  ws.getCell("A3").font = { name: "Calibri", size: 10, italic: true, color: { argb: "FF777777" } };
  ws.getCell("A3").alignment = { wrapText: true };
  ws.getRow(3).height = 32;
  fieldBlock(ws, 5, [
    ["Cliente", project.cliente],
    ["Centro / almacén", project.centro],
    ["Dirección", project.direccion || ""],
    ["Fecha de inspección", formatFecha(inspection.fecha)],
    ["Técnico inspector", inspection.tecnico || project.tecnico || ""],
    ["Normativa", project.normas],
  ], "D");
  const r = 12;
  sectionLabel(ws, r, "OBSERVACIONES GENERALES DEL ALMACÉN", "D");
  ws.mergeCells(`A${r + 1}:D${r + 5}`);
  ws.getCell(`A${r + 1}`).value = inspection.notas || "";
  ws.getCell(`A${r + 1}`).alignment = { wrapText: true, vertical: "top" };
  for (let i = r + 1; i <= r + 5; i++) ws.getRow(i).height = 20;
  return wb;
}

/* ---------- Exportación ---------- */

export interface ExportOptions {
  includePhotos: boolean;
  highlightChanges: boolean;
  includeCompare: boolean;
  includeRegistry: boolean;
  includeSummary: boolean;
  includePhotoSheet: boolean;
  includeExcelChanges: boolean;
}

export const DEFAULT_EXPORT_OPTIONS: ExportOptions = {
  includePhotos: true,
  highlightChanges: true,
  includeCompare: true,
  includeRegistry: true,
  includeSummary: true,
  includePhotoSheet: true,
  includeExcelChanges: true,
};

export interface ExportArgs {
  project: Project;
  inspection: Inspection;
  prevInspection: Inspection | null;
  workBuffer: ArrayBuffer | null;
  prevBuffer: ArrayBuffer | null;
  workName?: string | null;
  photos: Photo[];
  options: ExportOptions;
  onProgress?: (msg: string) => void;
}

export function exportFilename(project: Project, inspection: Inspection) {
  return `ITE_${inspection.year}_${safeFilename(project.cliente)}_${safeFilename(project.centro)}.xlsx`;
}

export async function buildExportWorkbook(args: ExportArgs): Promise<{ wb: Workbook; diff: ExcelDiffRow[]; sheets: string[] }> {
  const { project, inspection, prevInspection, workBuffer, prevBuffer, workName, photos, options, onProgress } = args;
  onProgress?.("Abriendo el Excel de trabajo…");
  const wb = workBuffer ? await loadWorkbook(workBuffer) : createDefaultWorkbook(project, inspection);
  removeResultSheets(wb);

  onProgress?.("Aplicando los datos nuevos…");
  applyCellEdits(wb, inspection.cellEdits, { highlight: options.highlightChanges, year: inspection.year });

  let diff: ExcelDiffRow[] = [];
  if (prevInspection && options.includeCompare) {
    if (prevBuffer) {
      onProgress?.("Comparando con el Excel anterior…");
      const prevWb = await loadWorkbook(prevBuffer);
      removeResultSheets(prevWb);
      applyCellEdits(prevWb, prevInspection.cellEdits, { highlight: false });
      diff = diffWorkbooks(prevWb, wb);
      if (options.highlightChanges) highlightDiffCells(wb, diff, inspection.cellEdits);
    }
  }

  const comparisons = prevInspection ? compareInspections(prevInspection, inspection) : null;

  let prepared = new Map<string, PreparedPhoto>();
  if (options.includePhotos && photos.length) {
    onProgress?.(`Optimizando ${photos.length} fotografías…`);
    prepared = await preparePhotos(photos, (d, t) => onProgress?.(`Optimizando fotografías ${d}/${t}…`));
    insertAnchoredPhotos(wb, inspection, prepared);
  }

  onProgress?.("Creando hojas de resultados…");
  const ctx: BuildContext = {
    project,
    inspection,
    prevInspection,
    baseName: workBuffer ? workName ?? null : null,
    prepared,
    comparisons,
    elementComparison: comparisonType(comparisons),
    diff,
    options,
  };
  if (options.includeSummary) buildSummarySheet(wb, ctx);
  if (options.includeCompare && comparisons) buildComparisonSheet(wb, ctx);
  if (options.includeRegistry) buildRegistrySheet(wb, ctx);
  if (options.includePhotos && prepared.size && options.includePhotoSheet) buildPhotosSheet(wb, ctx);
  if (options.includeCompare && options.includeExcelChanges && prevBuffer) buildExcelChangesSheet(wb, ctx);

  moveResultSheetsFirst(wb);
  const sheets = wb.worksheets.map(ws => ws.name);
  return { wb, diff, sheets };
}

export async function workbookToBlob(wb: Workbook): Promise<Blob> {
  const buffer = await wb.xlsx.writeBuffer();
  return new Blob([buffer as ArrayBuffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

/** Copia rápida del Excel de trabajo con ediciones y fotos (sin hojas de resultados). */
export async function buildWorkingCopy(inspection: Inspection, workBuffer: ArrayBuffer, photos: Photo[]) {
  const wb = await loadWorkbook(workBuffer);
  removeResultSheets(wb);
  applyCellEdits(wb, inspection.cellEdits, { highlight: true, year: inspection.year });
  const prepared = await preparePhotos(photos);
  insertAnchoredPhotos(wb, inspection, prepared);
  return wb;
}
