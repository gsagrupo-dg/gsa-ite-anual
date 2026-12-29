import type { Cell, CellValue, Workbook } from "exceljs";
import { cellDisplay } from "./grid";
import {
  locationKey,
  severityRank,
  type ChangeType,
  type Inspection,
  type InspectionElement,
} from "./types";

export interface ElementComparison {
  type: ChangeType;
  current: InspectionElement | null;
  previous: InspectionElement | null;
}

const CHANGE_PRIORITY: Record<ChangeType, number> = {
  nuevo: 0,
  empeorado: 1,
  persistente: 2,
  mejorado: 3,
  reparado: 4,
  no_localizado: 5,
  por_revisar: 6,
};

/** Compara los daños de la inspección actual con los de la inspección anterior. */
export function compareInspections(prev: Inspection, cur: Inspection): ElementComparison[] {
  const prevById = new Map(prev.elements.map(e => [e.id, e]));
  const matched = new Set<string>();
  const out: ElementComparison[] = [];

  for (const e of cur.elements) {
    let p = e.originId ? prevById.get(e.originId) : undefined;
    if (!p) {
      const key = locationKey(e);
      p = prev.elements.find(pe => !matched.has(pe.id) && locationKey(pe) === key);
    }
    if (!p) {
      out.push({ type: "nuevo", current: e, previous: null });
      continue;
    }
    matched.add(p.id);
    let type: ChangeType;
    if (e.estado === "reparado" || e.estado === "ok") {
      type = "reparado";
    } else if (e.estado === "por_revisar") {
      type = "por_revisar";
    } else {
      const a = severityRank(p.severidad);
      const b = severityRank(e.severidad);
      type = b > a ? "empeorado" : b < a ? "mejorado" : "persistente";
    }
    out.push({ type, current: e, previous: p });
  }

  for (const p of prev.elements) {
    if (matched.has(p.id)) continue;
    if (p.estado === "reparado" || p.estado === "ok") continue; // ya estaba resuelto el año anterior
    out.push({ type: "reparado", current: null, previous: p });
  }

  return out.sort((a, b) => {
    const sa = a.current ? severityRank(a.current.severidad) : a.previous ? severityRank(a.previous.severidad) : 0;
    const sb = b.current ? severityRank(b.current.severidad) : b.previous ? severityRank(b.previous.severidad) : 0;
    if (sa !== sb) return sb - sa;
    if (CHANGE_PRIORITY[a.type] !== CHANGE_PRIORITY[b.type]) return CHANGE_PRIORITY[a.type] - CHANGE_PRIORITY[b.type];
    return locationKey(a.current ?? (a.previous as InspectionElement)).localeCompare(
      locationKey(b.current ?? (b.previous as InspectionElement)),
      "es",
    );
  });
}

export function countByType(comparisons: ElementComparison[]) {
  const counts: Record<ChangeType, number> = {
    nuevo: 0,
    empeorado: 0,
    persistente: 0,
    mejorado: 0,
    reparado: 0,
    no_localizado: 0,
    por_revisar: 0,
  };
  for (const c of comparisons) counts[c.type]++;
  return counts;
}

/* ---------- Diff de Excel ---------- */

export type ExcelDiffType = "modificado" | "nuevo" | "eliminado" | "hoja_nueva" | "hoja_eliminada";

export interface ExcelDiffRow {
  sheet: string;
  cell: string;
  row: number;
  col: number;
  previous: string;
  current: string;
  type: ExcelDiffType;
}

const RESULT_PREFIX = "ITE ";

export function isResultSheet(name: string) {
  return name.toUpperCase().startsWith(RESULT_PREFIX);
}

function compareKey(v: CellValue): string {
  if (v === null || v === undefined || v === "") return "";
  if (typeof v === "number") return `n:${parseFloat(v.toPrecision(10))}`;
  if (typeof v === "boolean") return `b:${v}`;
  if (v instanceof Date) return `d:${v.getTime()}`;
  if (typeof v === "string") return `s:${v.trim().replace(/\s+/g, " ")}`;
  if (typeof v === "object") {
    if ("error" in v) return `e:${v.error}`;
    if ("richText" in v) return `s:${v.richText.map(t => t.text).join("").trim().replace(/\s+/g, " ")}`;
    if ("hyperlink" in v) return compareKey((v.text ?? v.hyperlink) as string);
    if ("result" in v) return `f:${compareKey((v.result ?? null) as CellValue)}`;
  }
  return `x:${String(v)}`;
}

function sheetText(cell: Cell) {
  return cellDisplay(cell);
}

/** Diferencias celda a celda entre el Excel anterior (ya actualizado con sus ediciones) y el actual. */
export function diffWorkbooks(prev: Workbook, cur: Workbook): ExcelDiffRow[] {
  const rows: ExcelDiffRow[] = [];
  const curSheets = new Map<string, string>();
  cur.eachSheet(ws => {
    if (!isResultSheet(ws.name)) curSheets.set(ws.name.trim().toLowerCase(), ws.name);
  });
  const seen = new Set<string>();

  prev.eachSheet(prevWs => {
    if (isResultSheet(prevWs.name)) return;
    const curName = curSheets.get(prevWs.name.trim().toLowerCase());
    if (!curName) {
      rows.push({ sheet: prevWs.name, cell: "-", row: 0, col: 0, previous: "Hoja completa", current: "", type: "hoja_eliminada" });
      return;
    }
    seen.add(curName);
    const curWs = cur.getWorksheet(curName)!;
    const maxRow = Math.min(Math.max(prevWs.rowCount, curWs.rowCount), 4000);
    const maxCol = Math.min(Math.max(prevWs.columnCount, curWs.columnCount), 200);
    for (let r = 1; r <= maxRow; r++) {
      for (let c = 1; c <= maxCol; c++) {
        const a = prevWs.getCell(r, c);
        const b = curWs.getCell(r, c);
        const ka = compareKey(a.value);
        const kb = compareKey(b.value);
        if (ka === kb) continue;
        const type: ExcelDiffType = ka === "" ? "nuevo" : kb === "" ? "eliminado" : "modificado";
        rows.push({
          sheet: curName,
          cell: b.address,
          row: r,
          col: c,
          previous: sheetText(a),
          current: sheetText(b),
          type,
        });
      }
    }
  });

  curSheets.forEach((name, key) => {
    if (!seen.has(name)) {
      const existsInPrev = prev.worksheets.some(ws => ws.name.trim().toLowerCase() === key && !isResultSheet(ws.name));
      if (!existsInPrev) {
        rows.push({ sheet: name, cell: "-", row: 0, col: 0, previous: "", current: "Hoja completa", type: "hoja_nueva" });
      }
    }
  });

  return rows;
}

/** Indexa las diferencias por "fila:columna" de cada hoja para pintarlas en la rejilla. */
export function diffIndex(diff: ExcelDiffRow[]): Record<string, Record<string, ExcelDiffRow>> {
  const idx: Record<string, Record<string, ExcelDiffRow>> = {};
  for (const d of diff) {
    if (d.row === 0) continue;
    (idx[d.sheet] ??= {})[`${d.row}:${d.col}`] = d;
  }
  return idx;
}
