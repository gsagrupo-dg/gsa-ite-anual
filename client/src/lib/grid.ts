import type { Cell, CellValue, Color, Fill, Worksheet } from "exceljs";
import type { CSSProperties } from "react";
import type { CellEdit, CellKind, SheetEdits } from "./types";

/* ---------- Referencias A1 ---------- */

export function colToNumber(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

export function numberToCol(n: number): string {
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function cellAddress(r: number, c: number) {
  return `${numberToCol(c)}${r}`;
}

export function parseRange(ref: string): { top: number; left: number; bottom: number; right: number } | null {
  const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(ref.replace(/\$/g, ""));
  if (!m) return null;
  const left = colToNumber(m[1]);
  const top = parseInt(m[2], 10);
  const right = m[3] ? colToNumber(m[3]) : left;
  const bottom = m[4] ? parseInt(m[4], 10) : top;
  return { top, left, bottom, right };
}

export const editKey = (r: number, c: number) => `${r}:${c}`;

/* ---------- Valores ---------- */

export function rawValue(cell: Cell): CellValue {
  return cell.value;
}

export function cellKind(v: CellValue): CellKind {
  if (v === null || v === undefined || v === "") return "empty";
  if (v instanceof Date) return "date";
  if (typeof v === "number") return "number";
  if (typeof v === "object") {
    if ("result" in v) {
      const res = (v as { result?: unknown }).result;
      if (typeof res === "number") return "number";
      if (res instanceof Date) return "date";
      return "text";
    }
  }
  return "text";
}

function pad(n: number) {
  return n < 10 ? `0${n}` : String(n);
}

export function formatDate(d: Date, fmt?: string) {
  const f = (fmt ?? "dd/mm/yyyy").toLowerCase();
  const day = pad(d.getDate());
  const month = pad(d.getMonth() + 1);
  const year = String(d.getFullYear());
  const months = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
  let out: string;
  if (f.startsWith("yyyy") || f.startsWith("aaaa")) out = `${year}-${month}-${day}`;
  else if (f.includes("mmm")) out = `${day}-${months[d.getMonth()]}-${year}`;
  else out = `${day}/${month}/${year}`;
  if (f.includes("h")) out += ` ${pad(d.getHours())}:${pad(d.getMinutes())}`;
  return out;
}

export function formatNumber(n: number, fmt?: string): string {
  if (!fmt || fmt === "General" || fmt === "@") {
    return Number.isInteger(n) ? String(n) : String(parseFloat(n.toPrecision(12)));
  }
  const section = fmt.split(";")[0] ?? "General";
  const isPercent = section.includes("%");
  const decimalsMatch = /\.(0+|#+)/.exec(section);
  const decimals = decimalsMatch ? decimalsMatch[1].length : 0;
  const thousands = /[#0],[#0]/.test(section.replace(/[^#0,]/g, ""));
  let value = isPercent ? n * 100 : n;
  let out = Math.abs(value).toFixed(decimals);
  const [intPart, decPart] = out.split(".");
  if (thousands) {
    out = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ".") + (decPart ? `,${decPart}` : "");
  } else if (decPart) {
    out = out.replace(".", ",");
  }
  if (value < 0) out = `-${out}`;
  if (isPercent) out += "%";
  if (section.includes("€") || section.includes("EUR")) out += " €";
  return out;
}

export function cellDisplay(cell: Cell): string {
  return valueToDisplay(cell.value, cell.numFmt);
}

export function valueToDisplay(v: CellValue, numFmt?: string): string {
  if (v === null || v === undefined) return "";
  if (typeof v === "string") return v;
  if (typeof v === "number") return formatNumber(v, numFmt);
  if (typeof v === "boolean") return v ? "VERDADERO" : "FALSO";
  if (v instanceof Date) return formatDate(v, numFmt);
  if (typeof v === "object") {
    if ("error" in v) return String(v.error);
    if ("richText" in v) return v.richText.map(t => t.text).join("");
    if ("hyperlink" in v) return v.text ?? v.hyperlink;
    if ("formula" in v || "sharedFormula" in v) {
      const res = (v as { result?: CellValue }).result;
      if (res === undefined || res === null) {
        const f = "formula" in v ? v.formula : `=${v.sharedFormula}`;
        return `=${f}`;
      }
      return valueToDisplay(res as CellValue, numFmt);
    }
  }
  return String(v);
}

/** Convierte el texto introducido por el usuario en valor ExcelJS. */
export function parseInput(text: string, kind: CellKind): CellValue {
  const t = text.trim();
  if (t === "") return null;
  if (kind === "number") {
    const norm = t.replace(/\s/g, "").replace(/\.(?=\d{3}\b)/g, "").replace(",", ".");
    if (/^-?\d+(\.\d+)?$/.test(norm)) return Number(norm);
    return text;
  }
  if (kind === "date") {
    const m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$/.exec(t);
    if (m) {
      const y = m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3]);
      return new Date(y, Number(m[2]) - 1, Number(m[1]));
    }
    const iso = /^(\d{4})-(\d{2})-(\d{2})$/.exec(t);
    if (iso) return new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
    return text;
  }
  return text;
}

/* ---------- Estilos ---------- */

function colorCss(c?: Partial<Color> | null): string | undefined {
  if (!c) return undefined;
  if ("argb" in c && c.argb) {
    const argb = c.argb;
    if (argb === "FFFFFFFF" || argb === "FF000000") return argb === "FF000000" ? "#000000" : undefined;
    return `#${argb.slice(-6).toLowerCase()}`;
  }
  if ("theme" in c) return undefined;
  return undefined;
}

const BORDER_CSS: Record<string, string> = {
  thin: "1px solid",
  medium: "2px solid",
  thick: "3px solid",
  hair: "1px dotted",
  dotted: "1px dotted",
  dashed: "1px dashed",
  mediumDashed: "2px dashed",
  dashDot: "1px dashed",
  mediumDashDot: "2px dashed",
  dashDotDot: "1px dashed",
  mediumDashDotDot: "2px dashed",
  slantDashDot: "1px dashed",
  double: "3px double",
};

type StyleLike = {
  font?: { name?: string; size?: number; bold?: boolean; italic?: boolean; underline?: boolean | string; strike?: boolean; color?: Partial<Color> };
  fill?: Fill;
  alignment?: { horizontal?: string; vertical?: string; wrapText?: boolean; indent?: number };
  border?: Partial<Record<"top" | "left" | "bottom" | "right", { style?: string; color?: Partial<Color> }>>;
};

function applyStyle(css: CSSProperties, s: StyleLike) {
  if (s.font) {
    if (s.font.name) css.fontFamily = `"${s.font.name}", "IBM Plex Sans", sans-serif`;
    if (s.font.size) css.fontSize = `${Math.round(s.font.size * 1.333 * 10) / 10}px`;
    if (s.font.bold) css.fontWeight = 700;
    if (s.font.italic) css.fontStyle = "italic";
    if (s.font.underline) css.textDecoration = "underline";
    if (s.font.strike) css.textDecoration = "line-through";
    const fc = colorCss(s.font.color);
    if (fc) css.color = fc;
  }
  if (s.fill && s.fill.type === "pattern" && s.fill.pattern === "solid") {
    const bg = colorCss(s.fill.fgColor);
    if (bg) css.backgroundColor = bg;
  }
  if (s.alignment) {
    const a = s.alignment;
    if (a.horizontal === "center" || a.horizontal === "centerContinuous") css.textAlign = "center";
    else if (a.horizontal === "right") css.textAlign = "right";
    else if (a.horizontal === "justify" || a.horizontal === "distributed") css.textAlign = "justify";
    else if (a.horizontal === "left") css.textAlign = "left";
    if (a.vertical === "top") css.verticalAlign = "top";
    else if (a.vertical === "bottom") css.verticalAlign = "bottom";
    else if (a.vertical === "middle") css.verticalAlign = "middle";
    if (a.wrapText) css.whiteSpace = "pre-wrap";
    if (a.indent) css.paddingLeft = `${4 + a.indent * 8}px`;
  }
  if (s.border) {
    const map = { top: "borderTop", left: "borderLeft", bottom: "borderBottom", right: "borderRight" } as const;
    for (const side of ["top", "left", "bottom", "right"] as const) {
      const b = s.border[side];
      if (b && b.style && b.style !== "none" && BORDER_CSS[b.style]) {
        const col = colorCss(b.color) ?? "#8a8a8a";
        (css as Record<string, string>)[map[side]] = `${BORDER_CSS[b.style]} ${col}`;
      }
    }
  }
}

/* ---------- Modelo de rejilla ---------- */

export interface GridCell {
  r: number;
  c: number;
  address: string;
  text: string;
  kind: CellKind;
  style: CSSProperties;
  rowSpan?: number;
  colSpan?: number;
  edited?: CellEdit;
}

export interface GridRow {
  index: number;
  height: number;
  hidden: boolean;
  cells: (GridCell | null)[];
}

export interface GridSheet {
  name: string;
  cols: number[];
  hiddenCols: boolean[];
  rows: GridRow[];
  showGridLines: boolean;
  images: Record<string, number>;
}

const MAX_ROWS = 4000;
const MAX_COLS = 200;

export function buildGridSheet(ws: Worksheet, edits?: Record<string, CellEdit>, anchored?: Record<string, number>): GridSheet {
  const mergeMap = new Map<string, { rowSpan: number; colSpan: number }>();
  const covered = new Set<string>();
  let maxRow = Math.max(ws.rowCount, 1);
  let maxCol = Math.max(ws.columnCount, 1);
  for (const ref of ws.model.merges ?? []) {
    const r = parseRange(ref);
    if (!r) continue;
    maxRow = Math.max(maxRow, r.bottom);
    maxCol = Math.max(maxCol, r.right);
    if (r.bottom > r.top || r.right > r.left) {
      mergeMap.set(editKey(r.top, r.left), { rowSpan: r.bottom - r.top + 1, colSpan: r.right - r.left + 1 });
      for (let rr = r.top; rr <= r.bottom; rr++) {
        for (let cc = r.left; cc <= r.right; cc++) {
          if (rr !== r.top || cc !== r.left) covered.add(editKey(rr, cc));
        }
      }
    }
  }
  maxRow = Math.min(maxRow, MAX_ROWS);
  maxCol = Math.min(maxCol, MAX_COLS);

  const cols: number[] = [];
  const hiddenCols: boolean[] = [];
  for (let c = 1; c <= maxCol; c++) {
    const col = ws.getColumn(c);
    const w = col.width;
    hiddenCols.push(Boolean(col.hidden));
    cols.push(col.hidden ? 0 : Math.max(28, Math.round((w ?? 8.43) * 7 + 5)));
  }

  const rows: GridRow[] = [];
  for (let r = 1; r <= maxRow; r++) {
    const row = ws.getRow(r);
    const rowStyle = ((row as unknown as { style?: StyleLike }).style ?? {}) as StyleLike;
    const hidden = Boolean(row.hidden);
    const height = row.hidden ? 0 : Math.max(18, Math.round((row.height ?? 15) * 1.333));
    const cells: (GridCell | null)[] = [];
    for (let c = 1; c <= maxCol; c++) {
      const key = editKey(r, c);
      if (covered.has(key)) {
        cells.push(null);
        continue;
      }
      const cell = ws.getCell(r, c);
      const css: CSSProperties = {};
      const colStyle = (ws.getColumn(c).style ?? {}) as StyleLike;
      const cellStyle = cell.style as StyleLike;
      applyStyle(css, colStyle);
      applyStyle(css, rowStyle);
      applyStyle(css, cellStyle);
      const edit = edits?.[key];
      const text = edit ? edit.value : cellDisplay(cell);
      const kind = edit ? edit.previousKind : cellKind(cell.value);
      const merge = mergeMap.get(key);
      cells.push({
        r,
        c,
        address: cellAddress(r, c),
        text,
        kind,
        style: css,
        rowSpan: merge?.rowSpan,
        colSpan: merge?.colSpan,
        edited: edit,
      });
    }
    rows.push({ index: r, height, hidden, cells });
  }

  const views = ws.views as { state?: string; showGridLines?: boolean }[] | undefined;
  const showGridLines = !views?.some(v => v.showGridLines === false);

  return { name: ws.name, cols, hiddenCols, rows, showGridLines, images: anchored ?? {} };
}
