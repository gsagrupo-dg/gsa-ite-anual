import type ExcelJS from "exceljs";
import { nanoid } from "nanoid";
import { anexoColumns, severityFromText } from "./anexo";
import type { InspectionElement } from "./types";

export interface ParsedIteWorkbook {
  isAnexoII: boolean;
  sheets: string[];
  equipmentSheets: string[];
  client: string;
  centre: string;
  contract: string;
  inspectionDate: string;
  elements: InspectionElement[];
}

function text(value: unknown): string {
  if (value === null || value === undefined) return "";
  if (value instanceof Date) return value.toISOString().slice(0, 10);
  return String(value).trim();
}

function isoDate(value: unknown): string {
  if (value instanceof Date) return value.toISOString().slice(0, 10);
  const v = text(value);
  const m = v.match(/(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})/);
  return m ? `${m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}` : "";
}

function equipmentSheet(ws: ExcelJS.Worksheet) {
  return text(ws.getCell("A7").value).toUpperCase().includes("LOCALIZACIÓN") &&
    text(ws.getCell("A18").value).toUpperCase().includes("NO CONFORMIDADES");
}

function makeElement(ws: ExcelJS.Worksheet, row: number, cols: ReturnType<typeof anexoColumns>, now: number): InspectionElement | null {
  const at = (col: number) => (col ? text(ws.getCell(row, col).value) : "");
  const damage = at(cols.dano);
  if (!damage) return null;

  const status = at(cols.estado);
  const photo = at(cols.foto) || (cols.foto > 1 ? at(cols.foto - 1) : "");
  const anexo = {
    hoja: ws.name,
    estadoTexto: status,
    medida: at(cols.medida),
    seccion: at(cols.seccion),
    modulo: at(cols.modulo),
    dt: at(cols.dt),
    lado: at(cols.lado),
    unidades: at(cols.unidades),
    info: /[a-záéíóúñ]{2}/i.test(photo) ? photo : "",
  };
  const location = [anexo.modulo && `Módulo ${anexo.modulo}`, anexo.dt, anexo.lado].filter(Boolean).join(" · ");
  const details = [anexo.medida && `Medida: ${anexo.medida}`, anexo.unidades && `Unidades: ${anexo.unidades}`, photo && `Foto/info: ${photo}`].filter(Boolean).join(" · ");

  return {
    id: nanoid(12),
    zona: text(ws.getCell("C8").value),
    estanteria: text(ws.getCell("C9").value),
    nivel: at(cols.nivel),
    ubicacion: location,
    componente: damage,
    dano: damage,
    severidad: severityFromText(status),
    accion: "",
    observaciones: details,
    estado: "abierto",
    originId: null,
    photoIds: [],
    createdAt: now,
    updatedAt: now,
    anexo,
  };
}

/** Fila de cabecera de la tabla (la que empieza por ESTADO) y sus columnas. */
function tableLayout(ws: ExcelJS.Worksheet) {
  let header = 19;
  for (let row = 15; row <= 30; row++) {
    if (text(ws.getCell(row, 1).value).toUpperCase() === "ESTADO") {
      header = row;
      break;
    }
  }
  const titles: string[] = [];
  for (let col = 1; col <= 20; col++) {
    const cell = ws.getCell(header, col);
    titles.push(cell.isMerged && cell.master.address !== cell.address ? "" : text(cell.value));
  }
  return { header, cols: anexoColumns(titles) };
}

export function parseRealIteWorkbook(wb: ExcelJS.Workbook): ParsedIteWorkbook {
  const sheets = wb.worksheets.map(ws => ws.name);
  const internal = wb.getWorksheet("DATOS INTERNOS. NO IMPRMIR");
  const portada = wb.getWorksheet("PORTADA");
  const equipment = wb.worksheets.filter(equipmentSheet);
  const elements: InspectionElement[] = [];
  const now = Date.now();

  for (const ws of equipment) {
    const { header, cols } = tableLayout(ws);
    for (let row = header + 2; row <= ws.rowCount; row++) {
      const element = makeElement(ws, row, cols, now);
      if (element) elements.push(element);
    }
  }

  return {
    isAnexoII: Boolean(portada && equipment.length),
    sheets,
    equipmentSheets: equipment.map(ws => ws.name),
    client: text(portada?.getCell("A18").value),
    centre: text(portada?.getCell("A20").value),
    contract: text(internal?.getCell("H24").value),
    inspectionDate: isoDate(internal?.getCell("H21").value),
    elements,
  };
}
