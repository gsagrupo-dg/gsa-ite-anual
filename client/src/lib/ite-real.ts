import type ExcelJS from "exceljs";
import { nanoid } from "nanoid";
import type { InspectionElement, Severity } from "./types";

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

function severityFromCell(value: unknown): Severity {
  const v = text(value).toLowerCase();
  if (v.includes("rojo") || v.includes("red")) return "rojo";
  if (v.includes("naranja") || v.includes("orange")) return "naranja";
  if (v.includes("verde") || v.includes("green")) return "verde";
  return "amarillo";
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

function makeElement(ws: ExcelJS.Worksheet, row: number, now: number): InspectionElement | null {
  const status = text(ws.getCell(row, 1).value);
  const damage = text(ws.getCell(row, 2).value);
  if (!damage || !status || row < 21) return null;

  const zona = text(ws.getCell("C8").value);
  const estanteria = text(ws.getCell("C9").value);
  const measure = text(ws.getCell(row, 7).value);
  const module = text(ws.getCell(row, 9).value);
  const direction = text(ws.getCell(row, 12).value);
  const side = text(ws.getCell(row, 13).value);
  const level = text(ws.getCell(row, 14).value);
  const units = text(ws.getCell(row, 15).value);
  const photoInfo = text(ws.getCell(row, 16).value) || text(ws.getCell(row, 17).value);
  const location = [module && `Módulo ${module}`, direction, side].filter(Boolean).join(" · ");
  const details = [measure && `Medida: ${measure}`, units && `Unidades: ${units}`, photoInfo && `Foto/info: ${photoInfo}`].filter(Boolean).join(" · ");

  return {
    id: nanoid(12),
    zona,
    estanteria,
    nivel: level,
    ubicacion: location,
    componente: damage,
    dano: damage,
    severidad: severityFromCell(status),
    accion: "",
    observaciones: details,
    estado: "abierto",
    originId: null,
    photoIds: [],
    createdAt: now,
    updatedAt: now,
  };
}

export function parseRealIteWorkbook(wb: ExcelJS.Workbook): ParsedIteWorkbook {
  const sheets = wb.worksheets.map(ws => ws.name);
  const internal = wb.getWorksheet("DATOS INTERNOS. NO IMPRMIR");
  const portada = wb.getWorksheet("PORTADA");
  const equipment = wb.worksheets.filter(equipmentSheet);
  const elements: InspectionElement[] = [];
  const now = Date.now();

  for (const ws of equipment) {
    for (let row = 21; row <= ws.rowCount; row++) {
      const element = makeElement(ws, row, now);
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
