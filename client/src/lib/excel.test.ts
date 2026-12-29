import { describe, expect, it, vi } from "vitest";
import ExcelJS from "exceljs";

// Fixture mínimo embebido: los runners de CI no comparten archivos temporales del entorno local.
const JPEG = "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAP//////////////////////////////////////////////////////////////////////////////////////2wBDAf//////////////////////////////////////////////////////////////////////////////////////wAARCAABAAEDASIAAhEBAxEB/8QAFQABAQAAAAAAAAAAAAAAAAAAAAX/xAAUEAEAAAAAAAAAAAAAAAAAAAAA/9oADAMBAAIQAxAAAAGf/8QAFBABAAAAAAAAAAAAAAAAAAAAAP/aAAgBAQABBQJ//8QAFBEBAAAAAAAAAAAAAAAAAAAAAP/aAAgBAwEBPwF//8QAFBEBAAAAAAAAAAAAAAAAAAAAAP/aAAgBAgEBPwF//8QAFBABAAAAAAAAAAAAAAAAAAAAAP/aAAgBAQAGPwJ//8QAFBABAAAAAAAAAAAAAAAAAAAAAP/aAAgBAQABPyF//9k=";

vi.mock("./images", async () => {
  const actual = await vi.importActual<typeof import("./images")>("./images");
  return {
    ...actual,
    forExcel: vi.fn(async () => ({ base64: JPEG, width: 400, height: 300 })),
  };
});

import { buildExportWorkbook, applyCellEdits, workbookToBlob, SHEET_NAMES, formatPhotoDateTime } from "./excel";
import { buildGridSheet, cellDisplay, formatNumber } from "./grid";
import type { Inspection, Photo, Project } from "./types";

function makeSourceBook() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Datos ITE");
  ws.getColumn(1).width = 24;
  ws.getColumn(3).width = 30;
  ws.mergeCells("A1:D1");
  ws.getCell("A1").value = "TOMA DE DATOS ESTANTERÍAS 2025";
  ws.getCell("A1").font = { bold: true, size: 14 };
  ws.getCell("A1").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1E2227" } };
  ws.getCell("A1").font = { bold: true, size: 14, color: { argb: "FFFFFFFF" } };
  ws.getCell("A2").value = "Cliente:";
  ws.getCell("B2").value = "Cliente Antiguo";
  ws.getCell("A3").value = "Altura pasillo (m):";
  ws.getCell("B3").value = 9.5;
  ws.getCell("B3").numFmt = "0.00";
  const headers = ["Zona", "Estantería", "Componente", "Severidad"];
  headers.forEach((h, i) => (ws.getCell(5, i + 1).value = h));
  ws.getCell("A6").value = "1";
  ws.getCell("B6").value = 14;
  ws.getCell("C6").value = "Larguero";
  ws.getCell("D6").value = "Amarillo";
  return wb;
}

const project: Project = {
  id: "p1",
  cliente: "Logística Ibérica",
  centro: "Almacén Valencia",
  direccion: "Pol. Norte",
  tecnico: "Técnico GSA",
  normas: "UNE 58014:2010",
  createdAt: 1,
  updatedAt: 1,
};

const photo: Photo = {
  id: "ph1",
  inspectionId: "i2",
  blob: new Blob([Buffer.from(JPEG, "base64")], { type: "image/jpeg" }),
  width: 400,
  height: 300,
  caption: "Abolladura larguero",
  elementId: "e1",
  kind: "dano",
  takenAt: 1,
};

describe("exportación del Excel anual", () => {
  it("formatea la fecha y hora local de las fotografías", () => {
    const formatted = formatPhotoDateTime(new Date(2026, 5, 15, 9, 7).getTime());
    expect(formatted).toContain("15/06/2026");
    expect(formatted).toContain("09:07");
  });

  it("genera el Excel nuevo con ediciones, resaltado, comparativa y fotos", async () => {
    const source = await makeSourceBook().xlsx.writeBuffer();
    const prev: Inspection = {
      id: "i1",
      projectId: "p1",
      year: 2025,
      fecha: "2025-06-01",
      tecnico: "A",
      notas: "",
      prevId: null,
      elements: [
        {
          id: "e0",
          zona: "1",
          estanteria: "14",
          nivel: "3",
          ubicacion: "",
          componente: "Larguero",
          dano: "Abolladura",
          severidad: "amarillo",
          accion: "Vigilar",
          observaciones: "",
          estado: "abierto",
          originId: null,
          photoIds: [],
          createdAt: 1,
          updatedAt: 1,
        },
      ],
      cellEdits: {},
      anchoredPhotos: [],
      createdAt: 1,
      updatedAt: 1,
    };
    const cur: Inspection = {
      id: "i2",
      projectId: "p1",
      year: 2026,
      fecha: "2026-06-01",
      tecnico: "B",
      notas: "Notas",
      prevId: "i1",
      elements: [
        {
          ...prev.elements[0],
          id: "e1",
          originId: "e0",
          severidad: "rojo",
          estado: "abierto",
          photoIds: ["ph1"],
        },
      ],
      cellEdits: {
        "Datos ITE": {
          "2:2": { value: "Cliente Nuevo", previous: "Cliente Antiguo", previousKind: "text", ts: 1 },
          "3:2": { value: "10,25", previous: "9,50", previousKind: "number", ts: 1 },
        },
      },
      anchoredPhotos: [{ id: "ap1", photoId: "ph1", sheet: "Datos ITE", row: 8, col: 3, width: 300, height: 225 }],
      createdAt: 1,
      updatedAt: 1,
    };

    const { wb, diff } = await buildExportWorkbook({
      project,
      inspection: cur,
      prevInspection: prev,
      workBuffer: source as ArrayBuffer,
      prevBuffer: source as ArrayBuffer,
      photos: [photo],
      options: {
        includePhotos: true,
        highlightChanges: true,
        includeCompare: true,
        includeRegistry: true,
        includeSummary: true,
        includePhotoSheet: true,
        includeExcelChanges: true,
      },
    });

    const names = wb.worksheets.map(ws => ws.name);
    expect(names[0]).toBe(SHEET_NAMES.summary);
    expect(names).toContain(SHEET_NAMES.comparison);
    expect(names).toContain(SHEET_NAMES.registry);
    expect(names).toContain(SHEET_NAMES.photos);
    expect(names).toContain(SHEET_NAMES.excelChanges);
    expect(names).toContain("Datos ITE");

    const data = wb.getWorksheet("Datos ITE")!;
    expect(data.getCell("B2").value).toBe("Cliente Nuevo");
    expect(data.getCell("B2").fill).toMatchObject({ fgColor: { argb: "FFFFF59D" } });
    expect(data.getCell("B3").value).toBe(10.25);
    expect(data.getImages().length).toBe(1);

    // Comparativa: el daño pasa de amarillo a rojo => empeorado
    const comp = wb.getWorksheet(SHEET_NAMES.comparison)!;
    const firstRow: unknown[] = (comp.getRow(6).values as unknown[]).slice(1);
    expect(String(firstRow[0])).toBe("Empeorado");

    const registry = wb.getWorksheet(SHEET_NAMES.registry)!;
    expect(registry.getImages().length).toBe(1);

    // El Excel resultante se puede volver a abrir
    const blob = await workbookToBlob(wb);
    const reopened = new ExcelJS.Workbook();
    await reopened.xlsx.load(await blob.arrayBuffer());
    expect(reopened.worksheets.length).toBe(names.length);
    expect(reopened.getWorksheet("Datos ITE")!.getCell("B2").value).toBe("Cliente Nuevo");

    // Solo B2 y B3 difieren respecto al Excel anterior
    expect(diff.map(d => d.cell).sort()).toEqual(["B2", "B3"]);
  });

  it("crea un libro nuevo si no hay Excel de trabajo", async () => {
    const insp: Inspection = {
      id: "i3",
      projectId: "p1",
      year: 2026,
      fecha: "2026-01-01",
      tecnico: "",
      notas: "",
      prevId: null,
      elements: [],
      cellEdits: {},
      anchoredPhotos: [],
      createdAt: 1,
      updatedAt: 1,
    };
    const { wb } = await buildExportWorkbook({
      project,
      inspection: insp,
      prevInspection: null,
      workBuffer: null,
      prevBuffer: null,
      photos: [],
      options: { includePhotos: false, highlightChanges: true, includeCompare: true, includeRegistry: true, includeSummary: true, includePhotoSheet: true, includeExcelChanges: true },
    });
    expect(wb.getWorksheet("Datos ITE")).toBeTruthy();
    expect(wb.getWorksheet(SHEET_NAMES.summary)).toBeTruthy();
    expect(wb.getWorksheet(SHEET_NAMES.comparison)).toBeFalsy();
  });
});

describe("rejilla", () => {
  it("lee valores, estilos y combinaciones de un Excel", async () => {
    const wb = makeSourceBook();
    const buf = await wb.xlsx.writeBuffer();
    const re = new ExcelJS.Workbook();
    await re.xlsx.load(buf);
    const ws = re.getWorksheet("Datos ITE")!;
    const grid = buildGridSheet(ws, { "2:2": { value: "Cliente Nuevo", previous: "Cliente Antiguo", previousKind: "text", ts: 1 } });
    const a1 = grid.rows[0].cells[0]!;
    expect(a1.colSpan).toBe(4);
    expect(a1.style.backgroundColor).toBe("#1e2227");
    expect(grid.rows[0].cells[1]).toBeNull();
    expect(grid.rows[1].cells[1]!.text).toBe("Cliente Nuevo");
    expect(grid.rows[1].cells[1]!.edited?.previous).toBe("Cliente Antiguo");
    expect(grid.rows[2].cells[1]!.text).toBe("9,50");
  });

  it("formatea números y aplica ediciones numéricas", async () => {
    expect(formatNumber(1234.5, "#,##0.00")).toBe("1.234,50");
    expect(formatNumber(0.25, "0%")).toBe("25%");
    const wb = makeSourceBook();
    const ws = wb.getWorksheet("Datos ITE")!;
    applyCellEdits(wb, { "Datos ITE": { "3:2": { value: "12,5", previous: "9,50", previousKind: "number", ts: 1 } } }, { highlight: false });
    expect(ws.getCell("B3").value).toBe(12.5);
    expect(cellDisplay(ws.getCell("B3"))).toBe("12,50");
  });
});
