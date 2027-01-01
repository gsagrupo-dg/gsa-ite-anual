import ExcelJS from "exceljs";
import { describe, expect, it } from "vitest";
import { buildAnexo, readTemplate } from "./anexo";
import { parseRealIteWorkbook } from "./ite-real";
import type { InspectionElement } from "./types";

async function template() {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet("DATOS INTERNOS. NO IMPRMIR").getCell("C24").value = "Nº CONTRATO;";
  wb.addWorksheet("PORTADA").getCell("A18").value = "CLIENTE";
  const ws = wb.addWorksheet("GENERAL");
  ws.getCell("A7").value = " LOCALIZACIÓN, TIPO ESTANTERÍA";
  ws.getCell("C8").value = "GENERAL";
  ws.getCell("C9").value = 1;
  ws.getCell("A18").value = "DESCRIPCIÓN NO CONFORMIDADES";
  ["ESTADO", "PTO. INSPECCIÓN", "", "", "", "", "MEDIDA", "", "Nº MÓDULO"].forEach((v, i) => v && (ws.getCell(19, i + 1).value = v));
  ws.getCell("O19").value = "UNID.";
  ws.getCell("P19").value = "FOTO/INFO";
  ws.getCell("A21").value = "AMBAR";
  ws.getCell("B21").value = "DAÑO REPARADO";
  ws.getCell("A22").value = "AMBAR";
  ws.getCell("B22").value = "DAÑO QUE SIGUE";
  return new Uint8Array(await wb.xlsx.writeBuffer());
}

const damage = (dano: string, patch: Partial<InspectionElement> = {}): InspectionElement => ({
  id: dano, zona: "GENERAL", estanteria: "1", nivel: "2", ubicacion: "", componente: dano, dano, severidad: "amarillo",
  accion: "", observaciones: "", estado: "abierto", originId: null, photoIds: [], createdAt: 0, updatedAt: 0, ...patch,
});

describe("generador del Anexo II", () => {
  it("quita lo reparado, conserva lo pendiente y añade daños y estanterías", async () => {
    const source = await template();
    expect((await readTemplate(source)).shelves.map(s => s.sheet)).toEqual(["GENERAL"]);

    const { xlsx, model } = await buildAnexo({
      template: source,
      informe: "26/10059/01/00/M",
      fecha: "2026-10-19",
      shelves: [
        {
          sheet: "GENERAL",
          cells: { H13: "100" },
          rows: [
            { element: damage("DAÑO REPARADO", { estado: "reparado" }), photos: [] },
            { element: damage("DAÑO QUE SIGUE", { estado: "por_revisar" }), photos: [] },
            { element: damage("DAÑO NUEVO <&>", { severidad: "rojo", anexo: { medida: "2700" } }), photos: [] },
          ],
        },
        { sheet: null, cells: { C9: "2" }, rows: [{ element: damage("EN ESTANTERIA NUEVA"), photos: [] }] },
      ],
    });

    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(xlsx.buffer as ArrayBuffer);
    const parsed = parseRealIteWorkbook(wb);
    expect(parsed.equipmentSheets).toEqual(["GENERAL", "GENERAL (2)"]);
    expect(parsed.elements.map(e => e.dano)).toEqual(["DAÑO QUE SIGUE", "DAÑO NUEVO <&>", "EN ESTANTERIA NUEVA"]);
    expect(parsed.elements[1]).toMatchObject({ severidad: "rojo", nivel: "2", estanteria: "1" });
    expect(parsed.elements[1].anexo?.medida).toBe("2700");
    expect(parsed.elements[2].estanteria).toBe("2");
    expect(parsed.contract).toBe("26/10059/01/00/M");
    expect(model.shelves.map(s => s.rows.length)).toEqual([2, 1]);
  });
});
