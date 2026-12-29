import { describe, expect, it } from "vitest";
import ExcelJS from "exceljs";
import { parseRealIteWorkbook } from "./ite-real";

describe("importador Anexo II real", () => {
  it("reconoce las hojas de estantería y convierte no conformidades", () => {
    const wb = new ExcelJS.Workbook();
    const internal = wb.addWorksheet("DATOS INTERNOS. NO IMPRMIR");
    internal.getCell("H21").value = new Date(2026, 9, 19);
    internal.getCell("H24").value = "25/10227/01/00/M";
    const portada = wb.addWorksheet("PORTADA");
    portada.getCell("A18").value = "TOYOTA MATERIAL HANDLING";
    portada.getCell("A20").value = "SEVILLA";
    const ws = wb.addWorksheet("GENERAL 1");
    ws.getCell("A7").value = " LOCALIZACIÓN, TIPO ESTANTERÍA";
    ws.getCell("A8").value = "ZONA:";
    ws.getCell("C8").value = "GENERAL";
    ws.getCell("C9").value = 1;
    ws.getCell("A18").value = "DESCRIPCIÓN NO CONFORMIDADES ";
    ws.getCell("A21").value = "AMBAR";
    ws.getCell("B21").value = "SIN CARTEL DE CARGA";
    ws.getCell("I21").value = "B03";
    ws.getCell("N21").value = 1;
    ws.getCell("O21").value = 1;
    ws.getCell("A22").value = "VERDE";
    ws.getCell("B22").value = "LARGUERO";
    ws.getCell("G22").value = 2700;

    const result = parseRealIteWorkbook(wb);
    expect(result.isAnexoII).toBe(true);
    expect(result.equipmentSheets).toEqual(["GENERAL 1"]);
    expect(result.client).toBe("TOYOTA MATERIAL HANDLING");
    expect(result.centre).toBe("SEVILLA");
    expect(result.contract).toBe("25/10227/01/00/M");
    expect(result.elements).toHaveLength(2);
    expect(result.elements[0]).toMatchObject({ zona: "GENERAL", estanteria: "1", nivel: "1", severidad: "amarillo" });
    expect(result.elements[0].ubicacion).toContain("Módulo B03");
    expect(result.elements[1].severidad).toBe("verde");
  });
});
