import { describe, expect, it } from "vitest";
import ExcelJS from "exceljs";
import { compareInspections, countByType, diffWorkbooks } from "./compare";
import type { Inspection, InspectionElement, Severity } from "./types";

function el(id: string, over: Partial<InspectionElement> = {}): InspectionElement {
  return {
    id,
    zona: "1",
    estanteria: "14",
    nivel: "3",
    ubicacion: "Frente",
    componente: "Larguero",
    dano: "Abolladura",
    severidad: "amarillo" as Severity,
    accion: "Vigilar",
    observaciones: "",
    estado: "abierto",
    originId: null,
    photoIds: [],
    createdAt: 1,
    updatedAt: 1,
    ...over,
  };
}

function insp(id: string, year: number, elements: InspectionElement[], prevId: string | null = null): Inspection {
  return {
    id,
    projectId: "p1",
    year,
    fecha: `${year}-06-01`,
    tecnico: "T",
    notas: "",
    prevId,
    elements,
    cellEdits: {},
    anchoredPhotos: [],
    createdAt: 1,
    updatedAt: 1,
  };
}

describe("compareInspections", () => {
  const prev = insp("a", 2025, [
    el("a1", { severidad: "amarillo" }),
    el("a2", { estanteria: "15", severidad: "naranja", estado: "abierto" }),
    el("a3", { estanteria: "16", severidad: "rojo" }),
    el("a4", { estanteria: "17", estado: "reparado" }),
  ]);

  const cur = insp(
    "b",
    2026,
    [
      el("b1", { originId: "a1", severidad: "amarillo", estado: "abierto" }),
      el("b2", { originId: "a2", severidad: "rojo", estado: "abierto" }),
      el("b3", { originId: "a3", severidad: "rojo", estado: "reparado" }),
      el("b5", { estanteria: "20", dano: "Corrosión / óxido", severidad: "naranja", estado: "abierto" }),
      el("b6", { originId: "a1", severidad: "amarillo", estado: "por_revisar", estanteria: "18" }),
    ],
    "a",
  );

  it("clasifica persistente, empeorado, reparado, nuevo y por revisar", () => {
    const result = compareInspections(prev, cur);
    const type = (id: string) => result.find(r => r.current?.id === id)?.type;
    expect(type("b1")).toBe("persistente");
    expect(type("b2")).toBe("empeorado");
    expect(type("b3")).toBe("reparado");
    expect(type("b5")).toBe("nuevo");
    expect(type("b6")).toBe("por_revisar");
  });

  it("no duplica daños ya emparejados y omite los reparados del año anterior", () => {
    const result = compareInspections(prev, cur);
    // a2 está emparejado con b2 (empeorado), no aparece como reparado
    expect(result.find(r => r.previous?.id === "a2" && !r.current)).toBeUndefined();
    // a4 ya estaba reparado en 2025: no vuelve a aparecer
    expect(result.find(r => r.previous?.id === "a4")).toBeUndefined();
  });

  it("cuenta los tipos de cambio", () => {
    const counts = countByType(compareInspections(prev, cur));
    expect(counts.nuevo).toBe(1);
    expect(counts.empeorado).toBe(1);
    expect(counts.persistente).toBe(1);
    expect(counts.por_revisar).toBe(1);
    expect(counts.reparado).toBe(1); // b3
  });

  it("cuenta como reparado el daño anterior que ya no se registra", () => {
    const p = insp("p", 2025, [el("x1", { severidad: "naranja" }), el("x2", { severidad: "rojo" })]);
    const c = insp("c", 2026, [el("y2", { originId: "x2", severidad: "rojo" })]);
    const r = compareInspections(p, c);
    expect(r.find(x => x.previous?.id === "x1" && !x.current)?.type).toBe("reparado");
  });

  it("detecta mejorado y empareja por ubicación cuando no hay originId", () => {
    const p = insp("p", 2025, [el("x1", { severidad: "rojo", dano: "Corrosión" })]);
    const c = insp("c", 2026, [el("y1", { severidad: "amarillo", dano: "Corrosión" })]);
    const r = compareInspections(p, c);
    expect(r).toHaveLength(1);
    expect(r[0].type).toBe("mejorado");
  });
});

describe("diffWorkbooks", () => {
  async function makeBook(values: Record<string, string | number>) {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Datos");
    for (const [addr, v] of Object.entries(values)) ws.getCell(addr).value = v;
    return wb;
  }

  it("detecta celdas modificadas, nuevas y vaciadas", async () => {
    const a = await makeBook({ A1: "Inspección 2025", B2: 10, C3: "Antiguo" });
    const b = await makeBook({ A1: "Inspección 2026", B2: 12, D4: "Nuevo" });
    const diff = diffWorkbooks(a, b);
    const byCell = Object.fromEntries(diff.map(d => [d.cell, d]));
    expect(byCell.A1.type).toBe("modificado");
    expect(byCell.A1.previous).toBe("Inspección 2025");
    expect(byCell.A1.current).toBe("Inspección 2026");
    expect(byCell.B2.type).toBe("modificado");
    expect(byCell.C3.type).toBe("eliminado");
    expect(byCell.D4.type).toBe("nuevo");
  });

  it("detecta hojas nuevas y eliminadas", async () => {
    const a = new ExcelJS.Workbook();
    a.addWorksheet("Vieja");
    const b = new ExcelJS.Workbook();
    b.addWorksheet("Nueva");
    const diff = diffWorkbooks(a, b);
    expect(diff.some(d => d.type === "hoja_eliminada")).toBe(true);
    expect(diff.some(d => d.type === "hoja_nueva")).toBe(true);
  });
});
