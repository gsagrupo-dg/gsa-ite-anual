import { describe, expect, it } from "vitest";
import { inheritedElements } from "./actions";
import { ambarVencido, pasarARojo } from "./ambar";
import type { Inspection, InspectionElement } from "./types";

const base: InspectionElement = {
  id: "a", zona: "", estanteria: "1", nivel: "", ubicacion: "", componente: "Puntal", dano: "Puntal",
  severidad: "amarillo", accion: "", observaciones: "", estado: "por_revisar", originId: "x", photoIds: [],
  createdAt: 0, updatedAt: 0,
};

describe("ámbar que continúa", () => {
  it("avisa solo si viene del año anterior, sigue y está en ámbar", () => {
    expect(ambarVencido(base)).toBe(true);
    expect(ambarVencido({ ...base, originId: null })).toBe(false);
    expect(ambarVencido({ ...base, estado: "reparado" })).toBe(false);
    expect(ambarVencido({ ...base, severidad: "verde" })).toBe(false);
    expect(ambarVencido({ ...base, anexo: { estadoTexto: "*" } })).toBe(false);
    expect(ambarVencido({ ...base, anexo: { ambarMantenido: true } })).toBe(false);
  });

  it("pasa a rojo y deja de avisar", () => {
    const rojo = pasarARojo({ ...base, anexo: { estadoTexto: "AMBAR" } });
    expect(rojo.severidad).toBe("rojo");
    expect(rojo.anexo?.estadoTexto).toBeUndefined();
    expect(ambarVencido(rojo)).toBe(false);
  });

  it("la decisión y la marca de lectura no pasan al año siguiente", () => {
    const prev = { elements: [{ ...base, estado: "abierto", anexo: { ambarMantenido: true, leido: true, medida: "3" } }] } as unknown as Inspection;
    const [next] = inheritedElements(prev);
    expect(next.anexo).toEqual({ medida: "3" });
    expect(ambarVencido(next)).toBe(true);
  });
});
