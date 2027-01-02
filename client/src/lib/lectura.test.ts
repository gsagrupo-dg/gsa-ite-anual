import { describe, expect, it } from "vitest";
import { buildRequest, streamText, type Provider } from "./ia";
import { applyReading, type Reading } from "./lectura";
import type { Inspection, Photo } from "./types";

const inspection: Inspection = {
  id: "i", projectId: "p", year: 2026, fecha: "2026-01-01", tecnico: "", notas: "", prevId: null, cellEdits: {}, anchoredPhotos: [], createdAt: 0, updatedAt: 0,
  elements: ["SIN ANCLAR", "GOLPE"].map(dano => ({
    id: dano, zona: "GENERAL", estanteria: "1", nivel: "", ubicacion: "", componente: dano, dano, severidad: "amarillo", accion: "", observaciones: "",
    estado: "por_revisar", originId: dano, photoIds: [], createdAt: 0, updatedAt: 0, anexo: { hoja: "GENERAL", unidades: "8" },
  })),
  anexo: { informe: "viejo", shelves: [{ id: "s1", sheet: "GENERAL", cells: {} }] },
};
const template = [{ sheet: "GENERAL", cells: { C8: "GENERAL", C9: "1" } }];
const photos = [{ id: "a", name: "IMG_0295.jpg", takenAt: 0 }, { id: "b", name: "IMG_0296.jpg", takenAt: 0 }] as Photo[];
const blank = { seccion: "", modulo: "", dt: "", lado: "", nivel: "", unidades: "", medida: "" };
const reading: Reading = {
  informe: "26/10059/01/00/M", fecha: "2026-10-19", fotoPortada: "", dudas: [],
  estanterias: [
    {
      id: "s1", cambios: [], fotoGeneral: "",
      anteriores: [
        { id: "SIN ANCLAR", situacion: "sigue", cambios: [{ campo: "unidades", valor: "4" }], fotos: "0295" },
        { id: "GOLPE", situacion: "reparado", cambios: [], fotos: "" },
      ],
      nuevos: [{ ...blank, estado: "ROJO", dano: "LARGUERO", fotos: "0296/0300" }],
    },
    { id: "", cambios: [{ ref: "C9", valor: "2" }], fotoGeneral: "0300", anteriores: [], nuevos: [] },
  ],
};

describe("lectura de la toma de datos", () => {
  it("aplica lo leído y al repetir no duplica", () => {
    const first = applyReading(inspection, reading, template, photos);
    const again = applyReading(first.inspection, reading, template, photos);
    for (const { inspection: i, dudas } of [first, again]) {
      expect(i.elements.map(e => [e.dano, e.estado])).toEqual([["SIN ANCLAR", "abierto"], ["GOLPE", "reparado"], ["LARGUERO", "abierto"]]);
      expect(i.elements[0].anexo?.unidades).toBe("4");
      expect(i.elements[0].photoIds).toEqual(["a"]);
      expect(i.elements[2]).toMatchObject({ severidad: "rojo", photoIds: ["b"] });
      expect(i.anexo?.shelves).toHaveLength(2);
      expect(i.anexo?.informe).toBe("26/10059/01/00/M");
      expect(i.fecha).toBe("2026-10-19");
      expect(dudas.join()).toContain("0300");
    }
  });

});

describe("proveedores de IA", () => {
  const sse = (...events: unknown[]) => new Response(": comentario\n\n" + events.map(e => `data: ${JSON.stringify(e)}\n\n`).join("") + "data: [DONE]\n\n").body!;
  const ok: Record<Provider, unknown[]> = {
    anthropic: [{ type: "content_block_delta", delta: { type: "text_delta", text: "{}" } }, { type: "message_delta", delta: { stop_reason: "end_turn" } }],
    openai: [{ type: "response.output_text.delta", delta: "{}" }, { type: "response.completed" }],
    openrouter: [{ choices: [{ delta: { content: "{}" } }] }, { choices: [{ delta: {}, finish_reason: "stop" }] }],
  };

  it.each(Object.keys(ok) as Provider[])("%s: manda el PDF a su servicio y junta la respuesta", async provider => {
    const request = buildRequest({ provider, key: "clave", model: "m", pdf: "UERG", prompt: "p", schema: {} });
    expect(new URL(request.url).hostname).toContain(provider);
    expect(JSON.stringify(request.body)).toContain("UERG");
    expect(JSON.stringify(request.headers)).toContain("clave");
    await expect(streamText(provider, sse(...ok[provider]))).resolves.toBe("{}");
    await expect(streamText(provider, sse(ok[provider][0]))).rejects.toThrow("no terminó");
    await expect(streamText(provider, sse({ type: "error", error: { message: "sin saldo" } }))).rejects.toThrow("sin saldo");
  });
});
