/**
 * Lectura automática de la toma de datos: Claude lee el PDF anotado a mano y
 * devuelve qué sigue, qué está reparado, lo nuevo y las fotos de cada cosa.
 * La llamada sale del navegador con la clave de la API que pone el usuario.
 */
import { nanoid } from "nanoid";
import { HEADER_REFS, severityFromText, statusText } from "./anexo";
import { groupByShelf, shelfCells, type TemplateShelf } from "./anexo-app";
import { findPhotos } from "./photo-time";
import type { AnexoFields, AnexoShelf, Inspection, InspectionElement, Photo } from "./types";

export const MODEL = "claude-opus-5-6";
const FIELDS = ["estado", "dano", "medida", "seccion", "modulo", "dt", "lado", "nivel", "unidades"] as const;
type Field = (typeof FIELDS)[number];

export interface Reading {
  informe: string;
  fecha: string;
  fotoPortada: string;
  estanterias: {
    id: string;
    cambios: { ref: string; valor: string }[];
    fotoGeneral: string;
    anteriores: { id: string; situacion: "sigue" | "reparado" | "sin_anotacion"; cambios: { campo: Field; valor: string }[]; fotos: string }[];
    nuevos: (Record<Field, string> & { fotos: string })[];
  }[];
  dudas: string[];
}

const str = { type: "string" } as const;
const object = <T extends Record<string, unknown>>(properties: T) => ({ type: "object", properties, required: Object.keys(properties), additionalProperties: false });
const array = (items: unknown) => ({ type: "array", items });

const SCHEMA = object({
  informe: str,
  fecha: str,
  fotoPortada: str,
  estanterias: array(
    object({
      id: str,
      cambios: array(object({ ref: { type: "string", enum: HEADER_REFS }, valor: str })),
      fotoGeneral: str,
      anteriores: array(
        object({
          id: str,
          situacion: { type: "string", enum: ["sigue", "reparado", "sin_anotacion"] },
          cambios: array(object({ campo: { type: "string", enum: [...FIELDS] }, valor: str })),
          fotos: str,
        }),
      ),
      nuevos: array(object({ ...Object.fromEntries(FIELDS.map(f => [f, str])), fotos: str })),
    }),
  ),
  dudas: array(str),
});

const INSTRUCTIONS = `Eres quien prepara el Anexo II de la inspección técnica anual de estanterías (ITE) de GSA.
El PDF es el Anexo II del año anterior impreso, con las anotaciones a mano de la inspección de este año (a veces junto al informe principal: interesa el Anexo II).
Lee TODAS las anotaciones manuscritas, página a página, y tradúcelas a datos. Debajo tienes lo que decía el año anterior, con sus identificadores.

- informe, fecha (aaaa-mm-dd) y fotoPortada: solo si están anotados; si no, "".
- estanterias: una entrada por cada estantería con alguna anotación. "id" es el identificador dado; para una estantería nueva, "".
- cambios: datos de cabecera corregidos o, en estanterías nuevas, todos los anotados. Referencias: C8 zona, C9 nº estantería, C10 nº módulos, F10 distribución, N8 tipo, K9 sencilla/doble, C13 altura, E13 anchura, H13 perfil del bastidor, M13 perfil del larguero, O13 longitud del larguero, C17 suelo, D17-I17 niveles 1º-6º.
- anteriores: un elemento por cada daño anterior de esa estantería. "reparado" si está tachado o marcado como reparado; "sigue" si está marcado como que continúa o corregido; "sin_anotacion" si no hay nada escrito sobre él. En "cambios" solo lo modificado (por ejemplo, unidades de 8 a 4).
- nuevos: daños y modificaciones escritos a mano que no estaban. estado es ROJO, AMBAR o VERDE (AMBAR si no se indica). Campos no anotados, "".
- fotos y fotoGeneral: los números de foto tal como están escritos (por ejemplo "0297/98/99/0303") o la hora; "" si no hay.
- dudas: en español, cada cosa que no se lea bien, que no sepas dónde colocar o una foto sin daño claro, indicando la página. No inventes: ante la duda, deja el campo vacío y anótalo.`;

/** Lo que había el año anterior, para que la lectura se refiera a ello por su identificador. */
export function previousData(inspection: Inspection, template: TemplateShelf[]) {
  const shelves = inspection.anexo?.shelves ?? [];
  const elements = inspection.elements.filter(e => !e.anexo?.leido);
  const { groups } = groupByShelf(elements, shelves, template);
  return shelves
    .filter(s => !s.leido)
    .map(s => ({
      id: s.id,
      cabecera: shelfCells(s, template),
      danos: (groups.get(s.id) ?? []).map(e => {
        const a = e.anexo ?? {};
        return { id: e.id, estado: statusText(e), dano: e.dano, medida: a.medida, seccion: a.seccion, modulo: a.modulo, dt: a.dt, lado: a.lado, nivel: e.nivel, unidades: a.unidades };
      }),
    }));
}

async function base64(buffer: ArrayBuffer) {
  const url = await new Promise<string>((ok, ko) => {
    const r = new FileReader();
    r.onload = () => ok(String(r.result));
    r.onerror = () => ko(r.error);
    r.readAsDataURL(new Blob([buffer]));
  });
  return url.slice(url.indexOf(",") + 1);
}

/** Junta el texto de una respuesta en streaming (SSE) y comprueba que terminó bien. */
export async function streamText(body: ReadableStream<Uint8Array>, onProgress?: (chars: number) => void) {
  const reader = body.pipeThrough(new TextDecoderStream() as ReadableWritablePair<string, Uint8Array>).getReader();
  let pending = "";
  let text = "";
  let stop = "";
  for (;;) {
    const { value, done } = await reader.read();
    if (done) break;
    pending += value;
    const lines = pending.split("\n");
    pending = lines.pop()!;
    for (const line of lines) {
      if (!line.startsWith("data:")) continue;
      const event = JSON.parse(line.slice(5));
      if (event.type === "error") throw new Error(event.error?.message ?? "El servicio devolvió un error.");
      if (event.type === "content_block_delta" && event.delta?.type === "text_delta") {
        text += event.delta.text;
        onProgress?.(text.length);
      }
      if (event.type === "message_delta" && event.delta?.stop_reason) stop = event.delta.stop_reason;
    }
  }
  if (stop !== "end_turn") {
    throw new Error(stop === "max_tokens" ? "La lectura se cortó por ser demasiado larga." : "La lectura no terminó; vuelve a intentarlo.");
  }
  return text;
}

export async function readNotes(args: { key: string; pdf: ArrayBuffer; inspection: Inspection; template: TemplateShelf[]; onProgress?: (chars: number) => void }): Promise<Reading> {
  const response = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: {
      "content-type": "application/json",
      "x-api-key": args.key,
      "anthropic-version": "2026-10-21",
      "anthropic-dangerous-direct-browser-access": "true",
    },
    body: JSON.stringify({
      model: MODEL,
      max_tokens: 64000,
      stream: true,
      output_config: { effort: "high", format: { type: "json_schema", schema: SCHEMA } },
      messages: [
        {
          role: "user",
          content: [
            { type: "document", source: { type: "base64", media_type: "application/pdf", data: await base64(args.pdf) } },
            { type: "text", text: `${INSTRUCTIONS}\n\nAño anterior:\n${JSON.stringify(previousData(args.inspection, args.template))}` },
          ],
        },
      ],
    }),
  });
  if (!response.ok || !response.body) {
    const detail = await response.json().catch(() => null);
    if (response.status === 401) throw new Error("La clave de la API no es válida.");
    throw new Error(detail?.error?.message ?? `El servicio respondió ${response.status}.`);
  }
  return JSON.parse(await streamText(response.body, args.onProgress)) as Reading;
}

/** Pasa la lectura a la inspección. Volver a leer sustituye lo que añadió la lectura anterior. */
export function applyReading(inspection: Inspection, reading: Reading, template: TemplateShelf[], photos: Photo[]) {
  const dudas = [...reading.dudas];
  const counts = { sigue: 0, reparado: 0, sinAnotacion: 0, nuevos: 0, estanterias: 0 };
  const now = Date.now();
  const find = (refs: string, what: string) => {
    if (!refs.trim()) return [];
    const found = findPhotos(photos, refs).map(p => p.id);
    if (!found.length) dudas.push(`No está subida la foto «${refs}» (${what}).`);
    return found;
  };

  const data = inspection.anexo ?? { shelves: [] };
  let shelves: AnexoShelf[] = data.shelves.filter(s => !s.leido).map(s => ({ ...s, cells: { ...s.cells } }));
  let elements = inspection.elements.filter(e => !e.anexo?.leido);

  const apply = (e: InspectionElement, field: Field, value: string): InspectionElement => {
    if (field === "dano") return { ...e, dano: value, componente: value };
    if (field === "nivel") return { ...e, nivel: value };
    if (field === "estado") return { ...e, severidad: severityFromText(value), anexo: { ...e.anexo, estadoTexto: undefined } };
    return { ...e, anexo: { ...e.anexo, [field]: value } as AnexoFields };
  };

  for (const entry of reading.estanterias) {
    let shelf = shelves.find(s => s.id === entry.id);
    if (!shelf) {
      shelf = { id: nanoid(8), sheet: null, cells: Object.fromEntries(HEADER_REFS.map(ref => [ref, ""])), leido: true };
      shelves = [...shelves, shelf];
      counts.estanterias++;
    }
    for (const c of entry.cambios) if (c.valor) shelf.cells[c.ref] = c.valor;
    const cells = shelfCells(shelf, template);
    const label = `estantería ${cells.C9 || "nueva"}`;
    const general = find(entry.fotoGeneral, `general, ${label}`)[0];
    if (general) shelf.generalPhotoId = general;

    for (const item of entry.anteriores) {
      if (item.situacion === "sin_anotacion") {
        counts.sinAnotacion++;
        continue;
      }
      if (!elements.some(e => e.id === item.id)) {
        dudas.push(`Hay una anotación sobre un daño anterior que no encuentro (${label}).`);
        continue;
      }
      counts[item.situacion]++;
      const ids = find(item.fotos, label);
      elements = elements.map(e => {
        if (e.id !== item.id) return e;
        const next = item.cambios.reduce((acc, c) => apply(acc, c.campo, c.valor), e);
        return { ...next, estado: item.situacion === "reparado" ? "reparado" : "abierto", photoIds: ids.length ? ids : next.photoIds, updatedAt: now };
      });
    }

    for (const item of entry.nuevos) {
      counts.nuevos++;
      const element: InspectionElement = {
        id: nanoid(12), zona: cells.C8 ?? "", estanteria: cells.C9 ?? "", nivel: item.nivel, ubicacion: "", componente: item.dano, dano: item.dano,
        severidad: severityFromText(item.estado), accion: "", observaciones: "", estado: "abierto", originId: null,
        photoIds: find(item.fotos, `${item.dano}, ${label}`), createdAt: now, updatedAt: now,
        anexo: { hoja: shelf.sheet ?? shelf.id, leido: true, medida: item.medida, seccion: item.seccion, modulo: item.modulo, dt: item.dt, lado: item.lado, unidades: item.unidades },
      };
      elements = [...elements, element];
    }
  }

  const cover = find(reading.fotoPortada, "portada")[0];
  return {
    inspection: {
      ...inspection,
      fecha: /^\d{4}-\d\d-\d\d$/.test(reading.fecha) ? reading.fecha : inspection.fecha,
      elements,
      anexo: { ...data, shelves, informe: reading.informe || data.informe, coverPhotoId: cover ?? data.coverPhotoId },
    },
    counts,
    dudas,
  };
}
