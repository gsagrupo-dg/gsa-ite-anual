import { nanoid } from "nanoid";
import { inheritedElements } from "./actions";
import * as db from "./db";
import { loadWorkbook } from "./excel";
import { parseRealIteWorkbook } from "./ite-real";
import { locationKey, type Inspection, type InspectionElement } from "./types";

/**
 * Une los daños de la inspección actual con los heredados de la anterior.
 * Lo que ya se ha trabajado este año se conserva y se enlaza con su daño anterior.
 */
export function mergeInherited(current: InspectionElement[], prev: Inspection): InspectionElement[] {
  const pending = current.slice();
  const out: InspectionElement[] = [];
  for (const inherited of inheritedElements(prev)) {
    const key = locationKey(inherited);
    const i = pending.findIndex(e => locationKey(e) === key);
    if (i < 0) {
      out.push(inherited);
      continue;
    }
    const [own] = pending.splice(i, 1);
    // Sin tocar (copiado al subir el mismo Excel): queda pendiente de revisar.
    const untouched = !own.photoIds.length && own.createdAt === own.updatedAt;
    out.push(untouched ? inherited : { ...own, originId: inherited.originId });
  }
  return [...out, ...pending];
}

/**
 * Carga el Excel de la ITE anterior (hecha fuera de la app): crea esa inspección,
 * hereda sus daños en la actual y guarda el Excel como referencia y base de trabajo.
 * Devuelve null si el Excel no es un Anexo II reconocible; queda solo como referencia.
 */
export async function importPreviousIte(inspectionId: string, file: File) {
  const buffer = await file.arrayBuffer();
  const parsed = parseRealIteWorkbook(await loadWorkbook(buffer.slice(0)));
  const current = await db.getInspection(inspectionId);
  if (!current) throw new Error("No se encuentra la inspección");

  await db.putExcelFile(current.id, "prev", file.name, buffer);
  if (!parsed.isAnexoII || !parsed.elements.length) return null;

  let prev = current.prevId ? await db.getInspection(current.prevId) : undefined;
  // Una inspección anterior con daños propios no se sobrescribe.
  if (prev?.elements.length) return { year: prev.year, count: prev.elements.length, kept: true };

  if (!prev) {
    const parsedYear = Number(parsed.inspectionDate.slice(0, 4));
    const year = parsedYear && parsedYear < current.year ? parsedYear : current.year - 1;
    const now = Date.now();
    prev = {
      id: nanoid(12),
      projectId: current.projectId,
      year,
      fecha: parsedYear === year ? parsed.inspectionDate : `${year}-01-01`,
      tecnico: "",
      notas: `Importada de ${file.name}`,
      prevId: null,
      elements: [],
      cellEdits: {},
      anchoredPhotos: [],
      createdAt: now,
      updatedAt: now,
    };
  }
  prev.elements = parsed.elements;
  await db.putInspection(prev);
  await db.putExcelFile(prev.id, "work", file.name, buffer.slice(0));
  if (!(await db.getExcelFile(current.id, "work"))) {
    await db.putExcelFile(current.id, "work", file.name, buffer.slice(0));
  }
  await db.putInspection({ ...current, prevId: prev.id, elements: mergeInherited(current.elements, prev) });
  return { year: prev.year, count: parsed.elements.length, kept: false };
}
