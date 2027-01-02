import { nanoid } from "nanoid";
import * as db from "./db";
import { blobToDataUrl, dataUrlToBlob } from "./images";
import { NORMAS_DEFAULT, type Inspection, type InspectionElement, type Project, type ProjectBundle } from "./types";

export function todayIso() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

export async function createProject(data: Partial<Project>): Promise<Project> {
  const now = Date.now();
  const project: Project = {
    id: nanoid(10),
    cliente: data.cliente?.trim() || "Cliente",
    centro: data.centro?.trim() || "Centro",
    direccion: data.direccion?.trim() ?? "",
    tecnico: data.tecnico?.trim() ?? "",
    normas: data.normas?.trim() || NORMAS_DEFAULT,
    createdAt: now,
    updatedAt: now,
  };
  await db.putProject(project);
  return project;
}

export async function updateProject(project: Project, data: Partial<Project>) {
  const next: Project = {
    ...project,
    ...data,
    cliente: (data.cliente ?? project.cliente).trim() || project.cliente,
    centro: (data.centro ?? project.centro).trim() || project.centro,
    normas: (data.normas ?? project.normas).trim() || NORMAS_DEFAULT,
    updatedAt: Date.now(),
  };
  await db.putProject(next);
  return next;
}

export function inheritedElements(prev: Inspection | null): InspectionElement[] {
  if (!prev) return [];
  const now = Date.now();
  return prev.elements
    .filter(e => e.estado === "abierto" || e.estado === "por_revisar")
    .map(({ anexo: { leido: _l, ambarMantenido: _a, ...anexo } = {}, ...e }) => ({
      ...e,
      anexo,
      id: nanoid(12),
      originId: e.id,
      estado: "por_revisar" as const,
      photoIds: [],
      createdAt: now,
      updatedAt: now,
    }));
}

/**
 * Crea la inspección del año. Si hay una anterior, hereda sus daños pendientes
 * y usa su Excel como base de trabajo y como referencia para la comparación.
 */
export async function createInspection(args: {
  project: Project;
  year: number;
  fecha: string;
  tecnico: string;
  prev: Inspection | null;
}): Promise<Inspection> {
  const { project, year, fecha, tecnico, prev } = args;
  const now = Date.now();
  const insp: Inspection = {
    id: nanoid(12),
    projectId: project.id,
    year,
    fecha,
    tecnico: tecnico || project.tecnico,
    notas: "",
    prevId: prev?.id ?? null,
    elements: inheritedElements(prev),
    cellEdits: {},
    anchoredPhotos: [],
    createdAt: now,
    updatedAt: now,
  };
  if (prev) {
    const prevWork = await db.getExcelFile(prev.id, "work");
    if (prevWork) {
      const copy = prevWork.buffer.slice(0);
      await db.putExcelFile(insp.id, "work", prevWork.name, copy);
      await db.putExcelFile(insp.id, "prev", prevWork.name, copy.slice(0));
    }
  }
  await db.putInspection(insp);
  await db.touchProject(project.id);
  return insp;
}

export async function setWorkExcel(inspectionId: string, file: File) {
  const buffer = await file.arrayBuffer();
  const stored = await db.putExcelFile(inspectionId, "work", file.name, buffer);
  return stored;
}

export async function setPrevExcel(inspectionId: string, file: File) {
  const buffer = await file.arrayBuffer();
  return db.putExcelFile(inspectionId, "prev", file.name, buffer);
}

/* ---------- Exportar / importar proyecto ---------- */

export async function exportProjectBundle(project: Project): Promise<ProjectBundle> {
  const inspections = await db.listInspections(project.id);
  const files: ProjectBundle["files"] = [];
  const photos: ProjectBundle["photos"] = [];
  for (const insp of inspections) {
    for (const role of ["work", "prev", "notes"] as const) {
      const f = await db.getExcelFile(insp.id, role);
      if (f) files.push({ inspectionId: insp.id, role, name: f.name, buffer: await blobToDataUrl(new Blob([f.buffer])) });
    }
    const inspPhotos = await db.listPhotos(insp.id);
    for (const p of inspPhotos) {
      photos.push({
        id: p.id,
        inspectionId: p.inspectionId,
        caption: p.caption,
        elementId: p.elementId,
        kind: p.kind,
        takenAt: p.takenAt,
        name: p.name,
        dataUrl: await blobToDataUrl(p.blob),
      });
    }
  }
  return { format: "gsa-ite-project", version: 1, exportedAt: Date.now(), project, inspections, files, photos };
}

export async function importProjectBundle(bundle: ProjectBundle): Promise<Project> {
  if (bundle?.format !== "gsa-ite-project" || !bundle.project) {
    throw new Error("El archivo no es un proyecto exportado por GSA ITE Anual.");
  }
  const now = Date.now();
  const project: Project = {
    ...bundle.project,
    id: nanoid(10),
    updatedAt: now,
  };
  await db.putProject(project);
  const idMap = new Map<string, string>();
  const remapped: Inspection[] = [];
  for (const insp of bundle.inspections) {
    const newId = nanoid(12);
    idMap.set(insp.id, newId);
    remapped.push({
      ...insp,
      id: newId,
      projectId: project.id,
      prevId: insp.prevId ? idMap.get(insp.prevId) ?? null : null,
      updatedAt: now,
    });
  }
  for (const insp of remapped) {
    await db.putInspection(insp);
  }
  for (const f of bundle.files) {
    const newId = idMap.get(f.inspectionId);
    if (!newId) continue;
    const blob = dataUrlToBlob(f.buffer);
    await db.putExcelFile(newId, f.role, f.name, await blob.arrayBuffer());
  }
  for (const p of bundle.photos) {
    const newId = idMap.get(p.inspectionId);
    if (!newId) continue;
    const blob = dataUrlToBlob(p.dataUrl);
    const size = await imageSize(blob);
    await db.putPhoto({
      id: p.id,
      inspectionId: newId,
      caption: p.caption,
      elementId: p.elementId,
      kind: p.kind,
      takenAt: p.takenAt,
      name: p.name,
      blob,
      width: size.width,
      height: size.height,
    });
  }
  return project;
}

async function imageSize(blob: Blob): Promise<{ width: number; height: number }> {
  try {
    const bmp = await createImageBitmap(blob);
    return { width: bmp.width, height: bmp.height };
  } catch {
    return { width: 1200, height: 900 };
  }
}
