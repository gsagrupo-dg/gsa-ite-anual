import { openDB, type DBSchema, type IDBPDatabase } from "idb";
import type { Inspection, Photo, Project, StoredFile, FileRole } from "./types";

interface IteSchema extends DBSchema {
  projects: { key: string; value: Project };
  inspections: {
    key: string;
    value: Inspection;
    indexes: { byProject: string };
  };
  photos: {
    key: string;
    value: Photo;
    indexes: { byInspection: string };
  };
  files: { key: string; value: StoredFile };
}

let dbPromise: Promise<IDBPDatabase<IteSchema>> | null = null;

function db() {
  if (!dbPromise) {
    dbPromise = openDB<IteSchema>("gsa-ite-anual", 1, {
      upgrade(d) {
        d.createObjectStore("projects", { keyPath: "id" });
        const insp = d.createObjectStore("inspections", { keyPath: "id" });
        insp.createIndex("byProject", "projectId");
        const ph = d.createObjectStore("photos", { keyPath: "id" });
        ph.createIndex("byInspection", "inspectionId");
        d.createObjectStore("files", { keyPath: "key" });
      },
    });
  }
  return dbPromise;
}

/* ---------- Proyectos ---------- */

export async function listProjects(): Promise<Project[]> {
  const all = await (await db()).getAll("projects");
  return all.sort((a, b) => b.updatedAt - a.updatedAt);
}

export async function getProject(id: string) {
  return (await db()).get("projects", id);
}

export async function putProject(p: Project) {
  await (await db()).put("projects", p);
}

export async function touchProject(id: string) {
  const d = await db();
  const p = await d.get("projects", id);
  if (p) {
    p.updatedAt = Date.now();
    await d.put("projects", p);
  }
}

export async function deleteProjectCascade(id: string) {
  const d = await db();
  const insps = await d.getAllFromIndex("inspections", "byProject", id);
  for (const insp of insps) {
    await deleteInspectionCascade(insp.id);
  }
  await d.delete("projects", id);
}

/* ---------- Inspecciones ---------- */

export async function listInspections(projectId: string): Promise<Inspection[]> {
  const all = await (await db()).getAllFromIndex("inspections", "byProject", projectId);
  return all.sort((a, b) => b.year - a.year);
}

export async function getAllInspections(): Promise<Inspection[]> {
  return (await db()).getAll("inspections");
}

export async function getInspection(id: string) {
  return (await db()).get("inspections", id);
}

export async function putInspection(insp: Inspection) {
  insp.updatedAt = Date.now();
  await (await db()).put("inspections", insp);
}

export async function deleteInspectionCascade(id: string) {
  const d = await db();
  const tx = d.transaction(["inspections", "photos", "files"], "readwrite");
  await tx.objectStore("inspections").delete(id);
  const photos = await tx.objectStore("photos").index("byInspection").getAllKeys(id);
  for (const pid of photos) await tx.objectStore("photos").delete(pid);
  await tx.objectStore("files").delete(fileKey(id, "work"));
  await tx.objectStore("files").delete(fileKey(id, "prev"));
  await tx.objectStore("files").delete(fileKey(id, "notes"));
  await tx.done;
}

/* ---------- Ficheros Excel ---------- */

export function fileKey(inspectionId: string, role: FileRole) {
  return `${inspectionId}:${role}`;
}

export async function putExcelFile(inspectionId: string, role: FileRole, name: string, buffer: ArrayBuffer) {
  const file: StoredFile = {
    key: fileKey(inspectionId, role),
    inspectionId,
    role,
    name,
    size: buffer.byteLength,
    savedAt: Date.now(),
    buffer,
  };
  await (await db()).put("files", file);
  return file;
}

export async function getExcelFile(inspectionId: string, role: FileRole) {
  return (await db()).get("files", fileKey(inspectionId, role));
}

export async function deleteExcelFile(inspectionId: string, role: FileRole) {
  await (await db()).delete("files", fileKey(inspectionId, role));
}

/* ---------- Fotos ---------- */

export async function putPhoto(p: Photo) {
  await (await db()).put("photos", p);
}

export async function getPhoto(id: string) {
  return (await db()).get("photos", id);
}

export async function deletePhoto(id: string) {
  await (await db()).delete("photos", id);
}

export async function listPhotos(inspectionId: string): Promise<Photo[]> {
  const all = await (await db()).getAllFromIndex("photos", "byInspection", inspectionId);
  return all.sort((a, b) => a.takenAt - b.takenAt);
}

export async function countPhotos(inspectionId: string) {
  return (await db()).countFromIndex("photos", "byInspection", inspectionId);
}
