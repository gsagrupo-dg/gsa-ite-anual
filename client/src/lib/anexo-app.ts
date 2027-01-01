/** Une los datos guardados en el navegador con el generador del Anexo II. */
import { buildAnexo, type AnexoModel, type Img, type ShelfInput } from "./anexo";
import { listPhotos } from "./db";
import { compressImage, downloadBlob, safeFilename } from "./images";
import type { AnexoShelf, Inspection, InspectionElement, Photo, Project, StoredFile } from "./types";

export interface TemplateShelf {
  sheet: string;
  cells: Record<string, string>;
}

export function shelfCells(shelf: AnexoShelf, template: TemplateShelf[]) {
  return { ...template.find(t => t.sheet === shelf.sheet)?.cells, ...shelf.cells };
}

/** Reparte los daños por estantería: por su hoja y, si no, por zona y número. */
export function groupByShelf(elements: InspectionElement[], shelves: AnexoShelf[], template: TemplateShelf[]) {
  const norm = (s: string | undefined) => (s ?? "").trim().toLowerCase();
  const groups = new Map<string, InspectionElement[]>(shelves.map(s => [s.id, []]));
  const loose: InspectionElement[] = [];
  for (const e of elements) {
    const shelf =
      shelves.find(s => e.anexo?.hoja === (s.sheet ?? s.id)) ??
      shelves.find(s => {
        const c = shelfCells(s, template);
        return norm(c.C8) === norm(e.zona) && norm(c.C9) === norm(e.estanteria);
      });
    if (shelf) groups.get(shelf.id)!.push(e);
    else loose.push(e);
  }
  return { groups, loose };
}

async function toImg(photo: Photo): Promise<Img> {
  const { blob, width, height } = await compressImage(photo.blob, 1400, 0.8);
  return { bytes: new Uint8Array(await blob.arrayBuffer()), width, height };
}

/** Aplica el giro y recorte que Excel hacía sobre una foto antigua, para el PDF. */
async function upright(img: Img | null): Promise<Img | null> {
  if (!img || (!img.rot && !img.crop)) return img;
  const bmp = await createImageBitmap(new Blob([img.bytes as BlobPart]));
  const c = img.crop ?? { l: 0, t: 0, r: 0, b: 0 };
  const sw = bmp.width * (1 - c.l - c.r);
  const sh = bmp.height * (1 - c.t - c.b);
  const turned = Math.round((img.rot ?? 0) / 90) % 2 !== 0;
  const canvas = document.createElement("canvas");
  canvas.width = Math.round(turned ? sh : sw);
  canvas.height = Math.round(turned ? sw : sh);
  const ctx = canvas.getContext("2d")!;
  ctx.translate(canvas.width / 2, canvas.height / 2);
  ctx.rotate(((img.rot ?? 0) * Math.PI) / 180);
  ctx.drawImage(bmp, bmp.width * c.l, bmp.height * c.t, sw, sh, -sw / 2, -sh / 2, sw, sh);
  const blob = await new Promise<Blob>((ok, ko) => canvas.toBlob(b => (b ? ok(b) : ko(new Error("Imagen no válida"))), "image/jpeg", 0.85));
  return { bytes: new Uint8Array(await blob.arrayBuffer()), width: canvas.width, height: canvas.height };
}

async function uprightModel(model: AnexoModel): Promise<AnexoModel> {
  return {
    ...model,
    cover: await upright(model.cover),
    clientLogo: await upright(model.clientLogo),
    stamp: await upright(model.stamp),
    shelves: await Promise.all(model.shelves.map(async s => ({ ...s, general: await upright(s.general) }))),
  };
}

export async function generateAnexo(args: {
  project: Project;
  inspection: Inspection;
  template: StoredFile;
  shelves: TemplateShelf[];
  format: "xlsx" | "pdf";
}) {
  const { project, inspection, template, format } = args;
  const data = inspection.anexo ?? { shelves: [] };
  const photos = new Map((await listPhotos(inspection.id)).map(p => [p.id, p]));
  const img = async (id: string | null | undefined) => {
    const photo = id ? photos.get(id) : undefined;
    return photo ? toImg(photo) : null;
  };
  const { groups } = groupByShelf(inspection.elements, data.shelves, args.shelves);
  const shelves: ShelfInput[] = [];
  for (const shelf of data.shelves) {
    const rows: ShelfInput["rows"] = [];
    for (const element of groups.get(shelf.id) ?? []) {
      const own: Img[] = [];
      for (const id of element.photoIds) {
        const i = await img(id);
        if (i) own.push(i);
      }
      rows.push({ element, photos: own });
    }
    shelves.push({ sheet: shelf.sheet, cells: shelf.cells, general: await img(shelf.generalPhotoId), rows });
  }
  const { xlsx, model } = await buildAnexo({
    template: template.buffer.slice(0),
    informe: data.informe,
    fecha: inspection.fecha,
    cover: await img(data.coverPhotoId),
    shelves,
    cellEdits: inspection.cellEdits,
  });
  const name = safeFilename(`ANEXO II RESULTADOS ITE ${project.cliente} ${project.centro} ${inspection.year}`);
  if (format === "xlsx") {
    downloadBlob(new Blob([xlsx as BlobPart], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), `${name}.xlsx`);
  } else {
    const { anexoPdf } = await import("./anexo-pdf");
    downloadBlob(new Blob([anexoPdf(await uprightModel(model)) as BlobPart], { type: "application/pdf" }), `${name}.pdf`);
  }
}
