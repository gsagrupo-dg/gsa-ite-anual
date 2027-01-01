import { describe, expect, it } from "vitest";
import { compareInspections } from "./compare";
import { exifDate, findPhotos, photosAtTimes } from "./photo-time";
import { mergeInherited } from "./previous";
import type { Inspection, InspectionElement } from "./types";

const el = (id: string, estanteria: string, extra: Partial<InspectionElement> = {}): InspectionElement => ({
  id, zona: "A", estanteria, nivel: "1", ubicacion: "", componente: "Larguero", dano: "Abolladura",
  severidad: "amarillo", accion: "", observaciones: "", estado: "abierto", originId: null, photoIds: [],
  createdAt: 1, updatedAt: 1, ...extra,
});
const insp = (elements: InspectionElement[]) => ({ elements }) as Inspection;

describe("ITE anterior importada", () => {
  const prev = insp([el("p1", "1"), el("p2", "2")]);

  it("hereda, conserva lo trabajado y distingue los nuevos", () => {
    const worked = el("c2", "2", { photoIds: ["f"] });
    const merged = mergeInherited([el("c1", "1"), worked, el("c3", "3")], prev);
    expect(merged.map(e => [e.estanteria, e.originId, e.estado])).toEqual([
      ["1", "p1", "por_revisar"],
      ["2", "p2", "abierto"],
      ["3", null, "abierto"],
    ]);
    expect(compareInspections(prev, insp(merged)).map(c => c.type).sort()).toEqual(["nuevo", "persistente", "por_revisar"]);
  });

  it("lee la hora EXIF y encuentra la foto por la hora apuntada", () => {
    const b = new DataView(new ArrayBuffer(60));
    b.setUint16(0, 0xffd8); b.setUint16(2, 0xffe1); b.setUint16(4, 56); b.setUint32(6, 0x45786966);
    const tiff = 12;
    b.setUint16(tiff, 0x4d4d); b.setUint32(tiff + 4, 8);
    b.setUint16(tiff + 8, 1); b.setUint16(tiff + 10, 0x0132); b.setUint32(tiff + 18, 26);
    Array.from("2026:12:29 10:32:05").forEach((c, i) => b.setUint8(tiff + 26 + i, c.charCodeAt(0)));
    const takenAt = exifDate(b.buffer)!;
    expect(new Date(takenAt).getMinutes()).toBe(32);
    expect(photosAtTimes([{ takenAt }], "10.33")).toHaveLength(1);
    expect(photosAtTimes([{ takenAt }], "11:32")).toHaveLength(0);
  });

  it("busca las fotos por el número apuntado", () => {
    const photos = [297, 298, 300, 303].map(n => ({ takenAt: 0, name: `IMG_0${n}.JPG` }));
    expect(findPhotos(photos, "F:0297/98/99/0303").map(p => p.name)).toEqual(["IMG_0297.JPG", "IMG_0298.JPG", "IMG_0303.JPG"]);
  });
});
