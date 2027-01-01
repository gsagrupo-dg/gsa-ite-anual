/** Hora de captura de las fotos y búsqueda por la hora apuntada en campo. */

/** Lee DateTimeOriginal (o DateTime) del EXIF de un JPEG. */
export function exifDate(buffer: ArrayBuffer): number | null {
  try {
    const v = new DataView(buffer);
    if (v.getUint16(0) !== 0xffd8) return null;
    let pos = 2;
    while (pos + 4 <= v.byteLength) {
      const marker = v.getUint16(pos);
      const size = v.getUint16(pos + 2);
      if ((marker & 0xff00) !== 0xff00 || marker === 0xffda) return null;
      // 0x45786966 = "Exif"
      if (marker === 0xffe1 && v.getUint32(pos + 4) === 0x45786966) return readTiff(v, pos + 10);
      pos += 2 + size;
    }
  } catch {
    /* EXIF truncado o dañado */
  }
  return null;
}

function readTiff(v: DataView, tiff: number): number | null {
  const le = v.getUint16(tiff) === 0x4949;
  const u16 = (o: number) => v.getUint16(o, le);
  const u32 = (o: number) => v.getUint32(o, le);
  const find = (ifd: number, tag: number) => {
    const n = u16(ifd);
    for (let i = 0; i < n; i++) {
      const entry = ifd + 2 + i * 12;
      if (u16(entry) === tag) return entry;
    }
    return null;
  };
  const date = (entry: number | null) => {
    if (entry === null) return null;
    const start = tiff + u32(entry + 8);
    let s = "";
    for (let i = 0; i < 19; i++) s += String.fromCharCode(v.getUint8(start + i));
    const m = /^(\d{4}):(\d\d):(\d\d) (\d\d):(\d\d):(\d\d)$/.exec(s);
    if (!m || m[1] === "0000") return null;
    return new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +m[6]).getTime();
  };
  const ifd0 = tiff + u32(tiff + 4);
  const sub = find(ifd0, 0x8769);
  const original = sub === null ? null : date(find(tiff + u32(sub + 8), 0x9003));
  return original ?? date(find(ifd0, 0x0132));
}

export async function captureTime(file: File): Promise<number> {
  const head = await file.slice(0, 256 * 1024).arrayBuffer();
  return exifDate(head) ?? (file.lastModified || Date.now());
}

/** Fotos tomadas a alguna de las horas escritas ("10:32, 10.45"), con ±1 minuto. */
export function photosAtTimes<T extends { takenAt: number }>(photos: T[], text: string): T[] {
  const wanted = Array.from(text.matchAll(/(\d{1,2})[:.h](\d{2})/g), m => +m[1] * 60 + +m[2]);
  return photos.filter(p => {
    const d = new Date(p.takenAt);
    const minutes = d.getHours() * 60 + d.getMinutes();
    return wanted.some(w => Math.abs(w - minutes) <= 1);
  });
}

/**
 * Fotos apuntadas por número ("F:0292", "0297/98/99/0303") o por hora ("10:32").
 * Un "/98" tras "0297" significa 0298.
 */
export function findPhotos<T extends { takenAt: number; name?: string }>(photos: T[], text: string): T[] {
  if (/\d{1,2}[:.h]\d{2}/.test(text)) return photosAtTimes(photos, text);
  const wanted: string[] = [];
  for (const n of text.match(/\d+/g) ?? []) {
    const last = wanted[wanted.length - 1];
    wanted.push(last && n.length < last.length ? last.slice(0, last.length - n.length) + n : n.padStart(4, "0"));
  }
  return photos.filter(p => {
    const digits = /(\d+)\D*\.[a-z]+$/i.exec(p.name ?? "")?.[1];
    return digits !== undefined && wanted.includes(digits.padStart(4, "0"));
  });
}
