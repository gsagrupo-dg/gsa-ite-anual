import { cn } from "@/lib/utils";
import { getPhoto, putPhoto } from "@/lib/db";
import { compressImage } from "@/lib/images";
import { captureTime } from "@/lib/photo-time";
import type { Photo } from "@/lib/types";
import { ImageOff, Camera } from "lucide-react";
import { useEffect, useRef, useState, type ChangeEvent } from "react";
import { nanoid } from "nanoid";

const urlCache = new Map<string, string>();
const pending = new Map<string, Promise<string | null>>();

export async function getPhotoUrl(id: string): Promise<string | null> {
  const cached = urlCache.get(id);
  if (cached) return cached;
  const p = pending.get(id);
  if (p) return p;
  const promise = getPhoto(id).then(photo => {
    if (!photo) return null;
    const url = URL.createObjectURL(photo.blob);
    urlCache.set(id, url);
    return url;
  }).finally(() => pending.delete(id));
  pending.set(id, promise);
  return promise;
}

export function forgetPhotoUrl(id: string) {
  const url = urlCache.get(id);
  if (url) URL.revokeObjectURL(url);
  urlCache.delete(id);
}

export function PhotoImg({ photoId, className, alt }: { photoId: string; className?: string; alt?: string }) {
  const [url, setUrl] = useState<string | null>(() => urlCache.get(photoId) ?? null);
  const [failed, setFailed] = useState(false);
  useEffect(() => {
    let alive = true;
    if (!urlCache.has(photoId)) {
      setUrl(null);
      getPhotoUrl(photoId).then(u => {
        if (!alive) return;
        setUrl(u);
        if (!u) setFailed(true);
      });
    }
    return () => {
      alive = false;
    };
  }, [photoId]);
  if (failed) {
    return (
      <div className={cn("flex items-center justify-center bg-muted text-muted-foreground", className)}>
        <ImageOff className="h-4 w-4" />
      </div>
    );
  }
  if (!url) return <div className={cn("animate-pulse bg-muted", className)} />;
  return <img src={url} alt={alt ?? ""} className={cn("object-cover", className)} loading="lazy" />;
}

export interface NewPhoto {
  blob: Blob;
  width: number;
  height: number;
  /** Hora de captura de la foto original. */
  takenAt?: number;
  name?: string;
}

/** Botones para hacer una foto con la cámara del móvil o elegir de la galería. */
export function PhotoPicker({
  onPhotos,
  label = "Añadir fotos",
  compact,
}: {
  onPhotos: (photos: NewPhoto[]) => void | Promise<void>;
  label?: string;
  compact?: boolean;
}) {
  const cameraRef = useRef<HTMLInputElement>(null);
  const galleryRef = useRef<HTMLInputElement>(null);
  const [busy, setBusy] = useState(false);

  const handle = async (e: ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    e.target.value = "";
    if (!files.length) return;
    setBusy(true);
    try {
      const out: NewPhoto[] = [];
      for (const f of files) {
        const c = await compressImage(f);
        // La compresión elimina el EXIF: la hora se lee del original.
        out.push({ ...c, takenAt: await captureTime(f), name: f.name });
      }
      await onPhotos(out);
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="flex flex-wrap gap-2">
      <input ref={cameraRef} type="file" accept="image/*" capture="environment" className="hidden" onChange={handle} />
      <input ref={galleryRef} type="file" accept="image/*" multiple className="hidden" onChange={handle} />
      <button
        type="button"
        disabled={busy}
        onClick={() => cameraRef.current?.click()}
        className={cn(
          "inline-flex items-center gap-2 border border-primary bg-primary px-3 font-medium text-primary-foreground transition-colors hover:bg-primary/90 disabled:opacity-60",
          compact ? "h-9 text-sm" : "h-10",
        )}
      >
        <Camera className="h-4 w-4" />
        {busy ? "Procesando…" : "Hacer foto"}
      </button>
      <button
        type="button"
        disabled={busy}
        onClick={() => galleryRef.current?.click()}
        className={cn(
          "inline-flex items-center gap-2 border border-input bg-card px-3 font-medium transition-colors hover:border-foreground/40 disabled:opacity-60",
          compact ? "h-9 text-sm" : "h-10",
        )}
      >
        {busy ? "…" : label === "Añadir fotos" ? "Galería" : label}
      </button>
    </div>
  );
}

export async function storePhoto(opts: {
  inspectionId: string;
  img: NewPhoto;
  caption?: string;
  elementId?: string | null;
  kind: Photo["kind"];
}): Promise<Photo> {
  const photo: Photo = {
    id: nanoid(12),
    inspectionId: opts.inspectionId,
    blob: opts.img.blob,
    width: opts.img.width,
    height: opts.img.height,
    caption: opts.caption ?? "",
    elementId: opts.elementId ?? null,
    kind: opts.kind,
    takenAt: opts.img.takenAt ?? Date.now(),
    name: opts.img.name,
  };
  await putPhoto(photo);
  return photo;
}
