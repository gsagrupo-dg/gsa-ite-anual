import { Dialog, DialogContent, DialogTitle } from "@/components/ui/dialog";
import { getPhoto } from "@/lib/db";
import { elementLocation, type InspectionElement, type Photo } from "@/lib/types";
import { ChevronLeft, ChevronRight, Trash2 } from "lucide-react";
import { useEffect, useState } from "react";
import { PhotoImg, forgetPhotoUrl } from "./PhotoImg";

export interface ViewerState {
  ids: string[];
  index: number;
}

export function PhotoLightbox({
  viewer,
  onChange,
  onDelete,
  elements,
}: {
  viewer: ViewerState | null;
  onChange: (v: ViewerState | null) => void;
  onDelete?: (photo: Photo) => void;
  elements?: InspectionElement[];
}) {
  const [photo, setPhoto] = useState<Photo | null>(null);
  const id = viewer?.ids[viewer.index];

  useEffect(() => {
    let alive = true;
    if (!id) {
      setPhoto(null);
      return;
    }
    getPhoto(id).then(p => {
      if (alive) setPhoto(p ?? null);
    });
    return () => {
      alive = false;
    };
  }, [id]);

  useEffect(() => {
    if (!viewer) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "ArrowRight") onChange({ ...viewer, index: (viewer.index + 1) % viewer.ids.length });
      if (e.key === "ArrowLeft") onChange({ ...viewer, index: (viewer.index - 1 + viewer.ids.length) % viewer.ids.length });
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [viewer, onChange]);

  const el = photo?.elementId ? elements?.find(e => e.id === photo.elementId) : undefined;
  const taken = photo ? new Date(photo.takenAt) : null;

  return (
    <Dialog open={!!viewer} onOpenChange={open => !open && onChange(null)}>
      <DialogContent className="max-w-4xl gap-0 border-border bg-[#14171b] p-0 text-white sm:max-w-4xl">
        <DialogTitle className="sr-only">Fotografía de inspección</DialogTitle>
        {id && (
          <>
            <div className="relative flex min-h-[40vh] items-center justify-center bg-black">
              <PhotoImg photoId={id} className="max-h-[72vh] w-auto max-w-full object-contain" alt={photo?.caption ?? "Foto"} />
              {viewer && viewer.ids.length > 1 && (
                <>
                  <button
                    className="absolute left-2 top-1/2 -translate-y-1/2 bg-black/50 p-2 hover:bg-primary"
                    onClick={() => onChange({ ...viewer, index: (viewer.index - 1 + viewer.ids.length) % viewer.ids.length })}
                    aria-label="Anterior"
                  >
                    <ChevronLeft className="h-5 w-5" />
                  </button>
                  <button
                    className="absolute right-2 top-1/2 -translate-y-1/2 bg-black/50 p-2 hover:bg-primary"
                    onClick={() => onChange({ ...viewer, index: (viewer.index + 1) % viewer.ids.length })}
                    aria-label="Siguiente"
                  >
                    <ChevronRight className="h-5 w-5" />
                  </button>
                </>
              )}
            </div>
            <div className="flex items-start justify-between gap-4 p-4">
              <div className="min-w-0">
                <div className="mono-label text-white/50">
                  Foto {viewer ? viewer.index + 1 : 1} / {viewer?.ids.length ?? 1}
                  {taken && ` · ${taken.toLocaleDateString("es-ES")} ${taken.toLocaleTimeString("es-ES", { hour: "2-digit", minute: "2-digit" })}`}
                </div>
                {el && (
                  <div className="mt-1 text-sm text-white/80">
                    {elementLocation(el)} — {el.componente} · {el.dano}
                  </div>
                )}
                <div className="mt-1 truncate text-sm text-white/70">{photo?.caption || "Sin descripción"}</div>
              </div>
              {onDelete && photo && (
                <button
                  className="inline-flex shrink-0 items-center gap-1.5 border border-white/20 px-2.5 py-1.5 text-xs text-white/80 hover:border-[#C62828] hover:text-white"
                  onClick={() => {
                    onDelete(photo);
                    forgetPhotoUrl(photo.id);
                  }}
                >
                  <Trash2 className="h-3.5 w-3.5" /> Eliminar
                </button>
              )}
            </div>
          </>
        )}
      </DialogContent>
    </Dialog>
  );
}
