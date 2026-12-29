import { PhotoImg, PhotoPicker, forgetPhotoUrl, storePhoto, type NewPhoto } from "@/components/PhotoImg";
import { PhotoLightbox, type ViewerState } from "@/components/PhotoLightbox";
import { Input } from "@/components/ui/input";
import { deletePhoto, listPhotos, putPhoto } from "@/lib/db";
import { elementLocation, type Inspection, type Photo } from "@/lib/types";
import { cn } from "@/lib/utils";
import { Camera } from "lucide-react";
import { useEffect, useMemo, useState } from "react";
import { toast } from "sonner";

interface Props {
  inspection: Inspection;
  update: (fn: (i: Inspection) => Inspection) => void;
  photoRev: number;
  notifyPhotosChanged: () => void;
}

const KINDS = [
  { id: "all", label: "Todas" },
  { id: "dano", label: "De daños" },
  { id: "excel", label: "En Excel" },
  { id: "suelta", label: "Sueltas" },
] as const;

export default function PhotosTab({ inspection, update, photoRev, notifyPhotosChanged }: Props) {
  const [photos, setPhotos] = useState<Photo[] | null>(null);
  const [kind, setKind] = useState<(typeof KINDS)[number]["id"]>("all");
  const [viewer, setViewer] = useState<ViewerState | null>(null);
  const [editingCaption, setEditingCaption] = useState<string | null>(null);

  useEffect(() => {
    listPhotos(inspection.id).then(setPhotos);
  }, [inspection.id, photoRev]);

  const filtered = useMemo(() => (photos ?? []).filter(p => kind === "all" || p.kind === kind), [photos, kind]);
  const elById = useMemo(() => new Map(inspection.elements.map(e => [e.id, e])), [inspection.elements]);

  const addPhotos = async (imgs: NewPhoto[]) => {
    for (const img of imgs) await storePhoto({ inspectionId: inspection.id, img, kind: "suelta" });
    toast.success(imgs.length > 1 ? `${imgs.length} fotos añadidas` : "Foto añadida");
    notifyPhotosChanged();
  };

  const remove = async (p: Photo) => {
    await deletePhoto(p.id);
    forgetPhotoUrl(p.id);
    update(i => ({
      ...i,
      elements: i.elements.map(e => (e.photoIds.includes(p.id) ? { ...e, photoIds: e.photoIds.filter(x => x !== p.id) } : e)),
      anchoredPhotos: i.anchoredPhotos.filter(a => a.photoId !== p.id),
    }));
    notifyPhotosChanged();
    toast("Foto eliminada");
  };

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-3 border border-border bg-card p-3">
        <div className="flex flex-wrap gap-1">
          {KINDS.map(k => {
            const n = k.id === "all" ? photos?.length ?? 0 : photos?.filter(p => p.kind === k.id).length ?? 0;
            return (
              <button
                key={k.id}
                onClick={() => setKind(k.id)}
                className={cn("border px-2.5 py-1 text-sm transition-colors", kind === k.id ? "border-primary bg-primary/10 font-semibold text-primary" : "border-transparent text-muted-foreground hover:text-foreground")}
              >
                {k.label} <span className="font-mono text-xs">{n}</span>
              </button>
            );
          })}
        </div>
        <PhotoPicker onPhotos={addPhotos} compact label="Añadir sueltas" />
      </div>

      {photos && filtered.length === 0 && (
        <div className="paper-grid border border-dashed border-input bg-card/60 p-8 text-center">
          <Camera className="mx-auto h-8 w-8 text-primary" />
          <h3 className="mt-3 font-semibold">No hay fotos {kind === "all" ? "todavía" : "de este tipo"}</h3>
          <p className="mx-auto mt-1 max-w-md text-sm text-muted-foreground">
            Las fotos se pueden añadir desde cada daño (Toma de datos) o anclarlas a una celda del Excel. Aquí también puedes añadirlas sueltas; todas
            acaban en la hoja «ITE Fotografías» del Excel exportado.
          </p>
        </div>
      )}

      <div className="grid grid-cols-2 gap-3 sm:grid-cols-3 lg:grid-cols-4 xl:grid-cols-5">
        {filtered.map((p, i) => {
          const el = p.elementId ? elById.get(p.elementId) : null;
          return (
            <figure key={p.id} className="group overflow-hidden border border-border bg-card">
              <button className="block w-full overflow-hidden bg-muted" onClick={() => setViewer({ ids: filtered.map(x => x.id), index: i })}>
                <PhotoImg photoId={p.id} className="aspect-[4/3] w-full transition-transform group-hover:scale-[1.02]" />
              </button>
              <figcaption className="space-y-1 p-2.5">
                <div className="mono-label flex items-center justify-between text-[10px] text-muted-foreground">
                  <span>{p.kind === "dano" ? "Daño" : p.kind === "excel" ? "Excel" : "Suelta"}</span>
                  <span>{new Date(p.takenAt).toLocaleString("es-ES", { dateStyle: "short", timeStyle: "short" })}</span>
                </div>
                {el && <div className="truncate text-xs font-medium">{elementLocation(el)} · {el.dano}</div>}
                {editingCaption === p.id ? (
                  <Input
                    autoFocus
                    defaultValue={p.caption}
                    className="h-7 text-xs"
                    onBlur={async e => {
                      const caption = e.target.value;
                      setEditingCaption(null);
                      if (caption !== p.caption) {
                        await putPhoto({ ...p, caption });
                        setPhotos(list => list?.map(x => (x.id === p.id ? { ...x, caption } : x)) ?? null);
                      }
                    }}
                    onKeyDown={e => {
                      if (e.key === "Enter") (e.target as HTMLInputElement).blur();
                      if (e.key === "Escape") setEditingCaption(null);
                    }}
                  />
                ) : (
                  <button className="block w-full truncate text-left text-xs text-muted-foreground hover:text-foreground" onClick={() => setEditingCaption(p.id)}>
                    {p.caption || "Añadir descripción…"}
                  </button>
                )}
              </figcaption>
            </figure>
          );
        })}
      </div>

      <PhotoLightbox viewer={viewer} onChange={setViewer} elements={inspection.elements} onDelete={remove} />
    </div>
  );
}
