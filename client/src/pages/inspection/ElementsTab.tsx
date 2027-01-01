import { PhotoImg, PhotoPicker, storePhoto, type NewPhoto } from "@/components/PhotoImg";
import { PhotoLightbox, type ViewerState } from "@/components/PhotoLightbox";
import { ChangeChip, Kpi, SeverityChip } from "@/components/ui-bits";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "@/components/ui/select";
import { Sheet, SheetContent, SheetDescription, SheetHeader, SheetTitle } from "@/components/ui/sheet";
import { Textarea } from "@/components/ui/textarea";
import { AlertDialog, AlertDialogAction, AlertDialogCancel, AlertDialogContent, AlertDialogDescription, AlertDialogFooter, AlertDialogHeader, AlertDialogTitle } from "@/components/ui/alert-dialog";
import { compareInspections } from "@/lib/compare";
import { deletePhoto, listPhotos, putPhoto } from "@/lib/db";
import { findPhotos } from "@/lib/photo-time";
import { forgetPhotoUrl } from "@/components/PhotoImg";
import {
  ACTIONS,
  COMPONENTS,
  DEFECTS,
  SEVERITIES,
  SEVERITY_ORDER,
  STATUSES,
  severityInfo,
  severityRank,
  type ChangeType,
  type ElementStatus,
  type Inspection,
  type InspectionElement,
  type Severity,
} from "@/lib/types";
import { cn } from "@/lib/utils";
import { ArrowLeftRight, Copy, Pencil, Plus, Search, Trash2 } from "lucide-react";
import { useMemo, useState } from "react";
import { toast } from "sonner";
import { nanoid } from "nanoid";

interface Props {
  inspection: Inspection;
  prev: Inspection | null;
  update: (fn: (i: Inspection) => Inspection) => void;
  notifyPhotosChanged: () => void;
}

type FormState = Omit<InspectionElement, "id" | "createdAt" | "updatedAt" | "photoIds" | "originId">;

const EMPTY_FORM: FormState = {
  zona: "",
  estanteria: "",
  nivel: "",
  ubicacion: "",
  componente: "",
  dano: "",
  severidad: "amarillo",
  accion: "",
  observaciones: "",
  estado: "abierto",
};

export default function ElementsTab({ inspection, prev, update, notifyPhotosChanged }: Props) {
  const [q, setQ] = useState("");
  const [fZona, setFZona] = useState<string>("all");
  const [fSeverity, setFSeverity] = useState<Severity | null>(null);
  const [fStatus, setFStatus] = useState<string>("all");
  const [editor, setEditor] = useState<{ element: InspectionElement | null; preset?: Partial<FormState> } | null>(null);
  const [viewer, setViewer] = useState<ViewerState | null>(null);
  const [toDelete, setToDelete] = useState<InspectionElement | null>(null);

  const comparisons = useMemo(() => (prev ? compareInspections(prev, inspection) : null), [prev, inspection]);
  const changeOf = useMemo(() => {
    const m = new Map<string, ChangeType>();
    comparisons?.forEach(c => c.current && m.set(c.current.id, c.type));
    return m;
  }, [comparisons]);
  const prevById = useMemo(() => new Map(prev?.elements.map(e => [e.id, e]) ?? []), [prev]);

  const isActive = (e: InspectionElement) => e.estado === "abierto" || e.estado === "por_revisar";
  const active = inspection.elements.filter(isActive);
  const bySeverity = (s: Severity) => active.filter(e => e.severidad === s).length;
  const porRevisar = inspection.elements.filter(e => e.estado === "por_revisar").length;
  const reparados = inspection.elements.filter(e => e.estado === "reparado" || e.estado === "ok").length;

  const zonas = useMemo(
    () => Array.from(new Set([...inspection.elements.map(e => e.zona), ...(prev?.elements.map(e => e.zona) ?? [])].map(z => z.trim()).filter(Boolean))).sort((a, b) => a.localeCompare(b, "es", { numeric: true })),
    [inspection.elements, prev],
  );

  const filtered = useMemo(() => {
    const term = q.trim().toLowerCase();
    return inspection.elements
      .filter(e => {
        if (fZona !== "all" && e.zona.trim() !== fZona) return false;
        if (fSeverity && e.severidad !== fSeverity) return false;
        if (fStatus === "activos" && !isActive(e)) return false;
        if (fStatus === "reparados" && !(e.estado === "reparado" || e.estado === "ok")) return false;
        if (fStatus === "por_revisar" && e.estado !== "por_revisar") return false;
        if (term && ![e.zona, e.estanteria, e.nivel, e.ubicacion, e.componente, e.dano, e.accion, e.observaciones].join(" ").toLowerCase().includes(term)) return false;
        return true;
      })
      .sort((a, b) => {
        const s = severityRank(b.severidad) - severityRank(a.severidad);
        if (s) return s;
        const za = a.zona.localeCompare(b.zona, "es", { numeric: true });
        if (za) return za;
        const ea = a.estanteria.localeCompare(b.estanteria, "es", { numeric: true });
        if (ea) return ea;
        const na = a.nivel.localeCompare(b.nivel, "es", { numeric: true });
        if (na) return na;
        return a.createdAt - b.createdAt;
      });
  }, [inspection.elements, q, fZona, fSeverity, fStatus]);

  const setStatus = (id: string, estado: ElementStatus) => {
    update(i => ({ ...i, elements: i.elements.map(e => (e.id === id ? { ...e, estado, updatedAt: Date.now() } : e)) }));
  };

  const duplicate = (e: InspectionElement) => {
    setEditor({
      element: null,
      preset: {
        zona: e.zona,
        estanteria: e.estanteria,
        nivel: e.nivel,
        ubicacion: e.ubicacion,
        componente: e.componente,
        dano: e.dano,
        severidad: e.severidad,
        accion: e.accion,
        observaciones: "",
        estado: "abierto",
      },
    });
  };

  const confirmDelete = () => {
    if (!toDelete) return;
    update(i => ({ ...i, elements: i.elements.filter(e => e.id !== toDelete.id) }));
    toast.success("Daño eliminado");
    setToDelete(null);
  };

  const openPhoto = (e: InspectionElement, index: number) => {
    const ids = e.photoIds;
    if (ids.length) setViewer({ ids, index });
  };

  return (
    <div className="space-y-4">
      {/* KPIs */}
      <div className="grid grid-cols-2 gap-2 sm:grid-cols-4 lg:grid-cols-7">
        {SEVERITY_ORDER.map(s => (
          <Kpi
            key={s}
            label={severityInfo(s).short}
            value={bySeverity(s)}
            accent={severityInfo(s).color}
            active={fSeverity === s}
            onClick={() => setFSeverity(fSeverity === s ? null : s)}
            hint="activos"
          />
        ))}
        <Kpi label="Por revisar" value={porRevisar} active={fStatus === "por_revisar"} onClick={() => setFStatus(fStatus === "por_revisar" ? "all" : "por_revisar")} hint={prev ? `heredados de ${prev.year}` : undefined} />
        <Kpi label="Reparados / OK" value={reparados} active={fStatus === "reparados"} onClick={() => setFStatus(fStatus === "reparados" ? "all" : "reparados")} />
      </div>

      {/* Filtros */}
      <div className="flex flex-wrap items-center gap-2 border border-border bg-card p-2.5">
        <div className="relative min-w-[180px] flex-1">
          <Search className="absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-muted-foreground" />
          <Input value={q} onChange={e => setQ(e.target.value)} placeholder="Buscar ubicación, componente, daño…" className="pl-9" />
        </div>
        <select value={fZona} onChange={e => setFZona(e.target.value)} className="h-9 border border-input bg-card px-2 text-sm">
          <option value="all">Todas las zonas</option>
          {zonas.map(z => (
            <option key={z} value={z}>Zona {z}</option>
          ))}
        </select>
        <select value={fStatus} onChange={e => setFStatus(e.target.value)} className="h-9 border border-input bg-card px-2 text-sm">
          <option value="all">Todos los estados</option>
          <option value="activos">Solo activos</option>
          <option value="por_revisar">Por revisar</option>
          <option value="reparados">Reparados / OK</option>
        </select>
        <Button onClick={() => setEditor({ element: null, preset: fZona !== "all" ? { zona: fZona } : undefined })}>
          <Plus className="h-4 w-4" /> Nuevo daño
        </Button>
      </div>

      {/* Tabla escritorio */}
      {filtered.length > 0 && (
        <div className="hidden overflow-x-auto border border-border bg-card md:block">
          <table className="w-full text-sm">
            <thead>
              <tr className="border-b border-border bg-muted/50 text-left">
                <th className="mono-label px-3 py-2 font-medium text-muted-foreground">Ubicación</th>
                <th className="mono-label px-3 py-2 font-medium text-muted-foreground">Componente · daño</th>
                <th className="mono-label px-3 py-2 font-medium text-muted-foreground">Severidad</th>
                <th className="mono-label px-3 py-2 font-medium text-muted-foreground">Estado</th>
                {prev && <th className="mono-label px-3 py-2 font-medium text-muted-foreground">Vs. {prev.year}</th>}
                <th className="mono-label px-3 py-2 font-medium text-muted-foreground">Fotos</th>
                <th className="w-24 px-3 py-2" />
              </tr>
            </thead>
            <tbody>
              {filtered.map(e => (
                <tr key={e.id} className={cn("border-b border-border/70 align-top last:border-0 hover:bg-muted/30", !isActive(e) && "opacity-70")}>
                  <td className="px-3 py-2.5">
                    <div className="font-mono text-xs font-semibold">
                      {e.zona && <>Z{e.zona} </>}
                      {e.estanteria && <>· E{e.estanteria} </>}
                      {e.nivel && <>· N{e.nivel} </>}
                      {e.ubicacion && <>· U{e.ubicacion}</>}
                    </div>
                    <button className="mt-0.5 block max-w-[260px] truncate text-left text-xs text-muted-foreground hover:text-primary" onClick={() => setEditor({ element: e })}>
                      {e.observaciones || "—"}
                    </button>
                  </td>
                  <td className="px-3 py-2.5">
                    <div className="font-medium">{e.componente}</div>
                    <div className="text-xs text-muted-foreground">{e.dano}{e.accion ? ` · ${e.accion}` : ""}</div>
                  </td>
                  <td className="px-3 py-2.5"><SeverityChip severity={e.severidad} /></td>
                  <td className="px-3 py-2.5">
                    <select
                      value={e.estado}
                      onChange={ev => setStatus(e.id, ev.target.value as ElementStatus)}
                      className="h-8 border border-input bg-card px-1.5 text-xs"
                    >
                      {STATUSES.map(s => (
                        <option key={s.id} value={s.id}>{s.label}</option>
                      ))}
                    </select>
                  </td>
                  {prev && <td className="px-3 py-2.5">{changeOf.has(e.id) && <ChangeChip type={changeOf.get(e.id)!} size="sm" />}</td>}
                  <td className="px-3 py-2.5">
                    <div className="flex items-center gap-1">
                      {e.photoIds.slice(0, 3).map((pid, i) => (
                        <button key={pid} onClick={() => openPhoto(e, i)} className="overflow-hidden border border-border">
                          <PhotoImg photoId={pid} className="h-9 w-12" />
                        </button>
                      ))}
                      {e.photoIds.length === 0 && <span className="text-xs text-muted-foreground/60">—</span>}
                    </div>
                  </td>
                  <td className="px-3 py-2.5">
                    <div className="flex justify-end gap-0.5">
                      <Button size="icon" variant="ghost" className="h-8 w-8" onClick={() => setEditor({ element: e })} aria-label="Editar">
                        <Pencil className="h-3.5 w-3.5" />
                      </Button>
                      <Button size="icon" variant="ghost" className="h-8 w-8" onClick={() => duplicate(e)} aria-label="Duplicar">
                        <Copy className="h-3.5 w-3.5" />
                      </Button>
                      <Button size="icon" variant="ghost" className="h-8 w-8 text-destructive" onClick={() => setToDelete(e)} aria-label="Eliminar">
                        <Trash2 className="h-3.5 w-3.5" />
                      </Button>
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      {/* Tarjetas móvil */}
      {filtered.length > 0 && (
        <div className="space-y-2 md:hidden">
          {filtered.map(e => (
            <article key={e.id} className={cn("border border-border bg-card p-3", !isActive(e) && "opacity-75")} onClick={() => setEditor({ element: e })}>
              <div className="flex items-start justify-between gap-2">
                <div className="min-w-0">
                  <div className="font-mono text-xs font-semibold">
                    Z{e.zona} · E{e.estanteria} · N{e.nivel}{e.ubicacion ? ` · U${e.ubicacion}` : ""}
                  </div>
                  <div className="mt-0.5 font-medium">{e.componente}</div>
                  <div className="text-xs text-muted-foreground">{e.dano}</div>
                </div>
                <div className="flex shrink-0 flex-col items-end gap-1">
                  <SeverityChip severity={e.severidad} size="sm" />
                  {prev && changeOf.has(e.id) && <ChangeChip type={changeOf.get(e.id)!} size="sm" />}
                </div>
              </div>
              <div className="mt-2 flex items-center justify-between gap-2" onClick={ev => ev.stopPropagation()}>
                <select value={e.estado} onChange={ev => setStatus(e.id, ev.target.value as ElementStatus)} className="h-8 border border-input bg-card px-1.5 text-xs">
                  {STATUSES.map(s => (
                    <option key={s.id} value={s.id}>{s.label}</option>
                  ))}
                </select>
                <div className="flex gap-1">
                  {e.photoIds.slice(0, 3).map((pid, i) => (
                    <button key={pid} onClick={() => openPhoto(e, i)} className="overflow-hidden border border-border">
                      <PhotoImg photoId={pid} className="h-8 w-11" />
                    </button>
                  ))}
                </div>
              </div>
            </article>
          ))}
        </div>
      )}

      {filtered.length === 0 && (
        <div className="paper-grid border border-dashed border-input bg-card/60 p-8 text-center">
          <h3 className="font-semibold">{inspection.elements.length ? "Ningún daño coincide con el filtro" : "Todavía no hay daños registrados"}</h3>
          <p className="mx-auto mt-1 max-w-md text-sm text-muted-foreground">
            {inspection.elements.length
              ? "Cambia los filtros para ver otros registros."
              : prev
                ? "Los daños abiertos del año anterior se habrían heredado aquí. Añade los nuevos daños que encuentres con su severidad y fotos."
                : "Registra cada daño con su ubicación, componente, severidad y fotos. El año que viene se comparará automáticamente."}
          </p>
          <Button className="mt-4" onClick={() => setEditor({ element: null, preset: fZona !== "all" ? { zona: fZona } : undefined })}>
            <Plus className="h-4 w-4" /> Nuevo daño
          </Button>
        </div>
      )}

      {editor && (
        <ElementEditor
          key={editor.element?.id ?? "new"}
          inspection={inspection}
          element={editor.element}
          preset={editor.preset}
          zonas={zonas}
          previous={editor.element?.originId ? prevById.get(editor.element.originId) ?? null : null}
          prevYear={prev?.year ?? null}
          changeType={editor.element ? changeOf.get(editor.element.id) : undefined}
          onClose={() => setEditor(null)}
          onSave={async (form, photoIds) => {
            const now = Date.now();
            const id = editor.element?.id ?? nanoid(12);
            // Las fotos quedan asociadas a este daño en la galería y en el Excel.
            for (const p of await listPhotos(inspection.id)) {
              if (photoIds.includes(p.id)) await putPhoto({ ...p, elementId: id, kind: "dano" });
            }
            notifyPhotosChanged();
            if (editor.element) {
              update(i => ({ ...i, elements: i.elements.map(e => (e.id === editor.element!.id ? { ...e, ...form, photoIds, updatedAt: now } : e)) }));
              toast.success("Daño actualizado");
            } else {
              const el: InspectionElement = { ...form, id, originId: null, photoIds, createdAt: now, updatedAt: now };
              update(i => ({ ...i, elements: [...i.elements, el] }));
              toast.success("Daño añadido");
            }
            setEditor(null);
          }}
          notifyPhotosChanged={notifyPhotosChanged}
          onOpenViewer={ids => setViewer({ ids, index: 0 })}
        />
      )}

      <PhotoLightbox viewer={viewer} onChange={setViewer} elements={inspection.elements} onDelete={async p => {
        await deletePhoto(p.id);
        forgetPhotoUrl(p.id);
        update(i => ({ ...i, elements: i.elements.map(e => ({ ...e, photoIds: e.photoIds.filter(x => x !== p.id) })), anchoredPhotos: i.anchoredPhotos.filter(a => a.photoId !== p.id) }));
        setViewer(v => (v && v.ids.length > 1 ? { ids: v.ids.filter(x => x !== p.id), index: Math.min(v.index, v.ids.length - 2) } : null));
        notifyPhotosChanged();
      }} />

      <AlertDialog open={!!toDelete} onOpenChange={open => !open && setToDelete(null)}>
        <AlertDialogContent className="border-border">
          <AlertDialogHeader>
            <AlertDialogTitle>¿Eliminar este daño?</AlertDialogTitle>
            <AlertDialogDescription>
              {toDelete?.componente} · {toDelete?.dano} en Z{toDelete?.zona} E{toDelete?.estanteria}. Las fotos quedarán en la galería de la inspección.
              {toDelete?.originId && " Si era un daño heredado, se considerará reparado en la comparativa."}
            </AlertDialogDescription>
          </AlertDialogHeader>
          <AlertDialogFooter>
            <AlertDialogCancel>Cancelar</AlertDialogCancel>
            <AlertDialogAction className="bg-destructive text-white hover:bg-destructive/90" onClick={confirmDelete}>Eliminar</AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>
    </div>
  );
}

/* ---------- Editor de daño ---------- */

function ElementEditor({
  inspection,
  element,
  preset,
  zonas,
  previous,
  prevYear,
  changeType,
  onClose,
  onSave,
  notifyPhotosChanged,
  onOpenViewer,
}: {
  inspection: Inspection;
  element: InspectionElement | null;
  preset?: Partial<FormState>;
  zonas: string[];
  previous: InspectionElement | null;
  prevYear: number | null;
  changeType?: ChangeType;
  onClose: () => void;
  onSave: (form: FormState, photoIds: string[]) => void;
  notifyPhotosChanged: () => void;
  onOpenViewer: (ids: string[]) => void;
}) {
  const [form, setForm] = useState<FormState>(() => (element ? { ...element } : { ...EMPTY_FORM, ...preset }));
  const [photoIds, setPhotoIds] = useState<string[]>(element?.photoIds ?? []);
  const [added, setAdded] = useState<string[]>([]);

  const [hora, setHora] = useState("");

  const linkByTime = async () => {
    const found = findPhotos(await listPhotos(inspection.id), hora).filter(p => !photoIds.includes(p.id));
    if (!found.length) {
      toast.error("No hay fotos nuevas con ese número u hora. Súbelas primero en la pestaña Fotos.");
      return;
    }
    setPhotoIds(prev => [...prev, ...found.map(p => p.id)]);
    setHora("");
    toast.success(found.length > 1 ? `${found.length} fotos vinculadas` : "Foto vinculada");
  };

  const estanterias = useMemo(
    () => Array.from(new Set(inspection.elements.filter(e => !form.zona || e.zona === form.zona).map(e => e.estanteria).filter(Boolean))).sort((a, b) => a.localeCompare(b, "es", { numeric: true })),
    [inspection.elements, form.zona],
  );

  const set = <K extends keyof FormState>(k: K, v: FormState[K]) => setForm(f => ({ ...f, [k]: v }));

  const addPhotos = async (photos: NewPhoto[]) => {
    const ids: string[] = [];
    for (const img of photos) {
      const p = await storePhoto({ inspectionId: inspection.id, img, elementId: element?.id ?? null, kind: "dano" });
      ids.push(p.id);
    }
    setPhotoIds(prev => [...prev, ...ids]);
    setAdded(prev => [...prev, ...ids]);
    notifyPhotosChanged();
  };

  const cancel = async () => {
    for (const id of added) await deletePhoto(id);
    if (added.length) notifyPhotosChanged();
    onClose();
  };

  const valid = form.componente.trim() && form.dano.trim() && (form.zona.trim() || form.estanteria.trim());

  return (
    <Sheet open onOpenChange={open => !open && cancel()}>
      <SheetContent side="right" className="flex w-full flex-col gap-0 overflow-hidden p-0 sm:max-w-xl">
        <SheetHeader className="border-b border-border bg-card px-5 pb-4 pt-5 text-left">
          <div className="mono-label text-primary">{element ? "Editar daño" : "Nuevo daño"}</div>
          <SheetTitle className="font-mono text-lg">
            {form.zona && `Zona ${form.zona}`}{form.estanteria && ` · Est. ${form.estanteria}`}{!form.zona && !form.estanteria && "Registro de daño"}
          </SheetTitle>
          <SheetDescription>
            {prevYear && element?.originId ? `Heredado de la ITE ${prevYear}. Actualiza su estado y severidad.` : "Registra la ubicación, el componente y la severidad según el semáforo."}
          </SheetDescription>
        </SheetHeader>

        <div className="flex-1 space-y-5 overflow-y-auto px-5 py-5">
          {previous && (
            <div className="border border-dashed border-[#C9B98A] bg-[#FBF6E8] p-3 text-sm">
              <div className="mb-1 flex flex-wrap items-center gap-2">
                <ArrowLeftRight className="h-3.5 w-3.5" />
                <span className="mono-label text-muted-foreground">Año anterior · ITE {prevYear}</span>
                {changeType && <ChangeChip type={changeType} size="sm" />}
              </div>
              <div className="font-medium">{previous.componente} · {previous.dano}</div>
              <div className="mt-1 flex flex-wrap items-center gap-2 text-xs text-muted-foreground">
                <SeverityChip severity={previous.severidad} size="sm" />
                {previous.accion && <span>{previous.accion}</span>}
              </div>
              {previous.observaciones && <p className="mt-1 text-xs text-muted-foreground">{previous.observaciones}</p>}
              {previous.photoIds.length > 0 && (
                <div className="mt-2 flex gap-1">
                  {previous.photoIds.map((pid, i) => (
                    <button key={pid} onClick={() => onOpenViewer(previous.photoIds)} className="overflow-hidden border border-border" aria-label={`Ver foto ${i + 1} del año anterior`}>
                      <PhotoImg photoId={pid} className="h-14 w-20" />
                    </button>
                  ))}
                </div>
              )}
              <div className="mt-3 flex flex-wrap gap-1.5">
                <Button size="sm" variant="outline" onClick={() => set("estado", "abierto")}>Sigue abierto</Button>
                <Button size="sm" variant="outline" onClick={() => { set("estado", "reparado"); toast("Marcado como reparado"); }}>Reparado</Button>
                <Button size="sm" variant="outline" onClick={() => { set("estado", "ok"); toast("Marcado como revisado OK"); }}>Revisado OK</Button>
              </div>
            </div>
          )}

          <fieldset className="space-y-3">
            <legend className="mono-label mb-1 text-muted-foreground">01 · Ubicación</legend>
            <div className="grid grid-cols-2 gap-3">
              <div className="grid gap-1">
                <Label htmlFor="e-zona" className="text-xs">Zona *</Label>
                <Input id="e-zona" list="zona-list" value={form.zona} onChange={e => set("zona", e.target.value)} placeholder="1" />
                <datalist id="zona-list">{zonas.map(z => <option key={z} value={z} />)}</datalist>
              </div>
              <div className="grid gap-1">
                <Label htmlFor="e-est" className="text-xs">Estantería / muelle *</Label>
                <Input id="e-est" list="est-list" value={form.estanteria} onChange={e => set("estanteria", e.target.value)} placeholder="14" inputMode="numeric" />
                <datalist id="est-list">{estanterias.map(z => <option key={z} value={z} />)}</datalist>
              </div>
              <div className="grid gap-1">
                <Label htmlFor="e-niv" className="text-xs">Nivel</Label>
                <Input id="e-niv" value={form.nivel} onChange={e => set("nivel", e.target.value)} placeholder="3" />
              </div>
              <div className="grid gap-1">
                <Label htmlFor="e-ub" className="text-xs">Cuerpo / ubicación</Label>
                <Input id="e-ub" value={form.ubicacion} onChange={e => set("ubicacion", e.target.value)} placeholder="Frente, trasero, lado A…" />
              </div>
            </div>
          </fieldset>

          <fieldset className="space-y-3">
            <legend className="mono-label mb-1 text-muted-foreground">02 · Daño</legend>
            <div className="grid gap-3 sm:grid-cols-2">
              <div className="grid gap-1">
                <Label htmlFor="e-comp" className="text-xs">Componente *</Label>
                <Input id="e-comp" list="comp-list" value={form.componente} onChange={e => set("componente", e.target.value)} placeholder="Larguero, montante…" />
                <datalist id="comp-list">{COMPONENTS.map(c => <option key={c} value={c} />)}</datalist>
              </div>
              <div className="grid gap-1">
                <Label htmlFor="e-dano" className="text-xs">Tipo de daño *</Label>
                <Input id="e-dano" list="dano-list" value={form.dano} onChange={e => set("dano", e.target.value)} placeholder="Abolladura, corrosión…" />
                <datalist id="dano-list">{DEFECTS.map(c => <option key={c} value={c} />)}</datalist>
              </div>
            </div>
            <div className="grid gap-1.5">
              <Label className="text-xs">Severidad</Label>
              <div className="grid grid-cols-2 gap-1.5 sm:grid-cols-4">
                {SEVERITIES.map(s => (
                  <button
                    key={s.id}
                    type="button"
                    onClick={() => set("severidad", s.id)}
                    className={cn("flex flex-col items-start gap-1 border px-2.5 py-2 text-left text-xs transition-colors", form.severidad === s.id ? "font-semibold" : "opacity-70 hover:opacity-100")}
                    style={{
                      backgroundColor: form.severidad === s.id ? s.soft : "#fff",
                      borderColor: form.severidad === s.id ? s.color : "var(--border)",
                      boxShadow: form.severidad === s.id ? `inset 3px 0 0 ${s.color}` : undefined,
                    }}
                  >
                    <span className="flex items-center gap-1.5 font-medium" style={{ color: s.text }}>
                      <span className="h-2 w-2 rounded-full" style={{ backgroundColor: s.color }} />
                      {s.short}
                    </span>
                    <span className="leading-tight text-muted-foreground">{s.id === "rojo" ? "Descargar ya" : s.id === "naranja" ? "Descargar en plazo" : s.id === "amarillo" ? "Vigilar" : "Sin riesgo"}</span>
                  </button>
                ))}
              </div>
            </div>
            <div className="grid gap-1">
              <Label htmlFor="e-acc" className="text-xs">Acción recomendada</Label>
              <Input id="e-acc" list="acc-list" value={form.accion} onChange={e => set("accion", e.target.value)} placeholder="Sustituir larguero…" />
              <datalist id="acc-list">{ACTIONS.map(c => <option key={c} value={c} />)}</datalist>
            </div>
            <div className="grid gap-1">
              <Label htmlFor="e-obs" className="text-xs">Observaciones</Label>
              <Textarea id="e-obs" rows={2} value={form.observaciones} onChange={e => set("observaciones", e.target.value)} placeholder="Medidas, carga, notas para el cliente…" />
            </div>
          </fieldset>

          <fieldset className="space-y-2">
            <legend className="mono-label mb-1 text-muted-foreground">03 · Seguimiento</legend>
            <Select value={form.estado} onValueChange={v => set("estado", v as ElementStatus)}>
              <SelectTrigger className="w-full sm:w-60"><SelectValue /></SelectTrigger>
              <SelectContent>
                {STATUSES.map(s => <SelectItem key={s.id} value={s.id}>{s.label}</SelectItem>)}
              </SelectContent>
            </Select>
          </fieldset>

          <fieldset className="space-y-2">
            <legend className="mono-label mb-1 text-muted-foreground">04 · Fotografías ({photoIds.length})</legend>
            <PhotoPicker onPhotos={addPhotos} compact />
            <div className="flex items-center gap-2">
              <Input value={hora} onChange={e => setHora(e.target.value)} placeholder="Nº de foto (0292) u hora (10:32)" aria-label="Número u hora de la foto" className="max-w-[240px]" />
              <Button type="button" variant="outline" size="sm" disabled={!hora.trim()} onClick={linkByTime}>Buscar foto</Button>
            </div>
            {photoIds.length > 0 && (
              <div className="flex flex-wrap gap-2 pt-1">
                {photoIds.map((pid, i) => (
                  <div key={pid} className="group relative">
                    <button onClick={() => onOpenViewer(photoIds)} className="overflow-hidden border border-border">
                      <PhotoImg photoId={pid} className="h-20 w-28" />
                    </button>
                    <button
                      type="button"
                      onClick={async () => {
                        // Solo se borra lo subido ahora; el resto se desvincula y sigue en la galería.
                        if (added.includes(pid)) {
                          await deletePhoto(pid);
                          forgetPhotoUrl(pid);
                        }
                        setPhotoIds(prev => prev.filter(x => x !== pid));
                        setAdded(prev => prev.filter(x => x !== pid));
                        notifyPhotosChanged();
                      }}
                      className="absolute -right-1.5 -top-1.5 bg-destructive p-0.5 text-white opacity-90"
                      aria-label={`Quitar foto ${i + 1}`}
                    >
                      <Trash2 className="h-3 w-3" />
                    </button>
                  </div>
                ))}
              </div>
            )}
          </fieldset>
        </div>

        <div className="flex items-center justify-end gap-2 border-t border-border bg-card px-5 py-3">
          <Button variant="outline" onClick={cancel}>Cancelar</Button>
          <Button disabled={!valid} onClick={() => onSave(form, photoIds)}>Guardar daño</Button>
        </div>
      </SheetContent>
    </Sheet>
  );
}
