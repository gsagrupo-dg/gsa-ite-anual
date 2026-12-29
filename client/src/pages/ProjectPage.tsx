import { AppShell } from "@/components/AppShell";
import { ProjectFormDialog } from "@/components/ProjectFormDialog";
import { HazardBar, SectionLabel, formatBytes, formatDateIso } from "@/components/ui-bits";
import { AlertDialog, AlertDialogAction, AlertDialogCancel, AlertDialogContent, AlertDialogDescription, AlertDialogFooter, AlertDialogHeader, AlertDialogTitle } from "@/components/ui/alert-dialog";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { DropdownMenu, DropdownMenuContent, DropdownMenuItem, DropdownMenuSeparator, DropdownMenuTrigger } from "@/components/ui/dropdown-menu";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "@/components/ui/select";
import NotFound from "@/pages/NotFound";
import { createInspection, exportProjectBundle, setWorkExcel, todayIso, updateProject } from "@/lib/actions";
import { compareInspections } from "@/lib/compare";
import * as db from "@/lib/db";
import { importPreviousIte } from "@/lib/previous";
import { downloadBlob, safeFilename } from "@/lib/images";
import { severityInfo, type Inspection, type Project } from "@/lib/types";
import { ArrowRight, ChevronRight, FileDown, FileSpreadsheet, FileUp, MoreVertical, Pencil, Plus, Trash2 } from "lucide-react";
import { useEffect, useMemo, useRef, useState } from "react";
import { toast } from "sonner";
import { Link, useLocation, useParams, useSearch } from "wouter";

interface InspRow {
  insp: Inspection;
  workName: string | null;
  workSize: number;
  photos: number;
  changes: number | null;
  prevYear: number | null;
}

export default function ProjectPage() {
  const params = useParams<{ id: string }>();
  const search = useSearch();
  const [, navigate] = useLocation();
  const [project, setProject] = useState<Project | null | undefined>(undefined);
  const [rows, setRows] = useState<InspRow[] | null>(null);
  const [newOpen, setNewOpen] = useState(false);
  const [editOpen, setEditOpen] = useState(false);
  const [toDelete, setToDelete] = useState<InspRow | null>(null);
  const handledQuery = useRef(false);

  const load = async () => {
    const p = await db.getProject(params.id);
    setProject(p ?? null);
    if (!p) return;
    const inspections = await db.listInspections(p.id);
    const byId = new Map(inspections.map(i => [i.id, i]));
    const list: InspRow[] = [];
    for (const insp of inspections) {
      const work = await db.getExcelFile(insp.id, "work");
      const prev = insp.prevId ? byId.get(insp.prevId) : null;
      let changes: number | null = null;
      if (prev) {
        const c = compareInspections(prev, insp).filter(x => x.type !== "por_revisar");
        changes = c.filter(x => x.type !== "persistente").length;
      }
      list.push({
        insp,
        workName: work?.name ?? null,
        workSize: work?.size ?? 0,
        photos: await db.countPhotos(insp.id),
        changes,
        prevYear: prev?.year ?? null,
      });
    }
    setRows(list);
  };

  useEffect(() => {
    setProject(undefined);
    setRows(null);
    handledQuery.current = false;
    load();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [params.id]);

  useEffect(() => {
    if (!project || handledQuery.current) return;
    handledQuery.current = true;
    const q = new URLSearchParams(search);
    if (q.get("nueva")) setNewOpen(true);
    if (q.get("editar")) setEditOpen(true);
    if (q.has("nueva") || q.has("editar")) navigate(`/proyecto/${project.id}`, { replace: true });
  }, [project, search, navigate]);

  const nextYear = useMemo(() => {
    const latest = rows?.[0]?.insp.year ?? null;
    const thisYear = new Date().getFullYear();
    return latest ? Math.max(latest + 1, thisYear) : thisYear;
  }, [rows]);

  if (project === null) return <NotFound />;
  if (!project) {
    return (
      <AppShell>
        <div className="h-64 animate-pulse bg-muted/60" />
      </AppShell>
    );
  }

  const totalActive = rows?.reduce((n, r) => n + r.insp.elements.filter(e => e.estado === "abierto" || e.estado === "por_revisar").length, 0) ?? 0;

  const deleteInspection = async () => {
    if (!toDelete) return;
    await db.deleteInspectionCascade(toDelete.insp.id);
    toast.success(`Inspección ${toDelete.insp.year} eliminada`);
    setToDelete(null);
    load();
  };

  const doExport = async () => {
    const t = toast.loading("Preparando el expediente…");
    try {
      const bundle = await exportProjectBundle(project);
      downloadBlob(new Blob([JSON.stringify(bundle)], { type: "application/json" }), `Expediente_${safeFilename(project.cliente)}_${safeFilename(project.centro)}.json`);
      toast.success("Expediente exportado.", { id: t });
    } catch {
      toast.error("No se pudo exportar", { id: t });
    }
  };

  return (
    <AppShell>
      <nav className="mono-label mb-4 flex items-center gap-1.5 text-muted-foreground">
        <Link href="/" className="hover:text-foreground">Expedientes</Link>
        <ChevronRight className="h-3 w-3" />
        <span className="truncate text-foreground">{project.centro}</span>
      </nav>

      <header className="mb-8 flex flex-wrap items-end justify-between gap-4 border-b border-border pb-6">
        <div className="min-w-0">
          <SectionLabel number="Expediente" title={project.centro} />
          <h1 className="mt-2 truncate text-3xl font-semibold sm:text-4xl">{project.cliente}</h1>
          <p className="mt-1 text-sm text-muted-foreground">{project.direccion || "Sin dirección"} · {project.normas}</p>
        </div>
        <div className="flex w-full flex-wrap gap-2 sm:w-auto">
          <DropdownMenu>
            <DropdownMenuTrigger asChild>
              <Button variant="outline" size="icon" aria-label="Más opciones">
                <MoreVertical className="h-4 w-4" />
              </Button>
            </DropdownMenuTrigger>
            <DropdownMenuContent align="end">
              <DropdownMenuItem onClick={() => setEditOpen(true)}>
                <Pencil className="h-4 w-4" /> Editar datos
              </DropdownMenuItem>
              <DropdownMenuItem onClick={doExport}>
                <FileDown className="h-4 w-4" /> Exportar proyecto
              </DropdownMenuItem>
            </DropdownMenuContent>
          </DropdownMenu>
          <Button onClick={() => setNewOpen(true)}>
            <Plus className="h-4 w-4" />
            {rows?.length ? `Nueva inspección ${nextYear}` : `Crear inspección ${nextYear}`}
          </Button>
        </div>
      </header>

      <div className="grid gap-8 lg:grid-cols-[1fr_340px]">
        <section className="min-w-0">
          <SectionLabel number="01" title="Inspecciones anuales" className="mb-4" />
          {!rows && <div className="h-40 animate-pulse bg-muted/60" />}
          {rows && rows.length === 0 && (
            <div className="paper-grid border border-dashed border-input bg-card/60 p-8">
              <h3 className="font-semibold">Sin inspecciones todavía</h3>
              <p className="mt-1 max-w-md text-sm text-muted-foreground">
                Crea la inspección {nextYear} y sube el Excel de la última ITE (aunque la hiciera otra empresa o esté en papel, también puedes empezar sin Excel).
              </p>
              <Button className="mt-4" onClick={() => setNewOpen(true)}>
                <Plus className="h-4 w-4" /> Crear inspección {nextYear}
              </Button>
            </div>
          )}

          <div className="space-y-3">
            {rows?.map((r, i) => {
              const active = r.insp.elements.filter(e => e.estado === "abierto" || e.estado === "por_revisar");
              const maxSeverity = active.reduce<string | null>((m, e) => {
                const rank = severityInfo(e.severidad).rank;
                const mr = m ? severityInfo(m as never).rank : 0;
                return rank > mr ? e.severidad : m;
              }, null);
              return (
                <article key={r.insp.id} className="grid border border-border bg-card sm:grid-cols-[110px_1fr_auto]">
                  <div className="flex items-center justify-between gap-3 border-b border-border bg-muted/40 p-4 sm:flex-col sm:items-start sm:justify-center sm:border-b-0 sm:border-r">
                    <div>
                      <div className="mono-label text-muted-foreground">ITE</div>
                      <div className="font-mono text-3xl font-semibold leading-none">{r.insp.year}</div>
                    </div>
                    {i === 0 && <span className="border border-primary px-1.5 py-0.5 text-[10px] font-semibold uppercase tracking-wider text-primary">Última</span>}
                  </div>
                  <div className="min-w-0 space-y-2 p-4">
                    <div className="flex flex-wrap gap-x-6 gap-y-1 text-sm">
                      <span className="text-muted-foreground">Fecha: <span className="text-foreground">{formatDateIso(r.insp.fecha)}</span></span>
                      <span className="text-muted-foreground">Inspector: <span className="text-foreground">{r.insp.tecnico || "—"}</span></span>
                    </div>
                    <div className="flex flex-wrap items-center gap-2 text-sm">
                      <FileSpreadsheet className="h-4 w-4 text-muted-foreground" />
                      {r.workName ? (
                        <span className="min-w-0 truncate">
                          {r.workName} <span className="text-muted-foreground">· {formatBytes(r.workSize)}</span>
                        </span>
                      ) : (
                        <span className="text-[#9C3A08]">Sin Excel subido</span>
                      )}
                    </div>
                    <div className="flex flex-wrap gap-x-5 gap-y-1 text-xs text-muted-foreground">
                      <span><strong className="font-mono text-foreground">{active.length}</strong> daños activos</span>
                      <span><strong className="font-mono text-foreground">{r.photos}</strong> fotos</span>
                      {maxSeverity && (
                        <span>
                          máx.{" "}
                          <span className="font-semibold" style={{ color: severityInfo(maxSeverity as never).text }}>
                            {severityInfo(maxSeverity as never).short}
                          </span>
                        </span>
                      )}
                      {r.changes !== null && (
                        <span><strong className="font-mono text-foreground">{r.changes}</strong> cambios vs {r.prevYear}</span>
                      )}
                    </div>
                  </div>
                  <div className="flex items-center gap-1 border-t border-border p-3 sm:flex-col sm:justify-center sm:border-l sm:border-t-0">
                    <Link
                      href={`/proyecto/${project.id}/inspeccion/${r.insp.id}`}
                      className="inline-flex flex-1 items-center justify-center gap-1.5 border border-primary bg-primary px-3 py-2 text-sm font-medium text-primary-foreground hover:bg-primary/90"
                    >
                      Abrir <ArrowRight className="h-4 w-4" />
                    </Link>
                    <DropdownMenu>
                      <DropdownMenuTrigger asChild>
                        <Button variant="ghost" size="icon" aria-label="Opciones de la inspección">
                          <MoreVertical className="h-4 w-4" />
                        </Button>
                      </DropdownMenuTrigger>
                      <DropdownMenuContent align="end">
                        <DropdownMenuItem asChild>
                          <Link href={`/proyecto/${project.id}/inspeccion/${r.insp.id}?tab=export`}>
                            <FileDown className="h-4 w-4" /> Generar Excel nuevo
                          </Link>
                        </DropdownMenuItem>
                        <DropdownMenuSeparator />
                        <DropdownMenuItem className="text-destructive" onClick={() => setToDelete(r)}>
                          <Trash2 className="h-4 w-4" /> Eliminar inspección
                        </DropdownMenuItem>
                      </DropdownMenuContent>
                    </DropdownMenu>
                  </div>
                </article>
              );
            })}
          </div>
        </section>

        <aside className="space-y-4">
          <div className="border border-border bg-card">
            <HazardBar thin />
            <div className="space-y-3 p-5">
              <SectionLabel number="02" title="Datos del expediente" />
              <dl className="space-y-2 text-sm">
                <div><dt className="mono-label text-muted-foreground">Cliente</dt><dd>{project.cliente}</dd></div>
                <div><dt className="mono-label text-muted-foreground">Centro</dt><dd>{project.centro}</dd></div>
                <div><dt className="mono-label text-muted-foreground">Dirección</dt><dd>{project.direccion || "—"}</dd></div>
                <div><dt className="mono-label text-muted-foreground">Técnico habitual</dt><dd>{project.tecnico || "—"}</dd></div>
                <div><dt className="mono-label text-muted-foreground">Normativa</dt><dd>{project.normas}</dd></div>
                <div><dt className="mono-label text-muted-foreground">Daños activos (última ITE)</dt><dd className="font-mono text-lg font-semibold">{totalActive}</dd></div>
              </dl>
              <Button variant="outline" size="sm" onClick={() => setEditOpen(true)}>
                <Pencil className="h-3.5 w-3.5" /> Editar datos
              </Button>
            </div>
          </div>
        </aside>
      </div>

      <NewInspectionDialog
        open={newOpen}
        onOpenChange={setNewOpen}
        project={project}
        rows={rows ?? []}
        defaultYear={nextYear}
        onCreated={id => navigate(`/proyecto/${project.id}/inspeccion/${id}`)}
      />

      <ProjectFormDialog
        open={editOpen}
        onOpenChange={setEditOpen}
        initial={project}
        title="Editar datos del expediente"
        submitLabel="Guardar"
        onSubmit={async values => {
          const p = await updateProject(project, values);
          setProject(p);
          setEditOpen(false);
          toast.success("Datos guardados");
        }}
      />

      <AlertDialog open={!!toDelete} onOpenChange={open => !open && setToDelete(null)}>
        <AlertDialogContent className="border-border">
          <AlertDialogHeader>
            <AlertDialogTitle>¿Eliminar la inspección {toDelete?.insp.year}?</AlertDialogTitle>
            <AlertDialogDescription>
              Se borrarán sus daños, el Excel de trabajo, el Excel de referencia y sus fotos.
            </AlertDialogDescription>
          </AlertDialogHeader>
          <AlertDialogFooter>
            <AlertDialogCancel>Cancelar</AlertDialogCancel>
            <AlertDialogAction className="bg-destructive text-white hover:bg-destructive/90" onClick={deleteInspection}>
              Eliminar
            </AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>
    </AppShell>
  );
}

function NewInspectionDialog({
  open,
  onOpenChange,
  project,
  rows,
  defaultYear,
  onCreated,
}: {
  open: boolean;
  onOpenChange: (v: boolean) => void;
  project: Project;
  rows: InspRow[];
  defaultYear: number;
  onCreated: (id: string) => void;
}) {
  const [year, setYear] = useState(defaultYear);
  const [fecha, setFecha] = useState(todayIso());
  const [tecnico, setTecnico] = useState(project.tecnico);
  const [base, setBase] = useState<string>("none");
  const [file, setFile] = useState<File | null>(null);
  const [busy, setBusy] = useState(false);
  const fileRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!open) return;
    setYear(defaultYear);
    setFecha(todayIso());
    setTecnico(project.tecnico || rows[0]?.insp.tecnico || "");
    setBase(rows[0]?.insp.id ?? "none");
    setFile(null);
  }, [open, defaultYear, project.tecnico, rows]);

  const baseInsp = rows.find(r => r.insp.id === base)?.insp ?? null;

  const create = async () => {
    if (busy) return;
    if (rows.some(r => r.insp.year === year) && !confirm(`Ya existe una inspección de ${year} en este expediente. ¿Crear otra de todos modos?`)) return;
    setBusy(true);
    try {
      const insp = await createInspection({ project, year, fecha, tecnico, prev: baseInsp });
      if (file) {
        // Sin inspección de partida, el Excel subido es la ITE del año pasado.
        if (baseInsp || !(await importPreviousIte(insp.id, file))) await setWorkExcel(insp.id, file);
      }
      toast.success(`Inspección ${year} creada${baseInsp ? ` a partir de ${baseInsp.year}` : ""}`);
      onOpenChange(false);
      onCreated(insp.id);
    } catch (err) {
      console.error(err);
      toast.error("No se pudo crear la inspección");
    } finally {
      setBusy(false);
    }
  };

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="border-border p-0 sm:max-w-xl">
        <HazardBar thin />
        <div className="space-y-4 p-6">
          <DialogHeader>
            <DialogTitle className="font-mono">Nueva inspección anual</DialogTitle>
          </DialogHeader>
          <div className="grid gap-4 sm:grid-cols-2">
            <div className="grid gap-1.5">
              <Label className="mono-label text-muted-foreground">Año de la ITE</Label>
              <Input type="number" min={2000} max={2100} value={year} onChange={e => setYear(Number(e.target.value))} className="font-mono" />
            </div>
            <div className="grid gap-1.5">
              <Label className="mono-label text-muted-foreground">Fecha de inspección</Label>
              <Input type="date" value={fecha} onChange={e => setFecha(e.target.value)} />
            </div>
          </div>
          <div className="grid gap-1.5">
            <Label className="mono-label text-muted-foreground">Inspector</Label>
            <Input value={tecnico} onChange={e => setTecnico(e.target.value)} placeholder="Nombre del técnico" />
          </div>
          <div className="grid gap-1.5">
            <Label className="mono-label text-muted-foreground">Partir de la inspección</Label>
            <Select value={base} onValueChange={setBase}>
              <SelectTrigger>
                <SelectValue />
              </SelectTrigger>
              <SelectContent>
                <SelectItem value="none">Empezar de cero (primera ITE)</SelectItem>
                {rows.map(r => (
                  <SelectItem key={r.insp.id} value={r.insp.id}>
                    ITE {r.insp.year}{r.workName ? " · con Excel" : ""} · {r.insp.elements.length} daños
                  </SelectItem>
                ))}
              </SelectContent>
            </Select>
            <p className="text-xs text-muted-foreground">
              {baseInsp
                ? `Se heredarán los daños pendientes de ${baseInsp.year} como «Por revisar»${baseInsp && rows.find(r => r.insp.id === base)?.workName ? " y su Excel se copiará como base de trabajo y como referencia para comparar" : ""}.`
                : "La inspección empezará sin daños. Podrás subir su Excel en la pestaña Excel."}
            </p>
          </div>
          <div className="grid gap-1.5">
            <Label className="mono-label text-muted-foreground">Excel de toma de datos (opcional)</Label>
            <div className="flex items-center gap-2">
              <Button type="button" variant="outline" size="sm" onClick={() => fileRef.current?.click()}>
                <FileUp className="h-4 w-4" /> {file ? "Cambiar archivo" : "Subir Excel"}
              </Button>
              <span className="min-w-0 truncate text-xs text-muted-foreground">{file ? `${file.name} · ${formatBytes(file.size)}` : baseInsp ? "Excel nuevo o plantilla de este año" : "Excel de la ITE del año pasado"}</span>
              <input
                ref={fileRef}
                type="file"
                accept=".xlsx,.xlsm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                className="hidden"
                onChange={e => {
                  const f = e.target.files?.[0];
                  e.target.value = "";
                  if (f) setFile(f);
                }}
              />
            </div>
          </div>
          <DialogFooter className="gap-2 pt-2">
            <Button variant="outline" onClick={() => onOpenChange(false)}>Cancelar</Button>
            <Button onClick={create} disabled={busy}>
              {busy ? "Creando…" : "Crear inspección"}
              <ArrowRight className="h-4 w-4" />
            </Button>
          </DialogFooter>
        </div>
      </DialogContent>
    </Dialog>
  );
}
