import { AppShell } from "@/components/AppShell";
import { HazardBar, SectionLabel } from "@/components/ui-bits";
import { AlertDialog, AlertDialogAction, AlertDialogCancel, AlertDialogContent, AlertDialogDescription, AlertDialogFooter, AlertDialogHeader, AlertDialogTitle } from "@/components/ui/alert-dialog";
import { Button } from "@/components/ui/button";
import { DropdownMenu, DropdownMenuContent, DropdownMenuItem, DropdownMenuSeparator, DropdownMenuTrigger } from "@/components/ui/dropdown-menu";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Skeleton } from "@/components/ui/skeleton";
import { Textarea } from "@/components/ui/textarea";
import { createProject, exportProjectBundle, importProjectBundle } from "@/lib/actions";
import * as db from "@/lib/db";
import { downloadBlob, safeFilename } from "@/lib/images";
import { NORMAS_DEFAULT, SEVERITY_ORDER, severityInfo, type Inspection, type Project } from "@/lib/types";
import { cn } from "@/lib/utils";
import { ArrowRight, Download, FileDown, FileUp, MoreVertical, Pencil, Plus, Search, Trash2 } from "lucide-react";
import { useEffect, useMemo, useRef, useState } from "react";
import { toast } from "sonner";
import { Link, useLocation } from "wouter";

interface Overview {
  project: Project;
  inspections: Inspection[];
  latest: Inspection | null;
  active: number;
  bySeverity: Record<string, number>;
  photos: number;
  hasExcel: boolean;
}

export default function ProjectsPage() {
  const [, navigate] = useLocation();
  const [overviews, setOverviews] = useState<Overview[] | null>(null);
  const [q, setQ] = useState("");
  const [busy, setBusy] = useState(false);
  const [toDelete, setToDelete] = useState<Overview | null>(null);
  const importRef = useRef<HTMLInputElement>(null);

  const [form, setForm] = useState({ cliente: "", centro: "", direccion: "", tecnico: "", normas: NORMAS_DEFAULT });

  const load = async () => {
    const projects = await db.listProjects();
    const list: Overview[] = [];
    for (const project of projects) {
      const inspections = await db.listInspections(project.id);
      const latest = inspections[0] ?? null;
      const activeEls = latest?.elements.filter(e => e.estado === "abierto" || e.estado === "por_revisar") ?? [];
      const bySeverity: Record<string, number> = {};
      for (const s of SEVERITY_ORDER) bySeverity[s] = activeEls.filter(e => e.severidad === s).length;
      list.push({
        project,
        inspections,
        latest,
        active: activeEls.length,
        bySeverity,
        photos: latest ? await db.countPhotos(latest.id) : 0,
        hasExcel: latest ? !!(await db.getExcelFile(latest.id, "work")) : false,
      });
    }
    setOverviews(list);
  };

  useEffect(() => {
    load();
  }, []);

  const filtered = useMemo(() => {
    if (!overviews) return null;
    const term = q.trim().toLowerCase();
    if (!term) return overviews;
    return overviews.filter(o =>
      [o.project.cliente, o.project.centro, o.project.direccion].join(" ").toLowerCase().includes(term),
    );
  }, [overviews, q]);

  const valid = form.cliente.trim() && form.centro.trim();

  const create = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!valid || busy) return;
    setBusy(true);
    try {
      const project = await createProject(form);
      toast.success("Expediente creado. Ahora crea la inspección del año.");
      navigate(`/proyecto/${project.id}?nueva=1`);
    } finally {
      setBusy(false);
    }
  };

  const exportBundle = async (o: Overview) => {
    const t = toast.loading("Preparando el expediente…");
    try {
      const bundle = await exportProjectBundle(o.project);
      downloadBlob(new Blob([JSON.stringify(bundle)], { type: "application/json" }), `Expediente_${safeFilename(o.project.cliente)}_${safeFilename(o.project.centro)}.json`);
      toast.success("Expediente exportado. Impórtalo en el otro dispositivo.", { id: t });
    } catch (err) {
      console.error(err);
      toast.error("No se pudo exportar el expediente", { id: t });
    }
  };

  const importBundle = async (file: File) => {
    const t = toast.loading("Importando expediente…");
    try {
      const text = await file.text();
      const project = await importProjectBundle(JSON.parse(text));
      toast.success(`Expediente importado: ${project.cliente} — ${project.centro}`, { id: t });
      await load();
    } catch (err) {
      toast.error(err instanceof Error ? err.message : "Archivo no válido", { id: t });
    }
  };

  const confirmDelete = async () => {
    if (!toDelete) return;
    await db.deleteProjectCascade(toDelete.project.id);
    toast.success("Expediente eliminado");
    setToDelete(null);
    await load();
  };

  return (
    <AppShell>
      <div className="mb-6 flex flex-wrap items-end justify-between gap-4 border-b border-border pb-5">
        <div>
          <SectionLabel number={`${overviews?.length ?? 0} expedientes`} title="Almacenes" />
          <h1 className="mt-2 text-3xl font-semibold sm:text-4xl">Expedientes ITE</h1>
          <p className="mt-1 max-w-xl text-sm text-muted-foreground">
            Un expediente por almacén. Cada año se añade una inspección nueva que parte de la anterior.
          </p>
        </div>
        <div className="flex w-full gap-2 sm:w-auto">
          <div className="relative flex-1 sm:w-72">
            <Search className="absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-muted-foreground" />
            <Input value={q} onChange={e => setQ(e.target.value)} placeholder="Buscar cliente, centro o dirección" className="bg-card pl-9" />
          </div>
          <Button variant="outline" onClick={() => importRef.current?.click()} className="shrink-0">
            <FileUp className="h-4 w-4" />
            <span className="hidden sm:inline">Importar proyecto</span>
          </Button>
          <input
            ref={importRef}
            type="file"
            accept="application/json,.json"
            className="hidden"
            onChange={e => {
              const f = e.target.files?.[0];
              e.target.value = "";
              if (f) importBundle(f);
            }}
          />
        </div>
      </div>

      <div className="grid gap-6 lg:grid-cols-[380px_1fr]">
        <aside className="lg:sticky lg:top-24 lg:self-start">
          <form onSubmit={create} className="border border-border bg-card">
            <HazardBar thin />
            <div className="space-y-3 p-5">
              <div className="flex items-center gap-2">
                <Plus className="h-4 w-4 text-primary" />
                <h2 className="font-mono text-base font-semibold">Nuevo expediente</h2>
              </div>
              <div className="grid gap-1.5">
                <Label htmlFor="n-cliente" className="mono-label text-muted-foreground">Cliente *</Label>
                <Input id="n-cliente" value={form.cliente} onChange={e => setForm({ ...form, cliente: e.target.value })} placeholder="Razón social" />
              </div>
              <div className="grid gap-1.5">
                <Label htmlFor="n-centro" className="mono-label text-muted-foreground">Centro / almacén *</Label>
                <Input id="n-centro" value={form.centro} onChange={e => setForm({ ...form, centro: e.target.value })} placeholder="Ej. Almacén principal" />
              </div>
              <div className="grid gap-1.5">
                <Label htmlFor="n-dir" className="mono-label text-muted-foreground">Dirección</Label>
                <Input id="n-dir" value={form.direccion} onChange={e => setForm({ ...form, direccion: e.target.value })} placeholder="Polígono, calle, nº, población" />
              </div>
              <div className="grid gap-1.5">
                <Label htmlFor="n-tec" className="mono-label text-muted-foreground">Técnico</Label>
                <Input id="n-tec" value={form.tecnico} onChange={e => setForm({ ...form, tecnico: e.target.value })} placeholder="Nombre del inspector" />
              </div>
              <div className="grid gap-1.5">
                <Label htmlFor="n-normas" className="mono-label text-muted-foreground">Normativa</Label>
                <Textarea id="n-normas" rows={2} value={form.normas} onChange={e => setForm({ ...form, normas: e.target.value })} />
              </div>
              <Button type="submit" disabled={!valid || busy} className="w-full">
                {busy ? "Creando…" : "Crear expediente"}
                <ArrowRight className="h-4 w-4" />
              </Button>
            </div>
          </form>
          <div className="mt-4 border border-dashed border-input p-4 text-xs text-muted-foreground">
            <p className="mono-label mb-2 text-foreground">Flujo anual</p>
            <ol className="list-decimal space-y-1 pl-4">
              <li>Sube el Excel de la inspección anterior.</li>
              <li>Mete los datos nuevos y las fotos.</li>
              <li>Revisa la comparativa con el año anterior.</li>
              <li>Genera el Excel nuevo con los cambios marcados.</li>
            </ol>
            <a href={`${import.meta.env.BASE_URL}ejemplo-ITE-2025.xlsx`} download className="mt-3 inline-flex items-center gap-1.5 text-primary underline underline-offset-2">
              <Download className="h-3.5 w-3.5" /> Excel de ejemplo ITE 2025
            </a>
          </div>
        </aside>

        <section className="min-w-0 space-y-3">
          {!filtered && (
            <div className="space-y-3">
              {[0, 1, 2].map(i => (
                <Skeleton key={i} className="h-36 w-full" />
              ))}
            </div>
          )}
          {filtered && filtered.length === 0 && (
            <div className="paper-grid flex flex-col items-start gap-2 border border-dashed border-input bg-card/60 p-10">
              <h3 className="font-semibold">{overviews?.length ? "Ningún expediente coincide" : "Todavía no hay expedientes"}</h3>
              <p className="max-w-md text-sm text-muted-foreground">
                {overviews?.length
                  ? "Prueba con otro nombre o crea un expediente nuevo desde el formulario."
                  : "Crea el primer expediente con el formulario de la izquierda. Después subirás el Excel de la inspección anterior."}
              </p>
            </div>
          )}
          {filtered?.map(o => (
            <article key={o.project.id} className="group grid border border-border bg-card transition-shadow hover:shadow-[0_1px_0_rgba(30,34,39,0.08)] sm:grid-cols-[1fr_190px]">
              <div className="min-w-0 p-5">
                <div className="mono-label text-muted-foreground">Expediente · {o.project.id.slice(0, 6).toUpperCase()}</div>
                <h3 className="mt-1 truncate text-xl font-semibold">{o.project.cliente}</h3>
                <p className="truncate text-sm text-muted-foreground">
                  {o.project.centro}
                  {o.project.direccion ? ` · ${o.project.direccion}` : ""}
                </p>
                <div className="mt-4 flex flex-wrap items-center gap-1.5">
                  {o.inspections.length === 0 && <span className="text-xs italic text-muted-foreground">Sin inspecciones todavía</span>}
                  {o.inspections.map((insp, i) => (
                    <Link
                      key={insp.id}
                      href={`/proyecto/${o.project.id}/inspeccion/${insp.id}`}
                      className={cn(
                        "border px-2 py-0.5 font-mono text-xs transition-colors",
                        i === 0 ? "border-primary bg-primary/10 text-primary" : "border-input text-muted-foreground hover:border-foreground/40",
                      )}
                    >
                      {insp.year}
                    </Link>
                  ))}
                  {o.latest && !o.hasExcel && <span className="ml-1 text-[11px] text-[#9C3A08]">falta Excel</span>}
                  {o.photos > 0 && <span className="ml-1 text-[11px] text-muted-foreground">{o.photos} fotos</span>}
                </div>
              </div>
              <div className="flex items-stretch border-t border-border sm:border-l sm:border-t-0">
                <div className="flex flex-1 flex-col justify-between gap-3 p-4">
                  <div>
                    <div className="mono-label text-muted-foreground">Última ITE</div>
                    <div className="font-mono text-3xl font-semibold leading-none">{o.latest?.year ?? "—"}</div>
                  </div>
                  <div className="grid grid-cols-4 gap-1 text-center">
                    {SEVERITY_ORDER.map(s => (
                      <div key={s} title={`${severityInfo(s).short} activos`} className="flex flex-col items-center">
                        <span className="h-1.5 w-full" style={{ backgroundColor: severityInfo(s).color, opacity: o.bySeverity[s] ? 1 : 0.18 }} />
                        <span className={cn("font-mono text-xs", o.bySeverity[s] ? "font-semibold" : "text-muted-foreground/60")}>{o.bySeverity[s]}</span>
                      </div>
                    ))}
                  </div>
                </div>
                <div className="flex flex-col items-center justify-between border-l border-border px-2 py-3">
                  <DropdownMenu>
                    <DropdownMenuTrigger asChild>
                      <button className="p-1.5 text-muted-foreground hover:text-foreground" aria-label="Opciones">
                        <MoreVertical className="h-4 w-4" />
                      </button>
                    </DropdownMenuTrigger>
                    <DropdownMenuContent align="end">
                      <DropdownMenuItem onClick={() => navigate(`/proyecto/${o.project.id}?editar=1`)}>
                        <Pencil className="h-4 w-4" /> Editar datos
                      </DropdownMenuItem>
                      <DropdownMenuItem onClick={() => exportBundle(o)}>
                        <FileDown className="h-4 w-4" /> Exportar proyecto
                      </DropdownMenuItem>
                      <DropdownMenuSeparator />
                      <DropdownMenuItem className="text-destructive" onClick={() => setToDelete(o)}>
                        <Trash2 className="h-4 w-4" /> Eliminar expediente
                      </DropdownMenuItem>
                    </DropdownMenuContent>
                  </DropdownMenu>
                  <Link
                    href={`/proyecto/${o.project.id}`}
                    className="flex flex-col items-center gap-1 pb-1 text-primary transition-transform group-hover:translate-x-0.5"
                    aria-label="Abrir expediente"
                  >
                    <ArrowRight className="h-5 w-5" />
                  </Link>
                </div>
              </div>
            </article>
          ))}
        </section>
      </div>

      <AlertDialog open={!!toDelete} onOpenChange={open => !open && setToDelete(null)}>
        <AlertDialogContent className="border-border">
          <AlertDialogHeader>
            <AlertDialogTitle>¿Eliminar el expediente?</AlertDialogTitle>
            <AlertDialogDescription>
              Se borrarán todas las inspecciones, Excel y fotos de <strong>{toDelete?.project.cliente}</strong> — {toDelete?.project.centro} guardados en
              este navegador. Esta acción no se puede deshacer.
            </AlertDialogDescription>
          </AlertDialogHeader>
          <AlertDialogFooter>
            <AlertDialogCancel>Cancelar</AlertDialogCancel>
            <AlertDialogAction className="bg-destructive text-white hover:bg-destructive/90" onClick={confirmDelete}>
              Eliminar
            </AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>
    </AppShell>
  );
}
