import { Kpi } from "@/components/ui-bits";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Textarea } from "@/components/ui/textarea";
import { compareInspections } from "@/lib/compare";
import { CHANGE_TYPES, SEVERITY_ORDER, severityInfo, type Inspection, type Project, type StoredFile } from "@/lib/types";
import { cn } from "@/lib/utils";
import { ArrowRight, Camera, CheckCircle2, Circle, FileSpreadsheet, GitCompare, ClipboardList } from "lucide-react";
import { useMemo } from "react";

interface Props {
  project: Project;
  inspection: Inspection;
  prev: Inspection | null;
  workFile: StoredFile | null;
  photoCount: number;
  update: (fn: (i: Inspection) => Inspection) => void;
  setTab: (tab: string) => void;
}

export default function SummaryTab({ project, inspection, prev, workFile, photoCount, update, setTab }: Props) {
  const elements = inspection.elements;
  const active = elements.filter(e => e.estado === "abierto" || e.estado === "por_revisar");
  const comparisons = useMemo(() => (prev ? compareInspections(prev, inspection) : null), [prev, inspection]);

  const zonas = useMemo(() => {
    const map = new Map<string, Record<string, number>>();
    for (const e of elements) {
      const z = e.zona.trim() || "—";
      const row = map.get(z) ?? { rojo: 0, naranja: 0, amarillo: 0, verde: 0, total: 0, reparados: 0 };
      if (e.estado === "abierto" || e.estado === "por_revisar") {
        row[e.severidad]++;
        row.total++;
      } else row.reparados++;
      map.set(z, row);
    }
    return Array.from(map.entries()).sort((a, b) => a[0].localeCompare(b[0], "es", { numeric: true }));
  }, [elements]);

  const maxTotal = Math.max(1, ...zonas.map(([, r]) => r.total));
  const edits = Object.values(inspection.cellEdits).reduce((n, s) => n + Object.keys(s).length, 0);

  const checklist = [
    { done: !!workFile, label: "Excel subido", hint: workFile?.name ?? "Sube el Excel anterior o la plantilla", tab: "excel", icon: FileSpreadsheet },
    { done: elements.length > 0, label: "Daños registrados", hint: `${elements.length} registros`, tab: "elements", icon: ClipboardList },
    { done: photoCount > 0, label: "Fotografías", hint: `${photoCount} fotos`, tab: "photos", icon: Camera },
    { done: !prev || !elements.some(e => e.estado === "por_revisar"), label: "Daños heredados revisados", hint: prev ? `${elements.filter(e => e.estado === "por_revisar").length} pendientes de ${prev.year}` : "No aplica (primera ITE)", tab: "elements", icon: GitCompare },
  ];

  return (
    <div className="space-y-6">
      <div className="grid grid-cols-2 gap-2 sm:grid-cols-4 lg:grid-cols-6">
        {SEVERITY_ORDER.map(s => (
          <Kpi key={s} label={severityInfo(s).short} value={active.filter(e => e.severidad === s).length} accent={severityInfo(s).color} hint="daños activos" onClick={() => setTab("elements")} />
        ))}
        <Kpi label="Por revisar" value={elements.filter(e => e.estado === "por_revisar").length} hint={prev ? `heredados de ${prev.year}` : "—"} onClick={() => setTab("elements")} />
        <Kpi label="Celdas Excel" value={edits} hint={workFile ? "editadas este año" : "sin Excel"} onClick={() => setTab("excel")} />
      </div>

      {prev && comparisons && (
        <div className="border border-border bg-card">
          <div className="flex items-center justify-between border-b border-border px-4 py-3">
            <div className="mono-label text-muted-foreground">Cambios respecto a ITE {prev.year}</div>
            <Button size="sm" variant="ghost" onClick={() => setTab("compare")}>Ver comparativa <ArrowRight className="h-3.5 w-3.5" /></Button>
          </div>
          <div className="grid grid-cols-3 divide-x divide-border sm:grid-cols-6">
            {CHANGE_TYPES.filter(t => t.id !== "no_localizado").map(t => {
              const n = comparisons.filter(c => c.type === t.id).length;
              return (
                <button key={t.id} onClick={() => setTab("compare")} className="flex flex-col items-start gap-0.5 p-3 text-left hover:bg-muted/40">
                  <span className="flex items-center gap-1.5 text-xs text-muted-foreground">
                    <span className="h-2 w-2 rounded-full" style={{ backgroundColor: t.color }} />
                    {t.label}
                  </span>
                  <span className="font-mono text-xl font-semibold" style={{ color: n ? t.color : undefined }}>{n}</span>
                </button>
              );
            })}
          </div>
        </div>
      )}

      <div className="grid gap-6 lg:grid-cols-[1fr_380px]">
        <section className="border border-border bg-card">
          <div className="border-b border-border px-4 py-3">
            <div className="mono-label text-muted-foreground">01 · Datos de la inspección</div>
          </div>
          <div className="grid gap-4 p-4 sm:grid-cols-2">
            <div className="grid gap-1.5">
              <Label className="mono-label text-muted-foreground" htmlFor="s-fecha">Fecha de inspección</Label>
              <Input id="s-fecha" type="date" value={inspection.fecha} onChange={e => update(i => ({ ...i, fecha: e.target.value }))} />
            </div>
            <div className="grid gap-1.5">
              <Label className="mono-label text-muted-foreground" htmlFor="s-tec">Inspector</Label>
              <Input id="s-tec" value={inspection.tecnico} onChange={e => update(i => ({ ...i, tecnico: e.target.value }))} placeholder="Nombre" />
            </div>
            <div className="grid gap-1.5 sm:col-span-2">
              <Label className="mono-label text-muted-foreground" htmlFor="s-notas">Notas generales del almacén</Label>
              <Textarea id="s-notas" rows={4} value={inspection.notas} onChange={e => update(i => ({ ...i, notas: e.target.value }))} placeholder="Estado general, cambios de estructura, alturas, portapalés, pasillos, observaciones para el cliente…" />
            </div>
            <div className="grid gap-1.5 sm:col-span-2">
              <Label className="mono-label text-muted-foreground">Datos del expediente</Label>
              <div className="grid gap-x-6 gap-y-1 border bg-muted/30 p-3 text-sm sm:grid-cols-2">
                <span className="text-muted-foreground">Cliente: <span className="text-foreground">{project.cliente}</span></span>
                <span className="text-muted-foreground">Centro: <span className="text-foreground">{project.centro}</span></span>
                <span className="text-muted-foreground sm:col-span-2">Dirección: <span className="text-foreground">{project.direccion || "—"}</span></span>
                <span className="text-muted-foreground sm:col-span-2">Normativa: <span className="text-foreground">{project.normas}</span></span>
              </div>
            </div>
          </div>
        </section>

        <aside className="space-y-4">
          <div className="border border-border bg-card">
            <div className="border-b border-border px-4 py-3">
              <div className="mono-label text-muted-foreground">02 · Checklist</div>
            </div>
            <ul className="divide-y divide-border">
              {checklist.map(c => (
                <li key={c.label}>
                  <button onClick={() => setTab(c.tab)} className="flex w-full items-center gap-3 p-3 text-left hover:bg-muted/40">
                    {c.done ? <CheckCircle2 className="h-5 w-5 shrink-0 text-[#2E7D32]" /> : <Circle className="h-5 w-5 shrink-0 text-muted-foreground/50" />}
                    <span className="min-w-0 flex-1">
                      <span className={cn("block text-sm font-medium", c.done && "text-muted-foreground line-through decoration-muted-foreground/40")}>{c.label}</span>
                      <span className="block truncate text-xs text-muted-foreground">{c.hint}</span>
                    </span>
                    <ArrowRight className="h-3.5 w-3.5 text-muted-foreground" />
                  </button>
                </li>
              ))}
            </ul>
          </div>
          <Button className="h-11 w-full" onClick={() => setTab("export")}>
            Generar Excel nuevo <ArrowRight className="h-4 w-4" />
          </Button>
        </aside>
      </div>

      <section className="border border-border bg-card">
        <div className="flex items-center justify-between border-b border-border px-4 py-3">
          <div className="mono-label text-muted-foreground">03 · Daños activos por zona</div>
          <Button size="sm" variant="ghost" onClick={() => setTab("elements")}>Toma de datos <ArrowRight className="h-3.5 w-3.5" /></Button>
        </div>
        {zonas.length === 0 ? (
          <p className="p-4 text-sm text-muted-foreground">Sin daños registrados todavía.</p>
        ) : (
          <div className="divide-y divide-border">
            {zonas.map(([z, r]) => (
              <div key={z} className="grid grid-cols-[80px_1fr_40px] items-center gap-3 px-4 py-2 text-sm">
                <span className="truncate font-mono text-xs font-semibold">Zona {z}</span>
                <div className="flex h-3 w-full overflow-hidden bg-muted">
                  {SEVERITY_ORDER.map(s => (
                    <div key={s} style={{ width: `${(r[s] / maxTotal) * 100}%`, backgroundColor: severityInfo(s).color }} title={`${severityInfo(s).short}: ${r[s]}`} />
                  ))}
                </div>
                <span className="text-right font-mono text-sm">{r.total}</span>
              </div>
            ))}
            <div className="flex flex-wrap gap-4 px-4 py-2 text-[11px] text-muted-foreground">
              {SEVERITY_ORDER.map(s => (
                <span key={s} className="flex items-center gap-1.5"><span className="h-2 w-2 rounded-full" style={{ backgroundColor: severityInfo(s).color }} />{severityInfo(s).short}</span>
              ))}
            </div>
          </div>
        )}
      </section>
    </div>
  );
}
