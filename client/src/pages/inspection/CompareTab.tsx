import { PhotoImg } from "@/components/PhotoImg";
import { PhotoLightbox, type ViewerState } from "@/components/PhotoLightbox";
import { ChangeChip, Kpi, SeverityChip, StatusChip } from "@/components/ui-bits";
import { Button } from "@/components/ui/button";
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "@/components/ui/select";
import { compareInspections, diffWorkbooks, type ExcelDiffRow } from "@/lib/compare";
import * as db from "@/lib/db";
import { applyCellEdits, loadWorkbook, removeResultSheets } from "@/lib/excel";
import { CHANGE_TYPES, SEVERITIES, type ChangeType, type Inspection } from "@/lib/types";
import { cn } from "@/lib/utils";
import { ArrowRight, FileSpreadsheet, GitCompare, Loader2 } from "lucide-react";
import { useEffect, useMemo, useState } from "react";
import { toast } from "sonner";

interface Props {
  inspection: Inspection;
  prev: Inspection | null;
  prevOptions: Inspection[];
  onChangePrev: (prevId: string) => Promise<void>;
  onImportPrev: (file: File) => Promise<void>;
}

const VISIBLE_TYPES = CHANGE_TYPES.filter(t => t.id !== "no_localizado");

export default function CompareTab({ inspection, prev, prevOptions, onChangePrev, onImportPrev }: Props) {
  const [fType, setFType] = useState<ChangeType | null>(null);
  const [viewer, setViewer] = useState<ViewerState | null>(null);
  const [diff, setDiff] = useState<ExcelDiffRow[] | null>(null);
  const [diffBusy, setDiffBusy] = useState(false);
  const [diffShown, setDiffShown] = useState(100);

  const comparisons = useMemo(() => (prev ? compareInspections(prev, inspection) : null), [prev, inspection]);
  useEffect(() => setDiff(null), [prev?.id]);

  const counts = useMemo(() => {
    const c: Record<string, number> = {};
    comparisons?.forEach(x => (c[x.type] = (c[x.type] ?? 0) + 1));
    return c;
  }, [comparisons]);

  const rows = useMemo(() => {
    if (!comparisons) return [];
    const list = comparisons.filter(c => c.type !== "no_localizado");
    return fType ? list.filter(c => c.type === fType) : list;
  }, [comparisons, fType]);

  const runDiff = async () => {
    setDiffBusy(true);
    try {
      const work = await db.getExcelFile(inspection.id, "work");
      const prevFile = await db.getExcelFile(inspection.id, "prev") ?? (prev ? await db.getExcelFile(prev.id, "work") : undefined);
      if (!work) {
        toast.error("Sube el Excel de trabajo de esta inspección para compararlo");
        return;
      }
      if (!prevFile) {
        toast.error(`No hay Excel de la inspección ${prev?.year ?? "anterior"}`);
        return;
      }
      const [prevWb, curWb] = await Promise.all([loadWorkbook(prevFile.buffer.slice(0)), loadWorkbook(work.buffer.slice(0))]);
      removeResultSheets(prevWb);
      removeResultSheets(curWb);
      if (prev) applyCellEdits(prevWb, prev.cellEdits, { highlight: false });
      applyCellEdits(curWb, inspection.cellEdits, { highlight: false });
      setDiff(diffWorkbooks(prevWb, curWb));
    } catch (err) {
      console.error(err);
      toast.error("No se pudieron comparar los Excel");
    } finally {
      setDiffBusy(false);
    }
  };

  if (!prev || !comparisons) {
    return (
      <div className="paper-grid border border-dashed border-input bg-card/60 p-8">
        <GitCompare className="h-8 w-8 text-primary" />
        <h3 className="mt-3 font-semibold">Falta la ITE anterior</h3>
        <p className="mt-1 max-w-lg text-sm text-muted-foreground">
          Sube el Excel de la ITE del año pasado (Anexo II). Sus no conformidades pasarán a esta inspección como «Por revisar» y aquí verás las que
          continúan, las reparadas y las nuevas. Si es tu primera ITE, no hace falta.
        </p>
        <label className="mt-4 inline-flex cursor-pointer items-center gap-2 border border-primary bg-primary px-4 py-2 text-sm font-medium text-primary-foreground">
          <FileSpreadsheet className="h-4 w-4" /> Subir ITE anterior (.xlsx)
          <input
            type="file"
            accept=".xlsx"
            className="hidden"
            onChange={e => {
              const f = e.target.files?.[0];
              e.target.value = "";
              if (f) onImportPrev(f);
            }}
          />
        </label>
      </div>
    );
  }

  const otherPrev = prevOptions.filter(o => o.id !== inspection.id);

  return (
    <div className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <div className="mono-label text-muted-foreground">Comparativa anual</div>
          <h2 className="font-mono text-xl font-semibold">
            ITE {prev.year} <ArrowRight className="inline h-4 w-4 text-primary" /> ITE {inspection.year}
          </h2>
        </div>
        {otherPrev.length > 0 && (
          <Select
            value={prev.id}
            onValueChange={async v => {
              if (v !== prev.id) {
                await onChangePrev(v);
                toast.success("Referencia de comparación actualizada");
              }
            }}
          >
            <SelectTrigger className="w-60 bg-card"><SelectValue /></SelectTrigger>
            <SelectContent>
              {otherPrev.map(o => (
                <SelectItem key={o.id} value={o.id}>Comparar con ITE {o.year}</SelectItem>
              ))}
            </SelectContent>
          </Select>
        )}
      </div>

      <div className="grid grid-cols-2 gap-2 sm:grid-cols-3 lg:grid-cols-6">
        {VISIBLE_TYPES.map(t => (
          <Kpi
            key={t.id}
            label={t.label}
            value={counts[t.id] ?? 0}
            accent={t.color}
            active={fType === t.id}
            onClick={() => setFType(fType === t.id ? null : t.id)}
          />
        ))}
      </div>

      <p className="text-xs text-muted-foreground">
        {VISIBLE_TYPES.map(t => `${t.label}: ${t.description}`).join(" ")} «Reparado» incluye los daños del año anterior que ya no se registran.
      </p>

      <div className="overflow-x-auto border border-border bg-card">
        <table className="w-full min-w-[760px] text-sm">
          <thead>
            <tr className="border-b border-border bg-muted/50 text-left">
              <th className="mono-label px-3 py-2 font-medium text-muted-foreground">Cambio</th>
              <th className="mono-label px-3 py-2 font-medium text-muted-foreground">Ubicación</th>
              <th className="mono-label px-3 py-2 font-medium text-muted-foreground">Daño {prev.year}</th>
              <th className="mono-label px-3 py-2 font-medium text-muted-foreground">Daño {inspection.year}</th>
              <th className="mono-label px-3 py-2 font-medium text-muted-foreground">Fotos</th>
            </tr>
          </thead>
          <tbody>
            {rows.map((c, i) => {
              const base = c.current ?? c.previous!;
              return (
                <tr key={c.current?.id ?? c.previous?.id ?? i} className="border-b border-border/70 align-top last:border-0">
                  <td className="px-3 py-2.5"><ChangeChip type={c.type} size="sm" /></td>
                  <td className="px-3 py-2.5">
                    <div className="font-mono text-xs font-semibold">
                      Z{base.zona} · E{base.estanteria} · N{base.nivel}{base.ubicacion ? ` · U${base.ubicacion}` : ""}
                    </div>
                    <div className="text-xs text-muted-foreground">{base.componente}</div>
                  </td>
                  <td className="px-3 py-2.5">
                    {c.previous ? (
                      <div className="flex flex-wrap items-center gap-1.5">
                        <span>{c.previous.dano}</span>
                        <SeverityChip severity={c.previous.severidad} size="sm" />
                      </div>
                    ) : (
                      <span className="text-muted-foreground">—</span>
                    )}
                  </td>
                  <td className="px-3 py-2.5">
                    {c.current ? (
                      <div className="space-y-1">
                        <div className="flex flex-wrap items-center gap-1.5">
                          <span className={cn(c.type === "reparado" && "text-muted-foreground")}>{c.current.dano}</span>
                          <SeverityChip severity={c.current.severidad} size="sm" />
                        </div>
                        <StatusChip status={c.current.estado} size="sm" />
                      </div>
                    ) : (
                      <span className="text-xs text-muted-foreground">No registrado este año</span>
                    )}
                  </td>
                  <td className="px-3 py-2.5">
                    <div className="flex items-center gap-1">
                      {c.previous?.photoIds[0] && (
                        <button onClick={() => setViewer({ ids: c.previous!.photoIds, index: 0 })} className="relative overflow-hidden border border-border opacity-70">
                          <PhotoImg photoId={c.previous.photoIds[0]} className="h-10 w-14" />
                          <span className="absolute bottom-0 left-0 bg-black/60 px-1 font-mono text-[9px] text-white">{prev.year}</span>
                        </button>
                      )}
                      {c.current?.photoIds[0] && (
                        <button onClick={() => setViewer({ ids: c.current!.photoIds, index: 0 })} className="relative overflow-hidden border border-border">
                          <PhotoImg photoId={c.current.photoIds[0]} className="h-10 w-14" />
                          <span className="absolute bottom-0 left-0 bg-primary px-1 font-mono text-[9px] text-white">{inspection.year}</span>
                        </button>
                      )}
                      {!c.previous?.photoIds.length && !c.current?.photoIds.length && <span className="text-xs text-muted-foreground/60">—</span>}
                    </div>
                  </td>
                </tr>
              );
            })}
            {rows.length === 0 && (
              <tr>
                <td colSpan={5} className="px-3 py-8 text-center text-sm text-muted-foreground">Ningún cambio de este tipo.</td>
              </tr>
            )}
          </tbody>
        </table>
      </div>

      {/* Diferencias de Excel */}
      <div className="border border-border bg-card">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-border p-4">
          <div className="flex items-center gap-2">
            <FileSpreadsheet className="h-4 w-4 text-primary" />
            <h3 className="font-semibold">Cambios en el Excel respecto a {prev.year}</h3>
          </div>
          <div className="flex items-center gap-2">
            {diff && (
              <div className="flex flex-wrap gap-2 text-xs text-muted-foreground">
                {(["modificado", "nuevo", "eliminado"] as const).map(t => (
                  <span key={t}>
                    {t}: <strong className="font-mono text-foreground">{diff.filter(d => d.type === t).length}</strong>
                  </span>
                ))}
              </div>
            )}
            <Button size="sm" variant="outline" onClick={runDiff} disabled={diffBusy}>
              {diffBusy ? <Loader2 className="h-3.5 w-3.5 animate-spin" /> : <GitCompare className="h-3.5 w-3.5" />}
              {diff ? "Recalcular" : "Comparar Exceles"}
            </Button>
          </div>
        </div>
        {diff && diff.length === 0 && <div className="p-4 text-sm text-muted-foreground">El Excel de este año es idéntico al del año anterior (sin contar ediciones).</div>}
        {diff && diff.length > 0 && (
          <div className="overflow-x-auto">
            <table className="w-full text-xs">
              <thead>
                <tr className="border-b border-border bg-muted/50 text-left">
                  <th className="mono-label px-3 py-2 font-medium text-muted-foreground">Hoja</th>
                  <th className="mono-label px-3 py-2 font-medium text-muted-foreground">Celda</th>
                  <th className="mono-label px-3 py-2 font-medium text-muted-foreground">{prev.year}</th>
                  <th className="mono-label px-3 py-2 font-medium text-muted-foreground">{inspection.year}</th>
                </tr>
              </thead>
              <tbody>
                {diff.slice(0, diffShown).map((d, i) => (
                  <tr key={i} className="border-b border-border/60">
                    <td className="max-w-[180px] truncate px-3 py-1.5">{d.sheet}</td>
                    <td className="px-3 py-1.5 font-mono font-semibold">{d.cell}</td>
                    <td className="max-w-[260px] truncate px-3 py-1.5 text-muted-foreground">{d.previous || "(vacía)"}</td>
                    <td className="max-w-[260px] truncate bg-[#FFF59D]/50 px-3 py-1.5">{d.current || "(vacía)"}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            {diff.length > diffShown && (
              <button className="w-full border-t border-border p-2 text-xs text-primary hover:bg-muted/40" onClick={() => setDiffShown(n => n + 200)}>
                Mostrar más ({diff.length - diffShown} restantes)
              </button>
            )}
          </div>
        )}
        {!diff && !diffBusy && (
          <div className="p-4 text-sm text-muted-foreground">
            Compara celda a celda el Excel de trabajo con el Excel del año anterior. Las celdas editadas en esta app cuentan como cambios.
          </div>
        )}
      </div>

      <div className="grid gap-2 text-xs text-muted-foreground sm:grid-cols-4">
        {SEVERITIES.map(s => (
          <div key={s.id} className="flex items-center gap-2">
            <span className="h-2 w-2 rounded-full" style={{ backgroundColor: s.color }} />
            {s.label}
          </div>
        ))}
      </div>

      <PhotoLightbox viewer={viewer} onChange={setViewer} elements={[...inspection.elements, ...prev.elements]} />
    </div>
  );
}

