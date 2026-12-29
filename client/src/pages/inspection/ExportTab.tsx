import { Switch } from "@/components/ui/switch";
import { Button } from "@/components/ui/button";
import { compareInspections } from "@/lib/compare";
import * as db from "@/lib/db";
import { DEFAULT_EXPORT_OPTIONS, buildExportWorkbook, exportFilename, workbookToBlob, type ExportOptions } from "@/lib/excel";
import { downloadBlob } from "@/lib/images";
import type { Inspection, Project, StoredFile } from "@/lib/types";
import { cn } from "@/lib/utils";
import { CheckCircle2, Download, FileSpreadsheet, Loader2, TriangleAlert } from "lucide-react";
import { useMemo, useState } from "react";
import { toast } from "sonner";

interface Props {
  project: Project;
  inspection: Inspection;
  prev: Inspection | null;
  workFile: StoredFile | null;
  prevFile: StoredFile | null;
  photoCount: number;
  setTab: (tab: string) => void;
}

const OPTION_DEFS: { key: keyof ExportOptions; label: string; hint: string; needs?: "prev" | "photos" | "excel" }[] = [
  { key: "includeSummary", label: "Hoja «ITE Resumen»", hint: "Datos del centro, recuentos por severidad, estado, cambios y zonas." },
  { key: "includeCompare", label: "Hoja «ITE Comparativa»", hint: "Daños nuevos, persistentes, empeorados, mejorados y reparados respecto al año anterior.", needs: "prev" },
  { key: "includeRegistry", label: "Hoja «ITE Registro daños»", hint: "Todos los daños con severidad, estado, comparativa y fotos incrustadas.", needs: "photos" },
  { key: "includePhotoSheet", label: "Hoja «ITE Fotografías»", hint: "Galería con todas las fotos de la inspección y su descripción.", needs: "photos" },
  { key: "includeExcelChanges", label: "Hoja «ITE Cambios Excel»", hint: "Lista celda a celda de las diferencias con el Excel del año anterior.", needs: "prev" },
  { key: "includePhotos", label: "Incrustar fotos", hint: "Fotos ancladas a celdas y fotos de daños dentro del Excel." },
  { key: "highlightChanges", label: "Resaltar cambios", hint: "Celdas editadas en amarillo y celdas distintas al Excel anterior en azul." },
];

export default function ExportTab({ project, inspection, prev, workFile, prevFile, photoCount, setTab }: Props) {
  const [options, setOptions] = useState<ExportOptions>(DEFAULT_EXPORT_OPTIONS);
  const [busy, setBusy] = useState<string | null>(null);
  const [done, setDone] = useState<{ name: string; sheets: string[]; size: number; diff: number } | null>(null);

  const comparisons = useMemo(() => (prev ? compareInspections(prev, inspection) : null), [prev, inspection]);
  const changes = comparisons ? comparisons.filter(c => c.type !== "persistente" && c.type !== "por_revisar").length : 0;
  const filename = exportFilename(project, inspection);

  const available = (needs?: "prev" | "photos" | "excel") => {
    if (needs === "prev") return !!(prev && prevFile);
    if (needs === "photos") return photoCount > 0;
    if (needs === "excel") return !!workFile;
    return true;
  };

  const generate = async () => {
    setBusy("Preparando…");
    setDone(null);
    try {
      const photos = options.includePhotos ? await db.listPhotos(inspection.id) : [];
      const { wb, diff, sheets } = await buildExportWorkbook({
        project,
        inspection,
        prevInspection: prev,
        workBuffer: workFile ? workFile.buffer.slice(0) : null,
        prevBuffer: prevFile ? prevFile.buffer.slice(0) : null,
        workName: workFile?.name ?? null,
        photos,
        options,
        onProgress: setBusy,
      });
      setBusy("Escribiendo el archivo…");
      const blob = await workbookToBlob(wb);
      downloadBlob(blob, filename);
      setDone({ name: filename, sheets, size: blob.size, diff: diff.length });
      toast.success("Excel nuevo generado y descargado");
    } catch (err) {
      console.error(err);
      toast.error("No se pudo generar el Excel. Revisa el Excel de trabajo.");
    } finally {
      setBusy(null);
    }
  };

  return (
    <div className="grid gap-6 lg:grid-cols-[1fr_380px]">
      <section className="space-y-5">
        <div>
          <div className="mono-label text-muted-foreground">Generar el Excel de la ITE {inspection.year}</div>
          <h2 className="mt-1 font-mono text-xl font-semibold">{filename}</h2>
        </div>

        <div className="border border-border bg-card">
          <div className="grid grid-cols-2 divide-x divide-border border-b border-border sm:grid-cols-4">
            {[
              { label: "Excel base", value: workFile ? "Subido" : "Nuevo" },
              { label: "Celdas editadas", value: Object.values(inspection.cellEdits).reduce((n, s) => n + Object.keys(s).length, 0) },
              { label: "Daños", value: inspection.elements.length },
              { label: "Fotos", value: photoCount },
            ].map(k => (
              <div key={k.label} className="p-3">
                <div className="mono-label text-muted-foreground">{k.label}</div>
                <div className="font-mono text-xl font-semibold">{k.value}</div>
              </div>
            ))}
          </div>
          <ul className="divide-y divide-border text-sm">
            <li className="flex items-center justify-between gap-3 p-3">
              <span>Excel de trabajo</span>
              <span className={cn("min-w-0 truncate text-right", workFile ? "text-foreground" : "text-[#9C3A08]")}>{workFile ? workFile.name : "Sin Excel: se generará un libro nuevo con «Datos ITE»"}</span>
            </li>
            <li className="flex items-center justify-between gap-3 p-3">
              <span>Excel de referencia {prev ? `(ITE ${prev.year})` : ""}</span>
              <span className={cn("min-w-0 truncate text-right", prevFile ? "text-foreground" : "text-muted-foreground")}>{prevFile ? prevFile.name : "—"}</span>
            </li>
            <li className="flex items-center justify-between gap-3 p-3">
              <span>Cambios en daños vs {prev?.year ?? "año anterior"}</span>
              <span className="font-mono font-semibold">{comparisons ? changes : "—"}</span>
            </li>
            {!workFile && (
              <li className="flex items-start gap-2 bg-[#FDF0E7] p-3 text-xs text-[#9C3A08]">
                <TriangleAlert className="mt-0.5 h-4 w-4 shrink-0" />
                <span>
                  Aún no hay Excel subido.{" "}
                  <button className="underline" onClick={() => setTab("excel")}>Subir el Excel anterior o una plantilla</button> para actualizarlo, o genera un libro nuevo.
                </span>
              </li>
            )}
          </ul>
        </div>

        <fieldset className="border border-border bg-card">
          <legend className="mono-label px-2 text-muted-foreground">Contenido del Excel</legend>
          <ul className="divide-y divide-border">
            {OPTION_DEFS.map(o => {
              const ok = available(o.needs);
              return (
                <li key={o.key} className={cn("flex items-start justify-between gap-4 p-3", !ok && "opacity-55")}>
                  <div>
                    <div className="text-sm font-medium">{o.label}</div>
                    <div className="text-xs text-muted-foreground">
                      {o.hint}
                      {!ok && (o.needs === "prev" ? " · requiere inspección y Excel del año anterior" : o.needs === "photos" ? " · sin fotos todavía" : "")}
                    </div>
                  </div>
                  <Switch
                    checked={options[o.key] && ok}
                    disabled={!ok}
                    onCheckedChange={v => setOptions(prevO => ({ ...prevO, [o.key]: v }))}
                  />
                </li>
              );
            })}
          </ul>
        </fieldset>
      </section>

      <aside className="space-y-4 lg:sticky lg:top-24 lg:self-start">
        <div className="border border-border bg-card">
          <div className="hazard-stripe h-1.5" />
          <div className="space-y-3 p-5">
            <Button className="h-12 w-full text-base" onClick={generate} disabled={!!busy}>
              {busy ? <Loader2 className="h-4 w-4 animate-spin" /> : <Download className="h-4 w-4" />}
              {busy ? busy : "Generar Excel nuevo"}
            </Button>
            <p className="text-xs text-muted-foreground">
              Se descarga al móvil u ordenador. El Excel de trabajo original no se modifica: cada exportación parte de él y aplica las ediciones y fotos guardadas.
            </p>
          </div>
        </div>

        {done && (
          <div className="border border-[#9CC9A0] bg-[#E9F4EA] p-4 text-sm">
            <div className="flex items-center gap-2 font-semibold text-[#1E5B22]">
              <CheckCircle2 className="h-4 w-4" /> Excel generado
            </div>
            <p className="mt-1 break-all text-xs text-[#1E5B22]/80">{done.name} · {(done.size / 1024 / 1024).toFixed(1)} MB · {done.diff} diferencias vs Excel anterior</p>
            <div className="mt-2 flex flex-wrap gap-1">
              {done.sheets.map(s => (
                <span key={s} className="inline-flex items-center gap-1 border border-[#9CC9A0] bg-white/60 px-1.5 py-0.5 text-[11px] text-[#1E5B22]">
                  <FileSpreadsheet className="h-3 w-3" /> {s}
                </span>
              ))}
            </div>
          </div>
        )}

        <div className="border border-dashed border-input p-4 text-xs text-muted-foreground">
          <p className="mono-label mb-1.5 text-foreground">Qué incluye el Excel</p>
          <ul className="list-disc space-y-1 pl-4">
            <li>Tu Excel de trabajo con los datos nuevos (o el del año anterior actualizado).</li>
            <li>Fotos ancladas en las celdas donde las insertaste.</li>
            <li>Celdas editadas resaltadas en amarillo y diferentes al año anterior en azul.</li>
            <li>Hojas nuevas «ITE …» al principio del libro con el resumen y la comparativa.</li>
          </ul>
        </div>
      </aside>
    </div>
  );
}
