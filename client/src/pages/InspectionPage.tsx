import { AppShell } from "@/components/AppShell";
import { SectionLabel, formatBytes, formatDateIso } from "@/components/ui-bits";
import { Tabs, TabsContent, TabsList, TabsTrigger } from "@/components/ui/tabs";
import NotFound from "@/pages/NotFound";
import AnexoTab from "@/pages/inspection/AnexoTab";
import CompareTab from "@/pages/inspection/CompareTab";
import ElementsTab from "@/pages/inspection/ElementsTab";
import ExcelTab from "@/pages/inspection/ExcelTab";
import ExportTab from "@/pages/inspection/ExportTab";
import PhotosTab from "@/pages/inspection/PhotosTab";
import SummaryTab from "@/pages/inspection/SummaryTab";
import { compareInspections } from "@/lib/compare";
import * as db from "@/lib/db";
import { importPreviousIte } from "@/lib/previous";
import { toast } from "sonner";
import { SEVERITY_ORDER, severityInfo, type Inspection, type Project, type StoredFile } from "@/lib/types";
import { ChevronRight, Download, FileSpreadsheet } from "lucide-react";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { Link, useParams, useSearch } from "wouter";

const TABS = [
  { id: "resumen", label: "Resumen" },
  { id: "anexo", label: "Anexo II" },
  { id: "excel", label: "Excel" },
  { id: "elements", label: "Toma de datos" },
  { id: "compare", label: "Comparativa" },
  { id: "photos", label: "Fotos" },
  { id: "export", label: "Exportar" },
] as const;

type TabId = (typeof TABS)[number]["id"];

export default function InspectionPage() {
  const params = useParams<{ id: string; iid: string }>();
  const search = useSearch();
  const [project, setProject] = useState<Project | null | undefined>(undefined);
  const [insp, setInsp] = useState<Inspection | null | undefined>(undefined);
  const [prev, setPrev] = useState<Inspection | null>(null);
  const [prevOptions, setPrevOptions] = useState<Inspection[]>([]);
  const [workFile, setWorkFile] = useState<StoredFile | null>(null);
  const [prevFile, setPrevFile] = useState<StoredFile | null>(null);
  const [photoRev, setPhotoRev] = useState(0);
  const [photoCount, setPhotoCount] = useState(0);
  const [tab, setTabState] = useState<TabId>(() => {
    const t = new URLSearchParams(window.location.search).get("tab");
    return (TABS.find(x => x.id === t)?.id ?? "resumen") as TabId;
  });

  const [reload, setReload] = useState(0);
  const latest = useRef<Inspection | null>(null);
  const timer = useRef<number | undefined>(undefined);

  const flush = useCallback(() => {
    if (timer.current) {
      clearTimeout(timer.current);
      timer.current = undefined;
    }
    if (latest.current) {
      db.putInspection(latest.current);
      latest.current = null;
    }
  }, []);

  const update = useCallback(
    (fn: (i: Inspection) => Inspection) => {
      setInsp(prevInsp => {
        if (!prevInsp) return prevInsp;
        const next = fn(prevInsp);
        next.updatedAt = Date.now();
        latest.current = next;
        if (timer.current) clearTimeout(timer.current);
        timer.current = window.setTimeout(flush, 400);
        return next;
      });
    },
    [flush],
  );

  useEffect(() => () => flush(), [flush]);
  useEffect(() => {
    const onHide = () => flush();
    document.addEventListener("visibilitychange", onHide);
    window.addEventListener("pagehide", onHide);
    return () => {
      document.removeEventListener("visibilitychange", onHide);
      window.removeEventListener("pagehide", onHide);
    };
  }, [flush]);

  const refreshFiles = useCallback(async () => {
    if (!params.iid) return;
    setWorkFile((await db.getExcelFile(params.iid, "work")) ?? null);
    setPrevFile((await db.getExcelFile(params.iid, "prev")) ?? null);
  }, [params.iid]);

  const refreshPhotos = useCallback(async () => {
    setPhotoRev(r => r + 1);
    if (params.iid) setPhotoCount(await db.countPhotos(params.iid));
  }, [params.iid]);

  useEffect(() => {
    let alive = true;
    setProject(undefined);
    setInsp(undefined);
    (async () => {
      const p = await db.getProject(params.id);
      const i = await db.getInspection(params.iid);
      if (!alive) return;
      if (!p || !i || i.projectId !== p.id) {
        setProject(null);
        setInsp(null);
        return;
      }
      setProject(p);
      setInsp(i);
      const prevI = i.prevId ? await db.getInspection(i.prevId) : null;
      setPrev(prevI ?? null);
      const all = await db.listInspections(p.id);
      setPrevOptions(all.filter(x => x.id !== i.id));
      await refreshFiles();
      setPhotoCount(await db.countPhotos(i.id));
    })();
    return () => {
      alive = false;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [params.id, params.iid, reload]);

  useEffect(() => {
    const t = new URLSearchParams(search).get("tab");
    if (t && TABS.some(x => x.id === t)) setTabState(t as TabId);
  }, [search]);

  const setTab = (t: string) => {
    const id = (TABS.find(x => x.id === t)?.id ?? "resumen") as TabId;
    setTabState(id);
    const url = `${window.location.pathname}?tab=${id}`;
    window.history.replaceState(null, "", url);
  };

  const onChangePrev = async (prevId: string) => {
    const current = insp;
    const p = await db.getInspection(prevId);
    if (!p || !current) return;
    update(i => ({ ...i, prevId }));
    const pWork = await db.getExcelFile(p.id, "work");
    if (pWork) await db.putExcelFile(current.id, "prev", pWork.name, pWork.buffer.slice(0));
    else await db.deleteExcelFile(current.id, "prev");
    setPrev(p);
    await refreshFiles();
  };

  const onImportPrev = async (file: File) => {
    flush();
    try {
      const result = await importPreviousIte(params.iid, file);
      if (!result) {
        toast.error("No se reconocen no conformidades en ese Excel (se espera el formato Anexo II).");
        return;
      }
      toast.success(`ITE ${result.year} importada · ${result.count} no conformidades`);
      setReload(r => r + 1);
    } catch (err) {
      console.error(err);
      toast.error("No se pudo abrir el Excel. Debe ser .xlsx sin contraseña.");
    }
  };

  const counts = useMemo(() => {
    if (!insp) return null;
    const active = insp.elements.filter(e => e.estado === "abierto" || e.estado === "por_revisar");
    const changes = prev ? compareInspections(prev, insp).filter(c => c.type !== "persistente" && c.type !== "por_revisar").length : null;
    return { active, changes };
  }, [insp, prev]);

  if (project === null || insp === null) return <NotFound />;
  if (!project || !insp || !counts) {
    return (
      <AppShell>
        <div className="space-y-3">
          <div className="h-10 w-1/3 animate-pulse bg-muted" />
          <div className="h-40 animate-pulse bg-muted/60" />
        </div>
      </AppShell>
    );
  }

  const inspection = insp;

  return (
    <AppShell>
      <nav className="mono-label mb-4 flex items-center gap-1.5 overflow-hidden text-muted-foreground">
        <Link href="/" className="shrink-0 hover:text-foreground">Expedientes</Link>
        <ChevronRight className="h-3 w-3 shrink-0" />
        <Link href={`/proyecto/${project.id}`} className="truncate hover:text-foreground">{project.centro}</Link>
        <ChevronRight className="h-3 w-3 shrink-0" />
        <span className="shrink-0 text-foreground">ITE {inspection.year}</span>
      </nav>

      <header className="mb-5 border-b border-border pb-5">
        <div className="flex flex-wrap items-end justify-between gap-4">
          <div className="flex min-w-0 items-end gap-4">
            <div className="border border-primary bg-primary px-3 py-2 text-primary-foreground">
              <div className="mono-label opacity-80">ITE</div>
              <div className="font-mono text-3xl font-semibold leading-none">{inspection.year}</div>
            </div>
            <div className="min-w-0 pb-0.5">
              <SectionLabel title={project.centro} />
              <h1 className="truncate text-2xl font-semibold sm:text-3xl">{project.cliente}</h1>
            </div>
          </div>
          <button
            onClick={() => setTab("anexo")}
            className="inline-flex h-10 items-center gap-2 border border-primary bg-primary px-4 text-sm font-medium text-primary-foreground hover:bg-primary/90"
          >
            <Download className="h-4 w-4" /> Excel y PDF actualizados
          </button>
        </div>
        <div className="mt-4 flex flex-wrap items-center gap-x-5 gap-y-2 text-xs text-muted-foreground">
          <span>Fecha <strong className="font-mono text-foreground">{formatDateIso(inspection.fecha)}</strong></span>
          <span>Inspector <strong className="text-foreground">{inspection.tecnico || "—"}</strong></span>
          <span className="flex items-center gap-1">
            <FileSpreadsheet className="h-3.5 w-3.5" />
            {workFile ? <strong className="max-w-[220px] truncate text-foreground">{workFile.name}</strong> : <strong className="text-[#9C3A08]">Sin Excel</strong>}
            {workFile && <span>{formatBytes(workFile.size)}</span>}
          </span>
          {prev ? (
            <span>Referencia <strong className="font-mono text-foreground">ITE {prev.year}</strong></span>
          ) : (
            <span>Primera ITE del expediente</span>
          )}
          <span className="flex items-center gap-2">
            Activos <strong className="font-mono text-foreground">{counts.active.length}</strong>
            {SEVERITY_ORDER.map(s => (
              <span key={s} className="flex items-center gap-1" title={`${severityInfo(s).short}: ${counts.active.filter(e => e.severidad === s).length}`}>
                <span className="h-2 w-2 rounded-full" style={{ backgroundColor: severityInfo(s).color }} />
                <span className="font-mono text-foreground">{counts.active.filter(e => e.severidad === s).length}</span>
              </span>
            ))}
          </span>
          {counts.changes !== null && <span><strong className="font-mono text-foreground">{counts.changes}</strong> cambios vs {prev?.year}</span>}
          <span><strong className="font-mono text-foreground">{photoCount}</strong> fotos</span>
        </div>
      </header>

      <Tabs value={tab} onValueChange={setTab}>
        <div className="-mx-4 overflow-x-auto px-4 sm:mx-0 sm:px-0">
          <TabsList className="h-auto w-max justify-start gap-0 rounded-none border-b border-border bg-transparent p-0">
            {TABS.map(t => (
              <TabsTrigger
                key={t.id}
                value={t.id}
                className="rounded-none border-b-2 border-transparent px-3.5 py-2.5 text-sm data-[state=active]:border-primary data-[state=active]:bg-transparent data-[state=active]:text-primary data-[state=active]:shadow-none sm:px-4"
              >
                {t.label}
                {t.id === "elements" && <span className="ml-1.5 font-mono text-[11px] text-muted-foreground">{inspection.elements.length}</span>}
                {t.id === "photos" && <span className="ml-1.5 font-mono text-[11px] text-muted-foreground">{photoCount}</span>}
              </TabsTrigger>
            ))}
          </TabsList>
        </div>

        <TabsContent value="resumen" className="pt-5">
          <SummaryTab project={project} inspection={inspection} prev={prev} workFile={workFile} photoCount={photoCount} update={update} setTab={setTab} />
        </TabsContent>
        <TabsContent value="anexo" className="pt-5">
          <AnexoTab
            project={project}
            inspection={inspection}
            template={workFile ?? prevFile}
            photoRev={photoRev}
            update={update}
            onImportPrev={onImportPrev}
            notifyPhotosChanged={refreshPhotos}
          />
        </TabsContent>
        <TabsContent value="excel" className="pt-5">
          <ExcelTab
            key={`excel-${inspection.id}`}
            inspection={inspection}
            update={update}
            onPreviousImported={() => setReload(r => r + 1)}
            notifyPhotosChanged={() => {
              refreshPhotos();
              refreshFiles();
            }}
          />
        </TabsContent>
        <TabsContent value="elements" className="pt-5">
          <ElementsTab inspection={inspection} prev={prev} update={update} notifyPhotosChanged={refreshPhotos} />
        </TabsContent>
        <TabsContent value="compare" className="pt-5">
          <CompareTab inspection={inspection} prev={prev} prevOptions={[...(prev ? [prev] : []), ...prevOptions]} onChangePrev={onChangePrev} onImportPrev={onImportPrev} />
        </TabsContent>
        <TabsContent value="photos" className="pt-5">
          <PhotosTab inspection={inspection} update={update} photoRev={photoRev} notifyPhotosChanged={refreshPhotos} />
        </TabsContent>
        <TabsContent value="export" className="pt-5">
          <ExportTab
            project={project}
            inspection={inspection}
            prev={prev}
            workFile={workFile}
            prevFile={prevFile}
            photoCount={photoCount}
            setTab={setTab}
          />
        </TabsContent>
      </Tabs>
    </AppShell>
  );
}
