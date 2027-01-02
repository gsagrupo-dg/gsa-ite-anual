import { PhotoImg, PhotoPicker, storePhoto } from "@/components/PhotoImg";
import { HEADER_REFS, readTemplate, statusText } from "@/lib/anexo";
import { generateAnexo, groupByShelf, shelfCells, type TemplateShelf } from "@/lib/anexo-app";
import { getExcelFile, listPhotos, putExcelFile } from "@/lib/db";
import { applyReading, readNotes } from "@/lib/lectura";
import { openCredentials, useIa } from "@/components/CredentialsDialog";
import { findPhotos } from "@/lib/photo-time";
import { DEFECTS, type AnexoData, type AnexoFields, type AnexoShelf, type Inspection, type InspectionElement, type Photo, type Project, type Severity, type StoredFile } from "@/lib/types";
import { ambarVencido, pasarARojo } from "@/lib/ambar";
import { Eye, FileSpreadsheet, FileText, KeyRound, Plus, Sparkles, Trash2, Upload, X } from "lucide-react";
import { nanoid } from "nanoid";
import { lazy, Suspense, useEffect, useRef, useState } from "react";
import { toast } from "sonner";

const NotesViewer = lazy(() => import("./NotesViewer"));

const HEADER_LABELS: Record<string, string> = {
  C8: "Zona", C9: "Estantería nº", C10: "Nº módulos", F10: "Distribución", N8: "Tipo", K9: "Sencilla / doble",
  C13: "Altura", E13: "Anchura", H13: "Perfil bastidor", M13: "Perfil larguero", O13: "Longitud larguero",
  C17: "Suelo", D17: "1º", E17: "2º", F17: "3º", G17: "4º", H17: "5º", I17: "6º",
};

const input = "h-9 w-full min-w-0 border border-input bg-card px-2 text-sm";
const button = "inline-flex h-9 items-center gap-2 border border-input bg-card px-3 text-sm font-medium hover:border-foreground/40 disabled:opacity-60";
const primary = "inline-flex h-10 items-center gap-2 border border-primary bg-primary px-4 text-sm font-medium text-primary-foreground hover:bg-primary/90 disabled:opacity-60";

function Field({ label, value, onChange, list }: { label: string; value: string; onChange: (v: string) => void; list?: string }) {
  return (
    <label className="min-w-0">
      <span className="mono-label text-muted-foreground">{label}</span>
      <input className={input} value={value} list={list} onChange={e => onChange(e.target.value)} />
    </label>
  );
}

/** Fotos elegidas y casilla para añadirlas escribiendo su número o su hora. */
function PhotoRefs({ photos, ids, onChange, single, label }: {
  photos: Photo[];
  ids: string[];
  onChange: (ids: string[]) => void;
  single?: boolean;
  label: string;
}) {
  const [text, setText] = useState("");
  const add = () => {
    const found = findPhotos(photos, text);
    if (!found.length) {
      toast.error(`No hay ninguna foto «${text}». Súbela primero.`);
      return;
    }
    onChange(single ? [found[0].id] : Array.from(new Set([...ids, ...found.map(p => p.id)])));
    setText("");
  };
  return (
    <div className="flex flex-wrap items-center gap-2">
      <span className="mono-label text-muted-foreground">{label}</span>
      {ids.map(id => (
        <span key={id} className="relative">
          <PhotoImg photoId={id} className="h-14 w-14 border border-border" />
          <button type="button" aria-label="Quitar foto" onClick={() => onChange(ids.filter(x => x !== id))} className="absolute -right-1.5 -top-1.5 border border-border bg-card">
            <X className="h-3.5 w-3.5" />
          </button>
        </span>
      ))}
      <input
        className="h-9 w-44 border border-input bg-card px-2 text-sm"
        placeholder="Nº (0292) u hora"
        value={text}
        onChange={e => setText(e.target.value)}
        onKeyDown={e => e.key === "Enter" && add()}
      />
      <button type="button" className={button} disabled={!text.trim()} onClick={add}>
        Poner
      </button>
    </div>
  );
}

export default function AnexoTab({ project, inspection, template, photoRev, update, onImportPrev, notifyPhotosChanged }: {
  project: Project;
  inspection: Inspection;
  template: StoredFile | null;
  photoRev: number;
  update: (fn: (i: Inspection) => Inspection) => void;
  onImportPrev: (file: File) => Promise<void>;
  notifyPhotosChanged: () => void;
}) {
  const [photos, setPhotos] = useState<Photo[]>([]);
  const [sheets, setSheets] = useState<TemplateShelf[] | null>(null);
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const [notes, setNotes] = useState<StoredFile | null>(null);
  const [showNotes, setShowNotes] = useState(false);

  useEffect(() => {
    let alive = true;
    getExcelFile(inspection.id, "notes").then(f => alive && setNotes(f ?? null));
    return () => {
      alive = false;
    };
  }, [inspection.id]);

  const ia = useIa();
  const [reading, setReading] = useState("");
  const [result, setResult] = useState<{ summary: string; dudas: string[] } | null>(null);

  // «Actualizar ITE» llega con ?leer=1: se lee una sola vez, cuando todo está cargado.
  const autoStarted = useRef(false);
  const autoReadRef = useRef<(() => void) | null>(null);
  useEffect(() => {
    if (autoStarted.current || !autoReadRef.current || !new URLSearchParams(window.location.search).has("leer")) return;
    autoStarted.current = true;
    window.history.replaceState(null, "", `${window.location.pathname}?tab=anexo`);
    if (ia.key) autoReadRef.current();
  });

  const uploadNotes = async (file: File) => {
    try {
      setNotes(await putExcelFile(inspection.id, "notes", file.name, await file.arrayBuffer()));
      setShowNotes(true);
    } catch (err) {
      console.error(err);
      toast.error("No se pudo guardar el PDF.");
    }
  };

  useEffect(() => {
    listPhotos(inspection.id).then(setPhotos);
  }, [inspection.id, photoRev]);

  // Estanterías del Excel anterior; las nuevas que haya añadido el usuario se conservan.
  useEffect(() => {
    if (!template) return;
    let alive = true;
    readTemplate(template.buffer.slice(0))
      .then(t => {
        if (!alive) return;
        if (!t.shelves.length) {
          setError("Ese Excel no es un Anexo II: no tiene hojas de estantería.");
          return;
        }
        setError("");
        setSheets(t.shelves);
        update(i => {
          const old = i.anexo?.shelves ?? [];
          const shelves: AnexoShelf[] = [
            ...t.shelves.map(s => old.find(o => o.sheet === s.sheet) ?? { id: nanoid(8), sheet: s.sheet, cells: {} }),
            ...old.filter(o => o.sheet === null),
          ];
          return { ...i, anexo: { ...i.anexo, informe: i.anexo?.informe ?? t.informe, shelves } };
        });
      })
      .catch(() => alive && setError("No se pudo abrir el Excel. Debe ser .xlsx sin contraseña."));
    return () => {
      alive = false;
    };
  }, [template, update]);

  const upload = (
    <label className={button}>
      <Upload className="h-4 w-4" /> Subir el Excel del año anterior
      <input
        type="file"
        accept=".xlsx"
        className="hidden"
        onChange={e => {
          const file = e.target.files?.[0];
          e.target.value = "";
          if (file) onImportPrev(file);
        }}
      />
    </label>
  );

  autoReadRef.current = null;

  if (!template || error || !sheets || !inspection.anexo) {
    return (
      <div className="space-y-3 border border-dashed border-border p-6">
        <p className="font-medium">{error || (template ? "Leyendo el Excel…" : "Falta el Excel del año anterior")}</p>
        <p className="text-sm text-muted-foreground">Súbelo y aparecerán sus estanterías y los daños que quedaron pendientes.</p>
        {upload}
      </div>
    );
  }

  const anexo: AnexoData = inspection.anexo;
  const { groups, loose } = groupByShelf(inspection.elements, anexo.shelves, sheets);
  const pending = inspection.elements.filter(e => e.estado === "por_revisar").length;

  const vencidos = inspection.elements.filter(ambarVencido);
  const aRojo = (ids: Set<string>) => update(i => ({ ...i, elements: i.elements.map(e => (ids.has(e.id) ? pasarARojo(e) : e)) }));

  const setAnexo = (patch: Partial<AnexoData>) => update(i => ({ ...i, anexo: { ...i.anexo!, ...patch } }));
  const setShelf = (id: string, fn: (s: AnexoShelf) => AnexoShelf) =>
    update(i => ({ ...i, anexo: { ...i.anexo!, shelves: i.anexo!.shelves.map(s => (s.id === id ? fn(s) : s)) } }));
  const setElement = (id: string, patch: Partial<InspectionElement>, fields?: AnexoFields) =>
    update(i => ({
      ...i,
      elements: i.elements.map(e => (e.id === id ? { ...e, ...patch, anexo: { ...e.anexo, ...fields }, updatedAt: Date.now() } : e)),
    }));

  const setCell = (shelf: AnexoShelf, ref: string, value: string) => {
    const ids = new Set((groups.get(shelf.id) ?? []).map(e => e.id));
    update(i => ({
      ...i,
      anexo: { ...i.anexo!, shelves: i.anexo!.shelves.map(s => (s.id === shelf.id ? { ...s, cells: { ...s.cells, [ref]: value } } : s)) },
      elements:
        ref === "C8" || ref === "C9"
          ? i.elements.map(e => (ids.has(e.id) ? { ...e, [ref === "C8" ? "zona" : "estanteria"]: value, anexo: { ...e.anexo, hoja: shelf.sheet ?? shelf.id } } : e))
          : i.elements,
    }));
  };

  const addDamage = (shelf: AnexoShelf) => {
    const c = shelfCells(shelf, sheets);
    const now = Date.now();
    const element: InspectionElement = {
      id: nanoid(12), zona: c.C8 ?? "", estanteria: c.C9 ?? "", nivel: "", ubicacion: "", componente: "", dano: "",
      severidad: "amarillo", accion: "", observaciones: "", estado: "abierto", originId: null, photoIds: [],
      createdAt: now, updatedAt: now, anexo: { hoja: shelf.sheet ?? shelf.id },
    };
    update(i => ({ ...i, elements: [...i.elements, element] }));
  };

  const addShelf = () => {
    const base = anexo.shelves[anexo.shelves.length - 1];
    const from = base ? shelfCells(base, sheets) : {};
    const numbers = anexo.shelves.map(s => Number(shelfCells(s, sheets).C9) || 0);
    const cells: Record<string, string> = Object.fromEntries(HEADER_REFS.map(ref => [ref, ""]));
    Object.assign(cells, { C8: from.C8 ?? "", C9: String(Math.max(0, ...numbers) + 1), N8: from.N8 ?? "", K9: from.K9 ?? "" });
    setAnexo({ shelves: [...anexo.shelves, { id: nanoid(8), sheet: null, cells }] });
  };

  const removeShelf = (shelf: AnexoShelf) => {
    if (!window.confirm("¿Quitar esta estantería nueva y sus daños?")) return;
    const ids = new Set((groups.get(shelf.id) ?? []).map(e => e.id));
    update(i => ({
      ...i,
      anexo: { ...i.anexo!, shelves: i.anexo!.shelves.filter(s => s.id !== shelf.id) },
      elements: i.elements.filter(e => !ids.has(e.id)),
    }));
  };

  const generate = async (format: "xlsx" | "pdf") => {
    if (loose.length && !window.confirm(`Hay ${loose.length} daños sin estantería y no saldrán. ¿Generar igualmente?`)) return;
    if (pending && !window.confirm(`Quedan ${pending} daños del año anterior sin revisar: saldrán como no reparados. ¿Seguir?`)) return;
    if (vencidos.length && !window.confirm(`Hay ${vencidos.length} daños que siguen en ámbar desde la ITE anterior y, según la NTP 852, deben tratarse como rojo. ¿Generar en ámbar igualmente?`)) return;
    setBusy(true);
    try {
      await generateAnexo({ project, inspection, template, shelves: sheets, format });
      toast.success(format === "pdf" ? "PDF generado" : "Excel generado");
    } catch (err) {
      console.error(err);
      toast.error("No se pudo generar el documento.");
    } finally {
      setBusy(false);
    }
  };

  const autoRead = async () => {
    if (!notes) return;
    if (!(await listPhotos(inspection.id)).length && !window.confirm("No has subido fotos: no se podrán poner en los daños. ¿Leer igualmente?")) return;
    setReading("Leyendo las anotaciones… puede tardar unos minutos.");
    setResult(null);
    try {
      const data = await readNotes({
        pdf: notes.buffer,
        inspection,
        template: sheets,
        onProgress: () => setReading("Anotaciones leídas, rellenando…"),
      });
      const stored = await listPhotos(inspection.id);
      update(i => applyReading(i, data, sheets, stored).inspection);
      const { counts, dudas } = applyReading(inspection, data, sheets, stored);
      setResult({
        summary: `${counts.sigue} siguen, ${counts.reparado} reparados, ${counts.nuevos} nuevos, ${counts.estanterias} estanterías nuevas, ${counts.sinAnotacion} sin anotación.`,
        dudas,
      });
      toast.success("Toma de datos leída. Revísala antes de generar.");
    } catch (err) {
      console.error(err);
      toast.error(err instanceof Error ? err.message : "No se pudo leer el PDF.");
    } finally {
      setReading("");
    }
  };

  autoReadRef.current = notes && inspection.anexo ? autoRead : null;

  const damage = (e: InspectionElement) => {
    const a = e.anexo ?? {};
    const repaired = e.estado === "reparado" || e.estado === "ok";
    const field = (label: string, key: Exclude<keyof AnexoFields, "leido" | "ambarMantenido">) => (
      <Field label={label} value={a[key] ?? ""} onChange={v => setElement(e.id, {}, { [key]: v })} />
    );
    return (
      <li key={e.id} className={`space-y-2 border p-3 ${repaired ? "border-border bg-muted/40" : e.estado === "por_revisar" ? "border-[#D4A106]" : "border-border"}`}>
        <div className="flex flex-wrap items-center gap-2">
          <span className="mono-label text-muted-foreground">{e.originId || e.estado === "por_revisar" ? "Del año anterior" : "Daño"}</span>
          {(["abierto", "reparado"] as const).map(estado => (
            <button
              key={estado}
              type="button"
              aria-pressed={e.estado === estado}
              onClick={() => setElement(e.id, { estado })}
              className={`h-8 border px-3 text-sm ${e.estado === estado ? "border-primary bg-primary text-primary-foreground" : "border-input bg-card"}`}
            >
              {estado === "abierto" ? "Sigue / nuevo" : "Reparado"}
            </button>
          ))}
          <button
            type="button"
            aria-label="Borrar daño"
            onClick={() => window.confirm("¿Borrar este daño?") && update(i => ({ ...i, elements: i.elements.filter(x => x.id !== e.id) }))}
            className="ml-auto text-muted-foreground hover:text-foreground"
          >
            <Trash2 className="h-4 w-4" />
          </button>
        </div>
        {!repaired && (
          <>
            <div className="grid grid-cols-2 gap-2 sm:grid-cols-6">
              <label>
                <span className="mono-label text-muted-foreground">Estado</span>
                <select className={input} value={e.severidad} onChange={ev => setElement(e.id, { severidad: ev.target.value as Severity }, { estadoTexto: undefined })}>
                  {e.severidad === "amarillo" && statusText(e) !== "AMBAR" && <option value="amarillo">{statusText(e) || "(sin estado)"}</option>}
                  {!(e.severidad === "amarillo" && statusText(e) !== "AMBAR") && <option value="amarillo">AMBAR</option>}
                  <option value="rojo">ROJO</option>
                  <option value="verde">VERDE</option>
                </select>
              </label>
              <div className="col-span-2 sm:col-span-3">
                <Field label="Tipo de daño / modificación" list="anexo-defectos" value={e.dano} onChange={v => setElement(e.id, { dano: v, componente: v })} />
              </div>
              {field("Medida (mm)", "medida")}
              {field("Sección", "seccion")}
              {field("Módulo", "modulo")}
              {field("D/T", "dt")}
              {field("Dch./Izq.", "lado")}
              <Field label="Nivel" value={e.nivel} onChange={v => setElement(e.id, { nivel: v })} />
              {field("Unidades", "unidades")}
            </div>
            {ambarVencido(e) && (
              <div role="alert" className="space-y-2 border border-[#C62828] bg-[#FBE9E9] p-2 text-sm text-[#8E1B1B]">
                <p>Sigue en ámbar desde la ITE anterior. Ha pasado el plazo de reparación de 4 semanas (NTP 852): se propone pasarlo a <strong>rojo</strong>.</p>
                <div className="flex flex-wrap gap-2">
                  <button type="button" className={primary} onClick={() => aRojo(new Set([e.id]))}>Pasar a rojo</button>
                  <button type="button" className={button} onClick={() => setElement(e.id, {}, { ambarMantenido: true })}>Mantener ámbar</button>
                </div>
              </div>
            )}
            <PhotoRefs label="Fotos" photos={photos} ids={e.photoIds} onChange={photoIds => setElement(e.id, { photoIds })} />
          </>
        )}
      </li>
    );
  };

  return (
    // Con la toma de datos abierta se deja sitio: a la derecha en pantalla ancha, debajo en móvil.
    <div className={`space-y-6 ${showNotes && notes ? "pb-[50vh] lg:pb-0 lg:pr-[46vw]" : ""}`}>
      {showNotes && notes && (
        <Suspense fallback={null}>
          <NotesViewer file={notes} onClose={() => setShowNotes(false)} />
        </Suspense>
      )}
      <datalist id="anexo-defectos">
        {DEFECTS.map(d => <option key={d} value={d} />)}
      </datalist>

      <section className="space-y-3 border border-border p-4">
        <h2 className="font-semibold">1. Documentos y fotos</h2>
        <p className="truncate text-sm text-muted-foreground">Excel de partida: <strong className="text-foreground">{template.name}</strong> (se cambia en la pestaña Excel).</p>
        <div className="flex flex-wrap items-center gap-3">
          <label className={button}>
            <Upload className="h-4 w-4" /> {notes ? "Cambiar toma de datos" : "Adjuntar toma de datos (PDF escrito a mano)"}
            <input
              type="file"
              accept="application/pdf,.pdf"
              className="hidden"
              onChange={e => {
                const f = e.target.files?.[0];
                e.target.value = "";
                if (f) uploadNotes(f);
              }}
            />
          </label>
          {notes && (
            <button type="button" className={button} onClick={() => setShowNotes(v => !v)}>
              <Eye className="h-4 w-4" /> {showNotes ? "Ocultar" : "Ver al lado"}
            </button>
          )}
          {notes && <span className="min-w-0 truncate text-sm text-muted-foreground">{notes.name}</span>}
        </div>
        <div className="flex flex-wrap items-center gap-3">
          <PhotoPicker
            onPhotos={async imgs => {
              for (const img of imgs) await storePhoto({ inspectionId: inspection.id, img, kind: "suelta" });
              toast.success(`${imgs.length} fotos guardadas`);
              notifyPhotosChanged();
            }}
          />
          <span className="text-sm text-muted-foreground">{photos.length} fotos. Sube todas las del día y luego escribe su número donde toque.</span>
        </div>
        {notes && (
          <div className="space-y-2 border border-primary p-3">
            <div className="flex flex-wrap items-center gap-2">
              <button type="button" className={primary} disabled={!ia.key || !!reading} onClick={autoRead}>
                <Sparkles className="h-4 w-4" /> Leer toma de datos y rellenar
              </button>
              <span className="text-sm">
                Con <strong>{ia.name}</strong> · {ia.model}
              </span>
              <button type="button" className={button} onClick={openCredentials}>
                <KeyRound className="h-4 w-4" /> {ia.key ? "Cambiar" : "Poner la clave"}
              </button>
            </div>
            <p className="text-xs text-muted-foreground">
              Al leer, el PDF y los datos del año anterior se envían a {ia.name} y se cobra en la cuenta de esa clave.
            </p>
            {reading && <p role="status" className="text-sm font-medium">{reading}</p>}
            {result && (
              <div className="text-sm">
                <p className="font-medium">{result.summary}</p>
                {result.dudas.length > 0 && (
                  <ul className="mt-1 list-disc pl-5 text-[#9C3A08]">
                    {result.dudas.map(d => <li key={d}>{d}</li>)}
                  </ul>
                )}
              </div>
            )}
          </div>
        )}
        <div className="flex max-w-md flex-wrap gap-2 sm:flex-nowrap">
          <Field label="Nº de informe" value={anexo.informe ?? ""} onChange={informe => setAnexo({ informe })} />
          <label>
            <span className="mono-label text-muted-foreground">Fecha de inspección</span>
            <input type="date" className={input} value={inspection.fecha} onChange={e => update(i => ({ ...i, fecha: e.target.value }))} />
          </label>
        </div>
        <PhotoRefs single label="Foto de portada" photos={photos} ids={anexo.coverPhotoId ? [anexo.coverPhotoId] : []} onChange={ids => setAnexo({ coverPhotoId: ids[0] ?? null })} />
      </section>

      <h2 className="font-semibold">2. Estanterías y daños</h2>
      {anexo.shelves.map(shelf => {
        const cells = shelfCells(shelf, sheets);
        return (
          <section key={shelf.id} className="space-y-3 border border-border p-4">
            <div className="flex items-center gap-3">
              <h3 className="font-semibold">Estantería {cells.C9} · {cells.C8}</h3>
              {shelf.sheet === null && <span className="mono-label text-primary">Nueva</span>}
              {shelf.sheet === null && (
                <button type="button" aria-label="Quitar estantería" className="ml-auto" onClick={() => removeShelf(shelf)}>
                  <Trash2 className="h-4 w-4" />
                </button>
              )}
            </div>
            <details open={shelf.sheet === null}>
              <summary className="cursor-pointer text-sm text-primary">Datos de la estantería (modificaciones)</summary>
              <div className="mt-2 grid grid-cols-2 gap-2 sm:grid-cols-4 lg:grid-cols-6">
                {HEADER_REFS.map(ref => (
                  <Field key={ref} label={HEADER_LABELS[ref]} value={cells[ref] ?? ""} onChange={v => setCell(shelf, ref, v)} />
                ))}
              </div>
            </details>
            <PhotoRefs
              single
              label={shelf.sheet && !shelf.generalPhotoId ? "Foto general (si no pones otra, sale la del año anterior)" : "Foto general"}
              photos={photos}
              ids={shelf.generalPhotoId ? [shelf.generalPhotoId] : []}
              onChange={ids => setShelf(shelf.id, s => ({ ...s, generalPhotoId: ids[0] ?? null }))}
            />
            <ul className="space-y-2">{(groups.get(shelf.id) ?? []).map(damage)}</ul>
            <button type="button" className={button} onClick={() => addDamage(shelf)}>
              <Plus className="h-4 w-4" /> Añadir daño o modificación
            </button>
          </section>
        );
      })}
      <button type="button" className={button} onClick={addShelf}>
        <Plus className="h-4 w-4" /> Añadir estantería nueva
      </button>

      {loose.length > 0 && (
        <section className="space-y-2 border border-[#E8590C] p-4">
          <h3 className="font-semibold">Daños sin estantería ({loose.length})</h3>
          {loose.map(e => (
            <div key={e.id} className="flex flex-wrap items-center gap-2 text-sm">
              <span>{e.dano || e.componente || "(sin descripción)"}</span>
              <select
                className={`${input} w-56`}
                value=""
                onChange={ev => {
                  const s = anexo.shelves.find(x => x.id === ev.target.value)!;
                  setElement(e.id, {}, { hoja: s.sheet ?? s.id });
                }}
              >
                <option value="" disabled>Poner en…</option>
                {anexo.shelves.map(s => (
                  <option key={s.id} value={s.id}>Estantería {shelfCells(s, sheets).C9}</option>
                ))}
              </select>
            </div>
          ))}
        </section>
      )}

      <section className="space-y-3 border border-primary p-4">
        <h2 className="font-semibold">3. Documentos actualizados</h2>
        {pending > 0 && <p className="text-sm text-[#9C3A08]">{pending} daños del año anterior sin marcar como «Sigue» o «Reparado».</p>}
        {vencidos.length > 0 && (
          <div className="flex flex-wrap items-center gap-2 border border-[#C62828] bg-[#FBE9E9] p-2 text-sm text-[#8E1B1B]">
            <span>{vencidos.length} daños siguen en ámbar desde la ITE anterior: según la NTP 852 deben tratarse como rojo.</span>
            <button type="button" className={button} onClick={() => window.confirm(`¿Pasar ${vencidos.length} daños a rojo?`) && aRojo(new Set(vencidos.map(e => e.id)))}>
              Pasar todos a rojo
            </button>
          </div>
        )}
        <div className="flex flex-wrap gap-2">
          <button type="button" className={primary} disabled={busy} onClick={() => generate("xlsx")}>
            <FileSpreadsheet className="h-4 w-4" /> Generar Excel
          </button>
          <button type="button" className={primary} disabled={busy} onClick={() => generate("pdf")}>
            <FileText className="h-4 w-4" /> Generar PDF
          </button>
        </div>
      </section>
    </div>
  );
}
