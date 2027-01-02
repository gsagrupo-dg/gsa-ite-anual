/** Actualizar una ITE: Excel del año anterior + toma de datos + fotos → inspección de este año. */
import { AppShell } from "@/components/AppShell";
import { openCredentials, useIa } from "@/components/CredentialsDialog";
import { storePhoto } from "@/components/PhotoImg";
import { createInspection, createProject, todayIso } from "@/lib/actions";
import { readTemplate } from "@/lib/anexo";
import * as db from "@/lib/db";
import { loadWorkbook } from "@/lib/excel";
import { compressImage } from "@/lib/images";
import { parseRealIteWorkbook } from "@/lib/ite-real";
import { captureTime } from "@/lib/photo-time";
import { importPreviousIte } from "@/lib/previous";
import { FileSpreadsheet, FileText, Images, KeyRound } from "lucide-react";
import { useState, type ReactNode } from "react";
import { useLocation } from "wouter";

const button = "inline-flex h-10 items-center gap-2 border border-input bg-card px-4 text-sm font-medium hover:border-foreground/40";
const input = "h-10 w-full min-w-0 border border-input bg-card px-2 text-sm";

function Step({ n, title, detail, icon, accept, multiple, files, onFiles }: {
  n: number;
  title: string;
  detail: string;
  icon: ReactNode;
  accept: string;
  multiple?: boolean;
  files: File[];
  onFiles: (files: File[]) => void;
}) {
  return (
    <section className="space-y-2 border border-border bg-card p-4">
      <h2 className="font-semibold">{n}. {title}</h2>
      <p className="text-sm text-muted-foreground">{detail}</p>
      <label className={button}>
        {icon} {files.length ? "Cambiar" : "Elegir"}
        <input
          type="file"
          aria-label={title}
          accept={accept}
          multiple={multiple}
          className="sr-only"
          onChange={e => onFiles(Array.from(e.target.files ?? []))}
        />
      </label>
      {files.length > 0 && <p className="truncate text-sm font-medium">{multiple ? `${files.length} fotos` : files[0].name}</p>}
    </section>
  );
}

export default function UpdatePage() {
  const [, navigate] = useLocation();
  const ia = useIa();
  const [excel, setExcel] = useState<File[]>([]);
  const [notes, setNotes] = useState<File[]>([]);
  const [photos, setPhotos] = useState<File[]>([]);
  const [cliente, setCliente] = useState("");
  const [centro, setCentro] = useState("");
  const [error, setError] = useState("");
  const [progress, setProgress] = useState("");

  const chooseExcel = async (files: File[]) => {
    setExcel([]);
    setError("");
    if (!files.length) return;
    try {
      const buffer = await files[0].arrayBuffer();
      if (!(await readTemplate(buffer.slice(0))).shelves.length) {
        setError("Ese Excel no es un Anexo II: no tiene hojas de estantería.");
        return;
      }
      const parsed = parseRealIteWorkbook(await loadWorkbook(buffer.slice(0)));
      setCliente(parsed.client);
      setCentro(parsed.centre);
      setExcel(files);
    } catch (err) {
      console.error(err);
      setError("No se pudo abrir el Excel. Debe ser .xlsx sin contraseña.");
    }
  };

  const ready = excel.length && notes.length && cliente.trim() && centro.trim() && !progress;

  const prepare = async () => {
    setError("");
    try {
      setProgress("Abriendo la ITE anterior…");
      const known = (await db.listProjects()).find(
        p => p.cliente.toLowerCase() === cliente.trim().toLowerCase() && p.centro.toLowerCase() === centro.trim().toLowerCase(),
      );
      const project = known ?? (await createProject({ cliente, centro }));
      const inspection = await createInspection({ project, year: Number(todayIso().slice(0, 4)), fecha: todayIso(), tecnico: "", prev: null });
      await importPreviousIte(inspection.id, excel[0]);
      await db.putExcelFile(inspection.id, "notes", notes[0].name, await notes[0].arrayBuffer());
      for (const [i, file] of photos.entries()) {
        setProgress(`Guardando fotos ${i + 1} de ${photos.length}…`);
        const img = { ...(await compressImage(file)), takenAt: await captureTime(file), name: file.name };
        await storePhoto({ inspectionId: inspection.id, img, kind: "suelta" });
      }
      navigate(`/proyecto/${project.id}/inspeccion/${inspection.id}?tab=anexo&leer=1`);
    } catch (err) {
      console.error(err);
      setError("No se pudo preparar la ITE. Revisa los archivos y vuelve a intentarlo.");
      setProgress("");
    }
  };

  return (
    <AppShell>
      <div className="mx-auto max-w-2xl space-y-4">
        <div>
          <h1 className="text-3xl font-semibold">Actualizar una ITE</h1>
          <p className="mt-1 text-sm text-muted-foreground">
            Sube la ITE anterior y los datos de este año. Después revisas el resultado y descargas el Excel y el PDF.
          </p>
        </div>

        <Step n={1} title="Excel del año anterior" detail="El Anexo II (.xlsx)." icon={<FileSpreadsheet className="h-4 w-4" />} accept=".xlsx" files={excel} onFiles={chooseExcel} />
        <Step n={2} title="Toma de datos de este año" detail="El PDF anotado a mano." icon={<FileText className="h-4 w-4" />} accept="application/pdf,.pdf" files={notes} onFiles={setNotes} />
        <Step n={3} title="Fotos de este año" detail="Todas, con su nombre original (IMG_0290…) para casarlas con lo anotado." icon={<Images className="h-4 w-4" />} accept="image/*" multiple files={photos} onFiles={setPhotos} />

        {excel.length > 0 && (
          <div className="grid gap-2 sm:grid-cols-2">
            <label>
              <span className="mono-label text-muted-foreground">Cliente</span>
              <input className={input} value={cliente} onChange={e => setCliente(e.target.value)} />
            </label>
            <label>
              <span className="mono-label text-muted-foreground">Centro / almacén</span>
              <input className={input} value={centro} onChange={e => setCentro(e.target.value)} />
            </label>
          </div>
        )}

        <div className="flex flex-wrap items-center gap-2 text-sm">
          <button type="button" className={button} onClick={openCredentials}>
            <KeyRound className="h-4 w-4" /> Credenciales
          </button>
          <span className="text-muted-foreground">
            {ia.key ? `Las anotaciones se leerán con ${ia.name}. El PDF se le envía y se cobra en tu cuenta.` : "Sin clave no se leen las anotaciones: tendrás que escribirlas tú."}
          </span>
        </div>

        {error && <p role="alert" className="border border-primary p-3 text-sm font-medium">{error}</p>}
        <button
          type="button"
          disabled={!ready}
          onClick={prepare}
          className="h-12 w-full border border-primary bg-primary px-4 font-medium text-primary-foreground hover:bg-primary/90 disabled:opacity-50"
        >
          {progress || "Preparar la ITE de este año"}
        </button>
      </div>
    </AppShell>
  );
}
