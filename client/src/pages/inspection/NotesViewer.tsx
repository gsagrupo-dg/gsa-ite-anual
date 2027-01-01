/** Toma de datos escrita a mano (PDF), a la vista mientras se pasan los cambios. */
import type { StoredFile } from "@/lib/types";
import { getDocument, GlobalWorkerOptions, type PDFDocumentProxy } from "pdfjs-dist/legacy/build/pdf.mjs";
import workerUrl from "pdfjs-dist/legacy/build/pdf.worker.min.mjs?url";
import { ChevronLeft, ChevronRight, RotateCw, X, ZoomIn, ZoomOut } from "lucide-react";
import { useEffect, useRef, useState } from "react";

GlobalWorkerOptions.workerSrc = workerUrl;

const tool = "inline-flex h-8 min-w-8 items-center justify-center border border-input bg-card px-1.5 disabled:opacity-40";

export default function NotesViewer({ file, onClose }: { file: StoredFile; onClose: () => void }) {
  const [doc, setDoc] = useState<PDFDocumentProxy | null>(null);
  const [page, setPage] = useState(1);
  const [zoom, setZoom] = useState(1);
  const [turn, setTurn] = useState(0);
  const [error, setError] = useState(false);
  const canvas = useRef<HTMLCanvasElement>(null);

  useEffect(() => {
    let alive = true;
    setDoc(null);
    setError(false);
    setPage(1);
    // pdf.js se queda con el buffer: se le pasa una copia.
    const task = getDocument({ data: new Uint8Array(file.buffer.slice(0)), wasmUrl: `${import.meta.env.BASE_URL}pdfjs-wasm/` });
    task.promise.then(d => alive && setDoc(d)).catch(() => alive && setError(true));
    return () => {
      alive = false;
      task.destroy();
    };
  }, [file]);

  useEffect(() => {
    if (!doc) return;
    let alive = true;
    let cancel = () => {};
    doc.getPage(page).then(p => {
      const el = canvas.current;
      if (!alive || !el) return;
      // Resolución suficiente para ampliar la letra manuscrita.
      const viewport = p.getViewport({ scale: 1.5 * Math.max(1, zoom), rotation: (p.rotate + turn) % 360 });
      el.width = viewport.width;
      el.height = viewport.height;
      const task = p.render({ canvas: el, viewport });
      cancel = () => task.cancel();
      task.promise.catch(() => {});
    });
    return () => {
      alive = false;
      cancel();
    };
  }, [doc, page, zoom, turn]);

  const pages = doc?.numPages ?? 0;

  return (
    <aside aria-label="Toma de datos" className="fixed inset-x-0 bottom-0 z-40 !m-0 flex h-[50vh] flex-col border-t border-primary bg-background lg:inset-y-0 lg:left-auto lg:h-auto lg:w-[45vw] lg:border-l lg:border-t-0">
      <div className="flex flex-wrap items-center gap-1.5 border-b border-border p-2 text-sm">
        <button type="button" className={tool} aria-label="Página anterior" disabled={page <= 1} onClick={() => setPage(p => p - 1)}><ChevronLeft className="h-4 w-4" /></button>
        <span className="font-mono">{page} / {pages || "…"}</span>
        <button type="button" className={tool} aria-label="Página siguiente" disabled={page >= pages} onClick={() => setPage(p => p + 1)}><ChevronRight className="h-4 w-4" /></button>
        <button type="button" className={tool} aria-label="Alejar" disabled={zoom <= 1} onClick={() => setZoom(z => z - 0.5)}><ZoomOut className="h-4 w-4" /></button>
        <button type="button" className={tool} aria-label="Acercar" disabled={zoom >= 4} onClick={() => setZoom(z => z + 0.5)}><ZoomIn className="h-4 w-4" /></button>
        <button type="button" className={tool} aria-label="Girar" onClick={() => setTurn(t => (t + 90) % 360)}><RotateCw className="h-4 w-4" /></button>
        <button type="button" className={`${tool} ml-auto`} aria-label="Cerrar" onClick={onClose}><X className="h-4 w-4" /></button>
      </div>
      <div className="flex-1 overflow-auto bg-muted">
        {error ? <p className="p-4 text-sm">No se pudo abrir ese PDF.</p> : <canvas ref={canvas} style={{ width: `${zoom * 100}%`, maxWidth: "none" }} />}
      </div>
    </aside>
  );
}
