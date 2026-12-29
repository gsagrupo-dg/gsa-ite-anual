import { Button } from "@/components/ui/button";
import { Switch } from "@/components/ui/switch";
import { Tooltip, TooltipContent, TooltipTrigger } from "@/components/ui/tooltip";
import { PhotoPicker, storePhoto } from "@/components/PhotoImg";
import { formatBytes } from "@/components/ui-bits";
import { diffIndex, diffWorkbooks, type ExcelDiffRow } from "@/lib/compare";
import * as db from "@/lib/db";
import { applyCellEdits, buildWorkingCopy, loadWorkbook, removeResultSheets, workbookToBlob } from "@/lib/excel";
import { buildGridSheet, cellDisplay, cellKind, editKey, type GridCell, type GridSheet } from "@/lib/grid";
import { parseRealIteWorkbook } from "@/lib/ite-real";
import { downloadBlob } from "@/lib/images";
import type { AnchoredPhoto, CellEdit, Inspection } from "@/lib/types";
import { cn } from "@/lib/utils";
import { Camera, Check, Copy, Download, Eye, FileSpreadsheet, ImagePlus, Loader2, Pencil, RefreshCw, Trash2, Upload, X } from "lucide-react";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { toast } from "sonner";
import type { Workbook } from "exceljs";

interface Props {
  inspection: Inspection;
  update: (fn: (i: Inspection) => Inspection) => void;
  notifyPhotosChanged: () => void;
}

type Pos = { r: number; c: number };

export default function ExcelTab({ inspection, update, notifyPhotosChanged }: Props) {
  const [file, setFile] = useState<Awaited<ReturnType<typeof db.getExcelFile>> | null | undefined>(undefined);
  const [wb, setWb] = useState<Workbook | null>(null);
  const [sheetNames, setSheetNames] = useState<string[]>([]);
  const [sheet, setSheet] = useState<string | null>(null);
  const [grid, setGrid] = useState<GridSheet | null>(null);
  const [selected, setSelected] = useState<Pos | null>(null);
  const [editing, setEditing] = useState<(Pos & { draft: string }) | null>(null);
  const [busy, setBusy] = useState<string | null>(null);
  const [showDiff, setShowDiff] = useState(false);
  const [diff, setDiff] = useState<ExcelDiffRow[] | null>(null);
  const [prevFileName, setPrevFileName] = useState<string | null>(null);
  const [scrollTop, setScrollTop] = useState(0);
  const scrollRef = useRef<HTMLDivElement>(null);
  const workInput = useRef<HTMLInputElement>(null);
  const prevInput = useRef<HTMLInputElement>(null);

  const editsFor = useCallback((name: string) => inspection.cellEdits[name] ?? {}, [inspection.cellEdits]);

  const anchoredCounts = useMemo(() => {
    const counts: Record<string, number> = {};
    if (!sheet) return counts;
    for (const ap of inspection.anchoredPhotos) {
      if (ap.sheet === sheet) counts[editKey(ap.row, ap.col)] = (counts[editKey(ap.row, ap.col)] ?? 0) + 1;
    }
    return counts;
  }, [inspection.anchoredPhotos, sheet]);

  const loadWork = useCallback(async () => {
    const f = await db.getExcelFile(inspection.id, "work");
    const p = await db.getExcelFile(inspection.id, "prev");
    setPrevFileName(p?.name ?? null);
    setFile(f ?? null);
    setDiff(null);
    if (!f) {
      setWb(null);
      setSheetNames([]);
      setGrid(null);
      return;
    }
    setBusy("Abriendo el Excel…");
    try {
      const buffer = f.buffer.slice(0);
      const workbook = await loadWorkbook(buffer);
      setWb(workbook);
      const names = workbook.worksheets.map(ws => ws.name);
      setSheetNames(names);
      const first = workbook.worksheets.find(ws => ws.state !== "hidden")?.name ?? names[0] ?? null;
      setSheet(first);
      setSelected(null);
    } catch (err) {
      console.error(err);
      toast.error("No se pudo abrir el Excel. Comprueba que sea un archivo .xlsx válido.");
      setWb(null);
    } finally {
      setBusy(null);
    }
  }, [inspection.id]);

  useEffect(() => {
    setFile(undefined);
    loadWork();
  }, [loadWork]);

  // Construir la rejilla de la hoja seleccionada
  useEffect(() => {
    if (!wb || !sheet) {
      setGrid(null);
      return;
    }
    const ws = wb.getWorksheet(sheet);
    if (!ws) {
      setGrid(null);
      return;
    }
    setBusy("Dibujando la hoja…");
    const t = setTimeout(() => {
      try {
        const g = buildGridSheet(ws, editsFor(sheet), anchoredCounts);
        if (showDiff && diff) {
          const idx = diffIndex(diff)[sheet] ?? {};
          for (const row of g.rows) {
            row.cells.forEach(cell => {
              if (cell && idx[editKey(cell.r, cell.c)]) cellDiff.set(cell, idx[editKey(cell.r, cell.c)]);
            });
          }
        }
        setGrid(g);
        if (scrollRef.current) scrollRef.current.scrollTop = 0;
        setScrollTop(0);
      } finally {
        setBusy(null);
      }
    }, 30);
    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [wb, sheet, showDiff, diff]);

  const totals = useMemo(() => {
    let edited = 0;
    for (const s of Object.values(inspection.cellEdits)) edited += Object.keys(s).length;
    return { edited, anchored: inspection.anchoredPhotos.length };
  }, [inspection.cellEdits, inspection.anchoredPhotos]);

  /* ---------- Acciones ---------- */

  const uploadWork = async (f: File) => {
    if (!/\.xlsx$/i.test(f.name)) {
      toast.error("Solo se admiten Excel .xlsx. Si es .xls, guárdalo en Excel como .xlsx.");
      return;
    }
    setBusy("Leyendo el Excel…");
    try {
      const buffer = await f.arrayBuffer();
      const test = await loadWorkbook(buffer.slice(0));
      if (!test.worksheets.length) throw new Error("sin hojas");
      await db.putExcelFile(inspection.id, "work", f.name, buffer);
      const names = new Set(test.worksheets.map(ws => ws.name));
      const parsed = parseRealIteWorkbook(test);
      update(i => ({
        ...i,
        anchoredPhotos: i.anchoredPhotos.filter(a => names.has(a.sheet)),
        elements: parsed.isAnexoII && parsed.elements.length ? parsed.elements : i.elements,
      }));
      if (parsed.isAnexoII) {
        const detail = `${parsed.elements.length} no conformidades en ${parsed.equipmentSheets.length} hojas de estantería`;
        toast.success(`Anexo II reconocido · ${detail}`);
      } else {
        toast.success("Excel de trabajo cargado");
      }
      await loadWork();
    } catch (err) {
      console.error(err);
      toast.error("No se pudo abrir el archivo. Debe ser un Excel .xlsx sin contraseña.");
      setBusy(null);
    }
  };

  const uploadPrev = async (f: File) => {
    if (!/\.xlsx$/i.test(f.name)) {
      toast.error("Solo se admiten Excel .xlsx.");
      return;
    }
    setBusy("Leyendo el Excel anterior…");
    try {
      const buffer = await f.arrayBuffer();
      const previousBook = await loadWorkbook(buffer.slice(0));
      const parsed = parseRealIteWorkbook(previousBook);
      await db.putExcelFile(inspection.id, "prev", f.name, buffer);
      if (inspection.prevId && parsed.isAnexoII && parsed.elements.length) {
        const previousInspection = await db.getInspection(inspection.prevId);
        if (previousInspection && previousInspection.elements.length === 0) {
          await db.putInspection({ ...previousInspection, elements: parsed.elements, updatedAt: Date.now() });
        }
      }
      setPrevFileName(f.name);
      setDiff(null);
      setShowDiff(false);
      notifyPhotosChanged();
      toast.success(parsed.isAnexoII ? `Excel anterior cargado · ${parsed.elements.length} no conformidades reconocidas` : "Excel anterior de referencia cargado");
    } catch (err) {
      console.error(err);
      toast.error("No se pudo abrir el Excel anterior. Debe ser un archivo .xlsx sin contraseña.");
    } finally {
      setBusy(null);
    }
  };

  const copyPrev = async () => {
    const p = await db.getExcelFile(inspection.id, "prev");
    if (!p) return;
    await db.putExcelFile(inspection.id, "work", p.name, p.buffer.slice(0));
    toast.success("Se ha copiado el Excel anterior como Excel de trabajo");
    await loadWork();
  };

  const downloadCopy = async () => {
    if (!file) return;
    setBusy("Generando copia…");
    try {
      const photos = await db.listPhotos(inspection.id);
      const copy = await buildWorkingCopy(inspection, file.buffer.slice(0), photos);
      const blob = await workbookToBlob(copy);
      downloadBlob(blob, file.name.replace(/\.xlsx$/i, "") + `_ITE${inspection.year}.xlsx`);
    } finally {
      setBusy(null);
    }
  };

  const computeDiff = async () => {
    if (!file) return;
    setBusy("Comparando con el Excel anterior…");
    try {
      const prevFile = await db.getExcelFile(inspection.id, "prev");
      if (!prevFile) {
        toast.error("No hay Excel anterior de referencia para comparar");
        return;
      }
      const [prevWb, curWb] = await Promise.all([loadWorkbook(prevFile.buffer.slice(0)), loadWorkbook(file.buffer.slice(0))]);
      removeResultSheets(prevWb);
      removeResultSheets(curWb);
      const prevInspection = inspection.prevId ? await db.getInspection(inspection.prevId) : null;
      if (prevInspection) applyCellEdits(prevWb, prevInspection.cellEdits, { highlight: false });
      applyCellEdits(curWb, inspection.cellEdits, { highlight: false });
      const d = diffWorkbooks(prevWb, curWb);
      setDiff(d);
      setShowDiff(true);
      toast.success(d.length ? `${d.length} diferencias con el Excel anterior` : "Sin diferencias con el Excel anterior");
    } catch (err) {
      console.error(err);
      toast.error("No se pudo comparar con el Excel anterior");
    } finally {
      setBusy(null);
    }
  };

  const selectedCell: GridCell | null = useMemo(() => {
    if (!grid || !selected) return null;
    return grid.rows[selected.r - 1]?.cells[selected.c - 1] ?? null;
  }, [grid, selected]);

  const commitEdit = (pos: Pos, raw: string) => {
    if (!wb || !sheet) return;
    const ws = wb.getWorksheet(sheet);
    if (!ws) return;
    const cell = ws.getCell(pos.r, pos.c);
    const existing = editsFor(sheet)[editKey(pos.r, pos.c)];
    const previous = existing?.previous ?? cellDisplay(cell);
    const previousKind = existing?.previousKind ?? cellKind(cell.value);
    const value = raw;
    let nextEdit: CellEdit | null = null;
    if (value.trim() !== previous.trim() || existing) {
      if (value.trim() === previous.trim()) nextEdit = null;
      else nextEdit = { value, previous, previousKind, ts: Date.now() };
    }
    update(i => {
      const sheetEdits = { ...(i.cellEdits[sheet] ?? {}) };
      if (nextEdit) sheetEdits[editKey(pos.r, pos.c)] = nextEdit;
      else delete sheetEdits[editKey(pos.r, pos.c)];
      return { ...i, cellEdits: { ...i.cellEdits, [sheet]: sheetEdits } };
    });
    setGrid(g => {
      if (!g) return g;
      const row = g.rows[pos.r - 1];
      const gc = row?.cells[pos.c - 1];
      if (gc) {
        row.cells[pos.c - 1] = {
          ...gc,
          text: nextEdit ? value : previous,
          edited: nextEdit ?? undefined,
        };
      }
      return { ...g, rows: [...g.rows] };
    });
    setEditing(null);
  };

  const undoEdit = (pos: Pos) => {
    if (!sheet) return;
    const existing = editsFor(sheet)[editKey(pos.r, pos.c)];
    if (!existing) return;
    update(i => {
      const sheetEdits = { ...(i.cellEdits[sheet] ?? {}) };
      delete sheetEdits[editKey(pos.r, pos.c)];
      return { ...i, cellEdits: { ...i.cellEdits, [sheet]: sheetEdits } };
    });
    setGrid(g => {
      if (!g) return g;
      const gc = g.rows[pos.r - 1]?.cells[pos.c - 1];
      if (gc) gc.text = existing.previous, (gc.edited = undefined);
      return { ...g, rows: [...g.rows] };
    });
    toast("Cambio deshecho. El valor original se mantiene.");
  };

  const insertPhotos = async (pos: Pos, photos: { blob: Blob; width: number; height: number }[]) => {
    if (!sheet) return;
    const anchored: AnchoredPhoto[] = [];
    for (const img of photos) {
      const photo = await storePhoto({ inspectionId: inspection.id, img, kind: "excel" });
      const width = 300;
      anchored.push({ id: photo.id, photoId: photo.id, sheet, row: pos.r, col: pos.c, width, height: Math.round((width * img.height) / Math.max(1, img.width)) });
    }
    update(i => ({ ...i, anchoredPhotos: [...i.anchoredPhotos, ...anchored] }));
    notifyPhotosChanged();
    toast.success(photos.length > 1 ? `${photos.length} fotos insertadas en ${sheet}!${colLetter(pos.c)}${pos.r}` : `Foto insertada en ${sheet}!${colLetter(pos.c)}${pos.r}`);
  };

  const removeAnchored = (id: string) => {
    update(i => ({ ...i, anchoredPhotos: i.anchoredPhotos.filter(a => a.id !== id) }));
  };

  const onKeyDown = (e: React.KeyboardEvent) => {
    if (!selected || editing) return;
    const move = (dr: number, dc: number) => {
      setSelected({ r: Math.max(1, selected.r + dr), c: Math.max(1, selected.c + dc) });
      e.preventDefault();
    };
    if (e.key === "ArrowDown") move(1, 0);
    else if (e.key === "ArrowUp") move(-1, 0);
    else if (e.key === "ArrowRight") move(0, 1);
    else if (e.key === "ArrowLeft") move(0, -1);
    else if (e.key === "Enter" || e.key === "F2" || (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey)) {
      const cell = selectedCell;
      setEditing({ ...selected, draft: e.key.length === 1 ? e.key : cell?.text ?? "" });
      e.preventDefault();
    }
  };

  /* ---------- Estado sin Excel ---------- */

  if (file === undefined) {
    return (
      <div className="flex h-64 items-center justify-center border border-border bg-card text-muted-foreground">
        <Loader2 className="mr-2 h-4 w-4 animate-spin" /> Cargando Excel…
      </div>
    );
  }

  if (!file) {
    return (
      <div className="grid gap-4 md:grid-cols-2">
        <div className="paper-grid border border-dashed border-input bg-card p-8">
          <FileSpreadsheet className="h-8 w-8 text-primary" />
          <h3 className="mt-3 text-lg font-semibold">Sube el Excel de esta inspección</h3>
          <p className="mt-1 text-sm text-muted-foreground">
            Puede ser la plantilla nueva de toma de datos de este año o el Excel de la inspección anterior que vas a actualizar. Las ediciones que
            hagas aquí se guardan aparte y no modifican el archivo original.
          </p>
          <Button className="mt-4" onClick={() => workInput.current?.click()}>
            <Upload className="h-4 w-4" /> Subir Excel de trabajo (.xlsx)
          </Button>
          <input
            ref={workInput}
            type="file"
            accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            className="hidden"
            onChange={e => {
              const f = e.target.files?.[0];
              e.target.value = "";
              if (f) uploadWork(f);
            }}
          />
        </div>
        <div className="border border-border bg-card p-8">
          <Copy className="h-8 w-8 text-muted-foreground" />
          <h3 className="mt-3 text-lg font-semibold">Excel anterior de referencia</h3>
          {prevFileName ? (
            <>
              <p className="mt-1 break-all text-sm text-muted-foreground">Archivo cargado: <span className="font-medium text-foreground">{prevFileName}</span></p>
              <p className="mt-2 text-sm text-muted-foreground">Puedes usarlo como base de trabajo y comparar después cada celda con él.</p>
              <Button className="mt-4" variant="outline" onClick={copyPrev}>
                <Copy className="h-4 w-4" /> Copiar como Excel de trabajo
              </Button>
            </>
          ) : (
            <>
              <p className="mt-1 text-sm text-muted-foreground">Si no vas a partir de la inspección anterior en esta app, sube aquí el Excel de la última ITE para poder comparar.</p>
              <Button className="mt-4" variant="outline" onClick={() => prevInput.current?.click()}>
                <Upload className="h-4 w-4" /> Subir Excel anterior
              </Button>
            </>
          )}
          <input
            ref={prevInput}
            type="file"
            accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            className="hidden"
            onChange={e => {
              const f = e.target.files?.[0];
              e.target.value = "";
              if (f) uploadPrev(f);
            }}
          />
        </div>
        {busy && (
          <div className="flex items-center gap-2 text-sm text-muted-foreground">
            <Loader2 className="h-4 w-4 animate-spin" /> {busy}
          </div>
        )}
      </div>
    );
  }

  const hiddenSheets = new Set(wb?.worksheets.filter(ws => ws.state === "hidden" || ws.state === "veryHidden").map(ws => ws.name) ?? []);

  return (
    <div className="space-y-3">
      {/* Barra de herramientas */}
      <div className="flex flex-wrap items-center gap-2 border border-border bg-card px-3 py-2">
        <div className="flex min-w-0 items-center gap-2 pr-2">
          <FileSpreadsheet className="h-4 w-4 shrink-0 text-primary" />
          <span className="max-w-[220px] truncate text-sm font-medium">{file.name}</span>
          <span className="hidden text-xs text-muted-foreground sm:inline">{formatBytes(file.size)}</span>
        </div>
        <div className="flex flex-wrap items-center gap-1.5">
          <Button size="sm" variant="outline" onClick={() => workInput.current?.click()}>
            <Upload className="h-3.5 w-3.5" /> Cambiar Excel
          </Button>
          <Button size="sm" variant="outline" onClick={() => prevInput.current?.click()}>
            <Copy className="h-3.5 w-3.5" /> {prevFileName ? "Cambiar Excel anterior" : "Añadir Excel anterior"}
          </Button>
          <Button size="sm" variant="outline" onClick={downloadCopy} disabled={!!busy}>
            <Download className="h-3.5 w-3.5" /> Descargar copia
          </Button>
          <Tooltip>
            <TooltipTrigger asChild>
              <label className="ml-1 flex items-center gap-2 border border-border px-2.5 py-1.5 text-sm">
                <Switch
                  checked={showDiff}
                  disabled={!prevFileName || !!busy}
                  onCheckedChange={v => {
                    if (v && !diff) computeDiff();
                    else setShowDiff(v);
                  }}
                />
                Cambios vs anterior
              </label>
            </TooltipTrigger>
            <TooltipContent>
              {prevFileName ? `Compara cada celda con «${prevFileName}»` : "Sube un Excel anterior de referencia para comparar"}
            </TooltipContent>
          </Tooltip>
          {showDiff && (
            <Button size="sm" variant="ghost" onClick={computeDiff} disabled={!!busy} title="Recalcular diferencias">
              <RefreshCw className="h-3.5 w-3.5" />
            </Button>
          )}
        </div>
        <div className="ml-auto flex flex-wrap items-center gap-3 text-xs text-muted-foreground">
          <span className="inline-flex items-center gap-1"><span className="h-3 w-3 border border-[#E0A800] bg-[#FFF59D]" /> editado: <strong className="font-mono text-foreground">{totals.edited}</strong></span>
          {diff && <span className="inline-flex items-center gap-1"><span className="h-3 w-3 border border-[#9DBAD3] bg-[#DDEBF7]" /> dif. anterior: <strong className="font-mono text-foreground">{diff.length}</strong></span>}
          <span className="inline-flex items-center gap-1"><Camera className="h-3.5 w-3.5" /> ancladas: <strong className="font-mono text-foreground">{totals.anchored}</strong></span>
        </div>
        <input
          ref={workInput}
          type="file"
          accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
          className="hidden"
          onChange={e => {
            const f = e.target.files?.[0];
            e.target.value = "";
            if (f) uploadWork(f);
          }}
        />
        <input
          ref={prevInput}
          type="file"
          accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
          className="hidden"
          onChange={e => {
            const f = e.target.files?.[0];
            e.target.value = "";
            if (f) uploadPrev(f);
          }}
        />
      </div>

      {/* Pestañas de hoja */}
      <div className="flex gap-1 overflow-x-auto border-b border-border pb-px">
        {sheetNames.map(name => (
          <button
            key={name}
            onClick={() => {
              setSheet(name);
              setSelected(null);
              setEditing(null);
            }}
            className={cn(
              "flex shrink-0 items-center gap-1.5 border border-b-0 px-3 py-1.5 text-sm transition-colors",
              name === sheet ? "border-border bg-white font-semibold text-foreground" : "border-transparent text-muted-foreground hover:text-foreground",
            )}
          >
            {hiddenSheets.has(name) && <Eye className="h-3 w-3 opacity-50" />}
            {name}
          </button>
        ))}
      </div>

      {/* Barra de celda seleccionada */}
      <div className="flex min-h-10 flex-wrap items-center gap-2 border border-border bg-card px-3 py-1.5 text-sm">
        {selectedCell ? (
          <>
            <span className="border border-input px-2 py-0.5 font-mono text-xs font-semibold">{selectedCell.address}</span>
            <span className="min-w-0 flex-1 truncate text-muted-foreground">{selectedCell.text || <em>vacía</em>}</span>
            {selectedCell.edited && (
              <span className="truncate text-xs text-[#7A5C00]">antes: {selectedCell.edited.previous || "(vacía)"}</span>
            )}
            <Button size="sm" variant="ghost" onClick={() => setEditing({ r: selectedCell.r, c: selectedCell.c, draft: selectedCell.text })}>
              <Pencil className="h-3.5 w-3.5" /> Editar
            </Button>
            {selectedCell.edited && (
              <Button size="sm" variant="ghost" onClick={() => undoEdit({ r: selectedCell.r, c: selectedCell.c })}>
                <X className="h-3.5 w-3.5" /> Deshacer
              </Button>
            )}
            <PhotoPicker
              compact
              label="Insertar foto"
              onPhotos={async photos => {
                await insertPhotos({ r: selectedCell.r, c: selectedCell.c }, photos);
              }}
            />
          </>
        ) : (
          <span className="flex items-center gap-2 text-muted-foreground">
            <ImagePlus className="h-4 w-4" /> Pulsa una celda para editarla, insertar una foto o revisar el valor anterior. Doble clic para editar.
          </span>
        )}
        {busy && (
          <span className="flex items-center gap-1.5 text-xs text-muted-foreground">
            <Loader2 className="h-3.5 w-3.5 animate-spin" /> {busy}
          </span>
        )}
      </div>

      {/* Rejilla */}
      {grid ? (
        <SpreadsheetGrid
          grid={grid}
          selected={selected}
          editing={editing}
          onSelect={pos => {
            setSelected(pos);
            setEditing(null);
          }}
          onStartEdit={pos => setEditing({ ...pos, draft: grid.rows[pos.r - 1]?.cells[pos.c - 1]?.text ?? "" })}
          onCommit={commitEdit}
          onCancel={() => setEditing(null)}
          onKeyDown={onKeyDown}
          scrollRef={scrollRef}
          scrollTop={scrollTop}
          onScroll={top => setScrollTop(top)}
        />
      ) : (
        <div className="flex h-64 items-center justify-center border border-border bg-card text-sm text-muted-foreground">Selecciona una hoja</div>
      )}

      {/* Fotos ancladas */}
      {inspection.anchoredPhotos.filter(a => a.sheet === sheet).length > 0 && (
        <div className="border border-border bg-card p-3">
          <div className="mono-label mb-2 text-muted-foreground">Fotos ancladas en «{sheet}»</div>
          <div className="flex flex-wrap gap-2">
            {inspection.anchoredPhotos
              .filter(a => a.sheet === sheet)
              .map(a => (
                <div key={a.id} className="flex items-center gap-2 border border-border px-2 py-1 text-xs">
                  <Camera className="h-3.5 w-3.5 text-primary" />
                  <button className="font-mono font-semibold hover:text-primary" onClick={() => setSelected({ r: a.row, c: a.col })}>
                    {sheet}!{colLetter(a.col)}
                    {a.row}
                  </button>
                  <button className="text-muted-foreground hover:text-destructive" onClick={() => removeAnchored(a.id)} aria-label="Quitar foto">
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                </div>
              ))}
          </div>
        </div>
      )}
    </div>
  );
}

/* ---------- Rejilla con virtualización de filas ---------- */

const ROW_HEADER_W = 44;
const HEADER_H = 26;

interface GridProps {
  grid: GridSheet;
  selected: Pos | null;
  editing: (Pos & { draft: string }) | null;
  onSelect: (pos: Pos) => void;
  onStartEdit: (pos: Pos) => void;
  onCommit: (pos: Pos, value: string) => void;
  onCancel: () => void;
  onKeyDown: (e: React.KeyboardEvent) => void;
  scrollRef: React.RefObject<HTMLDivElement | null>;
  scrollTop: number;
  onScroll: (top: number) => void;
}

function SpreadsheetGrid({ grid, selected, editing, onSelect, onStartEdit, onCommit, onCancel, onKeyDown, scrollRef, scrollTop, onScroll }: GridProps) {
  const offsets = useMemo(() => {
    const arr = new Array(grid.rows.length + 1);
    arr[0] = 0;
    for (let i = 0; i < grid.rows.length; i++) arr[i + 1] = arr[i] + grid.rows[i].height;
    return arr;
  }, [grid]);

  const viewportH = scrollRef.current?.clientHeight || 520;
  let start = 0;
  let end = grid.rows.length;
  const overscan = 6;
  for (let i = 0; i < grid.rows.length; i++) {
    if (offsets[i + 1] >= scrollTop) {
      start = Math.max(0, i - overscan);
      break;
    }
  }
  for (let i = start; i < grid.rows.length; i++) {
    if (offsets[i] > scrollTop + viewportH) {
      end = Math.min(grid.rows.length, i + overscan);
      break;
    }
  }

  const totalWidth = ROW_HEADER_W + grid.cols.reduce((a, b) => a + b, 0);
  const visibleCols = grid.cols.map((w, i) => i).filter(i => grid.cols[i] > 0);

  const gridLine = grid.showGridLines ? { boxShadow: "inset -1px -1px 0 #e6e6e6" } : undefined;

  const rowsToRender = [];
  if (start > 0) rowsToRender.push(<tr key="pad-top" style={{ height: offsets[start] }} aria-hidden />);
  for (let ri = start; ri < end; ri++) {
    const row = grid.rows[ri];
    if (row.hidden) continue;
    rowsToRender.push(
      <tr key={row.index} style={{ height: row.height }}>
        <th
          scope="row"
          className="sticky left-0 z-10 select-none border-b border-r border-[#d6d6d6] bg-[#f3f3f3] text-center align-middle font-mono text-[11px] font-normal text-[#666]"
          style={{ width: ROW_HEADER_W }}
          onClick={() => row.cells[selected?.c ? selected.c - 1 : 0] && onSelect({ r: row.index, c: selected?.c ?? 1 })}
        >
          {row.index}
        </th>
        {row.cells.map((cell, ci) => {
          if (ci >= grid.cols.length) return null;
          if (cell === null) return null;
          const isSel = selected?.r === cell.r && selected?.c === cell.c;
          const isEditing = editing?.r === cell.r && editing?.c === cell.c;
          const images = grid.images[editKey(cell.r, cell.c)];
          const diff = cellDiff.get(cell);
          const style: React.CSSProperties = {
            width: grid.cols[ci],
            minWidth: grid.cols[ci],
            ...gridLine,
            ...cell.style,
          };
          if (diff && !cell.edited) {
            style.backgroundColor = "#DDEBF7";
            style.boxShadow = `${gridLine?.boxShadow ?? ""} inset 0 0 0 1px #8FB3D9`.trim();
          }
          if (isSel) style.boxShadow = "inset 0 0 0 2px #962E33";
          return (
            <td
              key={ci}
              rowSpan={cell.rowSpan}
              colSpan={cell.colSpan}
              style={style}
              className={cn("relative overflow-hidden px-1 py-0 align-middle text-[13px] leading-tight", cell.edited && "bg-[#FFF59D]", cell.text && !cell.style.textAlign && "text-left")}
              onClick={e => {
                e.stopPropagation();
                onSelect({ r: cell.r, c: cell.c });
              }}
              onDoubleClick={() => onStartEdit({ r: cell.r, c: cell.c })}
              title={cell.edited ? `Antes: ${cell.edited.previous || "(vacía)"}` : diff ? `Excel anterior: ${diff.previous || "(vacía)"}` : undefined}
            >
              <div className={cn("max-h-[999px] overflow-hidden", cell.style.whiteSpace === "pre-wrap" && "whitespace-pre-wrap break-words")}>{cell.text}</div>
              {cell.edited && <span aria-hidden className="pointer-events-none absolute right-0 top-0 h-0 w-0 border-l-[7px] border-t-[7px] border-l-transparent border-t-[#E0A800]" />}
              {images ? (
                <span className="pointer-events-none absolute bottom-0.5 right-0.5 inline-flex items-center gap-0.5 rounded-sm bg-primary px-1 py-px font-mono text-[10px] text-white">
                  <Camera className="h-2.5 w-2.5" />
                  {images}
                </span>
              ) : null}
              {isEditing && (
                <input
                  autoFocus
                  defaultValue={editing.draft}
                  onClick={e => e.stopPropagation()}
                  onBlur={e => onCommit({ r: cell.r, c: cell.c }, e.target.value)}
                  onKeyDown={e => {
                    e.stopPropagation();
                    if (e.key === "Enter") {
                      e.preventDefault();
                      onCommit({ r: cell.r, c: cell.c }, (e.target as HTMLInputElement).value);
                    } else if (e.key === "Escape") onCancel();
                    else if (e.key === "Tab") {
                      e.preventDefault();
                      onCommit({ r: cell.r, c: cell.c }, (e.target as HTMLInputElement).value);
                      onSelect({ r: cell.r, c: Math.max(1, cell.c + (e.shiftKey ? -1 : 1)) });
                    }
                  }}
                  className="absolute inset-0 z-20 h-full w-full border-2 border-primary bg-white px-1 text-[13px] text-foreground outline-none"
                  style={{ fontFamily: cell.style.fontFamily, fontSize: cell.style.fontSize }}
                />
              )}
            </td>
          );
        })}
      </tr>,
    );
  }
  if (end < grid.rows.length) rowsToRender.push(<tr key="pad-bottom" style={{ height: offsets[grid.rows.length] - offsets[end] }} aria-hidden />);

  return (
    <div
      ref={scrollRef}
      tabIndex={0}
      onKeyDown={onKeyDown}
      onScroll={e => onScroll(e.currentTarget.scrollTop)}
      className="relative overflow-auto border border-border bg-white outline-none focus:ring-1 focus:ring-primary"
      style={{ height: "min(68vh, 720px)" }}
    >
      <table className="border-separate border-spacing-0" style={{ tableLayout: "fixed", width: Math.max(totalWidth, 100) }}>
        <colgroup>
          <col style={{ width: ROW_HEADER_W }} />
          {grid.cols.map((w, i) => (
            <col key={i} style={{ width: w }} />
          ))}
        </colgroup>
        <thead>
          <tr style={{ height: HEADER_H }}>
            <th className="sticky left-0 top-0 z-30 border-b border-r border-[#d6d6d6] bg-[#ececec]" />
            {grid.cols.map((_, i) => (
              <th
                key={i}
                className="sticky top-0 z-20 border-b border-r border-[#d6d6d6] bg-[#f3f3f3] font-mono text-[11px] font-normal text-[#666]"
                style={{ width: grid.cols[i] }}
              >
                {visibleCols.includes(i) ? colLetter(i + 1) : ""}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>{rowsToRender}</tbody>
      </table>
    </div>
  );
}

/** Diferencia asociada a cada celda dibujada (se reinicia con cada rejilla). */
const cellDiff = new WeakMap<GridCell, ExcelDiffRow>();

function colLetter(n: number) {
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export { colLetter, Check };
