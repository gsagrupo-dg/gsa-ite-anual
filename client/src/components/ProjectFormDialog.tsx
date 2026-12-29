import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Textarea } from "@/components/ui/textarea";
import { NORMAS_DEFAULT, type Project } from "@/lib/types";
import { useEffect, useState } from "react";
import { HazardBar } from "./ui-bits";

export interface ProjectFormValues {
  cliente: string;
  centro: string;
  direccion: string;
  tecnico: string;
  normas: string;
}

export function ProjectFormDialog({
  open,
  onOpenChange,
  initial,
  title,
  submitLabel,
  onSubmit,
  busy,
}: {
  open: boolean;
  onOpenChange: (v: boolean) => void;
  initial?: Project | null;
  title: string;
  submitLabel: string;
  onSubmit: (values: ProjectFormValues) => Promise<void> | void;
  busy?: boolean;
}) {
  const [v, setV] = useState<ProjectFormValues>({
    cliente: "",
    centro: "",
    direccion: "",
    tecnico: "",
    normas: NORMAS_DEFAULT,
  });

  useEffect(() => {
    if (open) {
      setV({
        cliente: initial?.cliente ?? "",
        centro: initial?.centro ?? "",
        direccion: initial?.direccion ?? "",
        tecnico: initial?.tecnico ?? "",
        normas: initial?.normas ?? NORMAS_DEFAULT,
      });
    }
  }, [open, initial]);

  const set = (k: keyof ProjectFormValues) => (e: React.ChangeEvent<HTMLInputElement | HTMLTextAreaElement>) =>
    setV(prev => ({ ...prev, [k]: e.target.value }));

  const valid = v.cliente.trim() && v.centro.trim();

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="border-border p-0 sm:max-w-lg">
        <HazardBar thin />
        <form
          className="space-y-4 p-6"
          onSubmit={async e => {
            e.preventDefault();
            if (!valid) return;
            await onSubmit(v);
          }}
        >
          <DialogHeader>
            <DialogTitle className="font-mono">{title}</DialogTitle>
          </DialogHeader>
          <div className="grid gap-4">
            <div className="grid gap-1.5">
              <Label htmlFor="p-cliente" className="mono-label text-muted-foreground">
                Cliente *
              </Label>
              <Input id="p-cliente" value={v.cliente} onChange={set("cliente")} placeholder="Ej. Logística Ibérica S.L." autoFocus />
            </div>
            <div className="grid gap-4 sm:grid-cols-2">
              <div className="grid gap-1.5">
                <Label htmlFor="p-centro" className="mono-label text-muted-foreground">
                  Centro / almacén *
                </Label>
                <Input id="p-centro" value={v.centro} onChange={set("centro")} placeholder="Ej. Almacén Valencia" />
              </div>
              <div className="grid gap-1.5">
                <Label htmlFor="p-tecnico" className="mono-label text-muted-foreground">
                  Técnico habitual
                </Label>
                <Input id="p-tecnico" value={v.tecnico} onChange={set("tecnico")} placeholder="Nombre" />
              </div>
            </div>
            <div className="grid gap-1.5">
              <Label htmlFor="p-dir" className="mono-label text-muted-foreground">
                Dirección
              </Label>
              <Input id="p-dir" value={v.direccion} onChange={set("direccion")} placeholder="Polígono, calle, nº, población" />
            </div>
            <div className="grid gap-1.5">
              <Label htmlFor="p-normas" className="mono-label text-muted-foreground">
                Normativa
              </Label>
              <Textarea id="p-normas" value={v.normas} onChange={set("normas")} rows={2} />
            </div>
          </div>
          <DialogFooter className="gap-2 pt-2">
            <Button type="button" variant="outline" onClick={() => onOpenChange(false)}>
              Cancelar
            </Button>
            <Button type="submit" disabled={!valid || busy}>
              {busy ? "Guardando…" : submitLabel}
            </Button>
          </DialogFooter>
        </form>
      </DialogContent>
    </Dialog>
  );
}
