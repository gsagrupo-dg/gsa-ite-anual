import { Dialog, DialogContent, DialogDescription, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { cn } from "@/lib/utils";
import { HardDrive, HelpCircle, KeyRound } from "lucide-react";
import { useState, type ReactNode } from "react";
import { Link } from "wouter";
import { CredentialsDialog, openCredentials } from "./CredentialsDialog";
import { HazardBar } from "./ui-bits";

export function Logo({ className }: { className?: string }) {
  return (
    <div className={cn("flex items-center gap-3", className)}>
      <img src={`${import.meta.env.BASE_URL}gsa-marca.png`} alt="GSA · Gestión de Sistemas de Almacenaje" className="h-8 w-auto sm:h-9" />
      <div className="hidden h-8 w-px bg-border sm:block" />
      <div className="hidden flex-col leading-tight sm:flex">
        <span className="mono-label text-primary">ITE Anual</span>
        <span className="text-[11px] text-muted-foreground">Inspección Técnica de Estanterías</span>
      </div>
    </div>
  );
}

const STEPS = [
  { n: "01", title: "Pon la clave de IA", text: "En «Credenciales», una clave de Anthropic, OpenAI u OpenRouter. Solo una vez en cada ordenador." },
  { n: "02", title: "Sube los tres documentos", text: "En «Actualizar ITE»: el Excel del año anterior, el PDF anotado a mano y las fotos de este año." },
  { n: "03", title: "Revisa", text: "Comprueba lo que se ha leído y las dudas, con la toma de datos abierta al lado. Corrige lo que haga falta." },
  { n: "04", title: "Descarga", text: "Genera el Excel y el PDF del Anexo II de este año." },
];

export function GuideDialog({ open, onOpenChange }: { open: boolean; onOpenChange: (v: boolean) => void }) {
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-2xl border-border p-0 sm:max-w-2xl">
        <HazardBar thin />
        <div className="p-6">
          <DialogHeader>
            <DialogTitle className="font-mono text-lg">Cómo se actualiza la ITE de un año a otro</DialogTitle>
            <DialogDescription>
              Flujo de trabajo anual. Todos los datos se guardan en este navegador.
            </DialogDescription>
          </DialogHeader>
          <ol className="mt-5 space-y-4">
            {STEPS.map(s => (
              <li key={s.n} className="grid grid-cols-[48px_1fr] gap-3 border-t border-border pt-4 first:border-0 first:pt-0">
                <span className="font-mono text-2xl font-semibold text-primary">{s.n}</span>
                <div>
                  <h4 className="font-semibold">{s.title}</h4>
                  <p className="mt-1 text-sm text-muted-foreground">{s.text}</p>
                </div>
              </li>
            ))}
          </ol>
          <div className="mt-6 flex items-start gap-2 border bg-muted/50 p-3 text-xs text-muted-foreground">
            <HardDrive className="mt-0.5 h-4 w-4 shrink-0" />
            <p>
              Los expedientes, Excel y fotos se guardan localmente en este navegador. Para pasar un expediente a otro
              ordenador o móvil usa «Exportar proyecto» y luego «Importar proyecto» en el otro dispositivo.
            </p>
          </div>
        </div>
      </DialogContent>
    </Dialog>
  );
}

export function AppShell({ children }: { children: ReactNode }) {
  const [guide, setGuide] = useState(false);
  return (
    <div className="flex min-h-screen flex-col">
      <HazardBar />
      <header className="sticky top-0 z-30 border-b border-border bg-card/95 backdrop-blur">
        <div className="mx-auto flex h-16 w-full max-w-[1400px] items-center justify-between gap-4 px-4 sm:px-6">
          <Link href="/" className="shrink-0">
            <Logo />
          </Link>
          <div className="flex items-center gap-1 sm:gap-3">
            <Link href="/actualizar" className="mono-label border border-primary bg-primary px-2.5 py-2 text-primary-foreground hover:bg-primary/90">
              Actualizar ITE
            </Link>
            <Link
              href="/"
              className="mono-label hidden px-2 py-2 text-muted-foreground transition-colors hover:text-foreground sm:inline"
            >
              Expedientes
            </Link>
            <button
              onClick={openCredentials}
              aria-label="Credenciales"
              className="mono-label inline-flex items-center gap-1.5 border border-input px-2.5 py-2 transition-colors hover:border-foreground/40"
            >
              <KeyRound className="h-3.5 w-3.5" />
              <span className="hidden md:inline">Credenciales</span>
            </button>
            <button
              onClick={() => setGuide(true)}
              className="mono-label inline-flex items-center gap-1.5 border border-input px-2.5 py-2 transition-colors hover:border-foreground/40"
            >
              <HelpCircle className="h-3.5 w-3.5" />
              <span className="hidden sm:inline">Guía</span>
            </button>
          </div>
        </div>
      </header>
      <main className="mx-auto w-full max-w-[1400px] flex-1 px-4 py-6 sm:px-6 sm:py-8">{children}</main>
      <footer className="border-t border-border bg-card">
        <div className="mono-label mx-auto flex w-full max-w-[1400px] flex-wrap items-center justify-between gap-2 px-4 py-3 text-[10px] text-muted-foreground sm:px-6">
          <span>GSA · Gestión de Sistemas de Almacenaje · ITE UNE 58014 / UNE-EN 15635</span>
          <span>Datos guardados en este navegador</span>
        </div>
      </footer>
      <GuideDialog open={guide} onOpenChange={setGuide} />
      <CredentialsDialog />
    </div>
  );
}
