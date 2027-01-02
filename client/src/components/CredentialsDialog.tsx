/** Panel de credenciales de los proveedores de IA. */
import { Dialog, DialogContent, DialogDescription, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { currentIa, IA_CHANGED, loadIa, PROVIDERS, saveIa, type Provider } from "@/lib/ia";
import { useEffect, useState } from "react";

const OPEN = "gsa-ite-abrir-credenciales";

export const openCredentials = () => window.dispatchEvent(new Event(OPEN));

/** Proveedor activo; se actualiza al cambiarlo en el panel. */
export function useIa() {
  const [ia, setIa] = useState(currentIa);
  useEffect(() => {
    const refresh = () => setIa(currentIa());
    window.addEventListener(IA_CHANGED, refresh);
    return () => window.removeEventListener(IA_CHANGED, refresh);
  }, []);
  return ia;
}

const input = "h-9 w-full min-w-0 border border-input bg-card px-2 text-sm";

export function CredentialsDialog() {
  const [open, setOpen] = useState(false);
  const [settings, setSettings] = useState(loadIa);

  useEffect(() => {
    const show = () => {
      setSettings(loadIa());
      setOpen(true);
    };
    window.addEventListener(OPEN, show);
    return () => window.removeEventListener(OPEN, show);
  }, []);

  const change = (next: typeof settings) => {
    setSettings(next);
    saveIa(next);
  };

  return (
    <Dialog open={open} onOpenChange={setOpen}>
      <DialogContent className="max-h-[90vh] overflow-y-auto sm:max-w-lg">
        <DialogHeader>
          <DialogTitle className="font-mono text-lg">Credenciales de IA</DialogTitle>
          <DialogDescription>
            Hace falta una sola clave para leer las anotaciones a mano. Se guarda solo en este navegador: no la pongas en un ordenador compartido.
          </DialogDescription>
        </DialogHeader>
        <div className="space-y-3">
          {(Object.keys(PROVIDERS) as Provider[]).map(id => {
            const p = PROVIDERS[id];
            const active = settings.provider === id;
            return (
              <fieldset key={id} className={`space-y-2 border p-3 ${active ? "border-primary" : "border-border"}`}>
                <label className="flex items-center gap-2 font-medium">
                  <input type="radio" name="proveedor" checked={active} onChange={() => change({ ...settings, provider: id })} />
                  {p.name}
                </label>
                <input
                  type="password"
                  autoComplete="off"
                  aria-label={`Clave de ${p.name}`}
                  placeholder={`Clave (${p.placeholder})`}
                  className={input}
                  value={settings.keys[id] ?? ""}
                  onChange={e => change({ ...settings, provider: id, keys: { ...settings.keys, [id]: e.target.value } })}
                />
                <label className="block">
                  <span className="mono-label text-muted-foreground">Modelo</span>
                  <input
                    className={input}
                    placeholder={p.model}
                    value={settings.models[id] ?? ""}
                    onChange={e => change({ ...settings, models: { ...settings.models, [id]: e.target.value } })}
                  />
                </label>
                <a href={p.keysUrl} target="_blank" rel="noreferrer" className="text-sm text-primary underline">
                  Crear una clave
                </a>
              </fieldset>
            );
          })}
        </div>
        <button type="button" onClick={() => setOpen(false)} className="h-10 border border-primary bg-primary px-4 text-sm font-medium text-primary-foreground">
          Listo
        </button>
      </DialogContent>
    </Dialog>
  );
}
