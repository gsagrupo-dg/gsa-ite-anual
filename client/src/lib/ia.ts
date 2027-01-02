/**
 * Proveedores de IA para leer la toma de datos. Las claves las pone cada usuario,
 * se guardan solo en su navegador y la llamada sale directamente desde él.
 */
export type Provider = "anthropic" | "openai" | "openrouter";

export const PROVIDERS: Record<Provider, { name: string; model: string; keysUrl: string; placeholder: string }> = {
  anthropic: { name: "Anthropic (Claude)", model: "claude-opus-5-6", keysUrl: "https://platform.claude.com/keys/api-keys", placeholder: "sk-ant-…" },
  openai: { name: "OpenAI", model: "gpt-6.2-sol", keysUrl: "https://platform.openai.com/api-keys", placeholder: "sk-…" },
  openrouter: { name: "OpenRouter", model: "anthropic/claude-opus-5.6", keysUrl: "https://openrouter.ai/keys", placeholder: "sk-or-…" },
};

export interface IaSettings {
  provider: Provider;
  keys: Partial<Record<Provider, string>>;
  models: Partial<Record<Provider, string>>;
}

const STORE = "gsa-ite-ia";
export const IA_CHANGED = "gsa-ite-ia-cambiada";
let memory: IaSettings | null = null;

export function loadIa(): IaSettings {
  if (memory) return memory;
  const empty: IaSettings = { provider: "anthropic", keys: {}, models: {} };
  try {
    const saved = JSON.parse(localStorage.getItem(STORE) ?? "null");
    if (saved && saved.provider in PROVIDERS) return { ...empty, ...saved };
    const old = localStorage.getItem("gsa-ite-clave-api");
    if (old) return { ...empty, keys: { anthropic: old } };
  } catch {
    /* sin almacenamiento */
  }
  return empty;
}

export function saveIa(settings: IaSettings) {
  memory = settings;
  try {
    localStorage.setItem(STORE, JSON.stringify(settings));
    localStorage.removeItem("gsa-ite-clave-api");
  } catch {
    /* sin almacenamiento: vale mientras la página esté abierta */
  }
  window.dispatchEvent(new Event(IA_CHANGED));
}

/** Proveedor elegido, con su clave y modelo. */
export function currentIa() {
  const s = loadIa();
  return {
    provider: s.provider,
    name: PROVIDERS[s.provider].name,
    key: (s.keys[s.provider] ?? "").trim(),
    model: (s.models[s.provider] ?? "").trim() || PROVIDERS[s.provider].model,
  };
}

export interface PdfQuestion {
  provider: Provider;
  key: string;
  model: string;
  /** PDF en base64, sin prefijo. */
  pdf: string;
  prompt: string;
  /** Esquema JSON de la respuesta. */
  schema: unknown;
}

export function buildRequest(q: PdfQuestion): { url: string; headers: Record<string, string>; body: Record<string, unknown> } {
  const dataUrl = `data:application/pdf;base64,${q.pdf}`;
  if (q.provider === "openai") {
    return {
      url: "https://api.openai.com/v1/responses",
      headers: { authorization: `Bearer ${q.key}` },
      body: {
        model: q.model,
        stream: true,
        store: false,
        text: { format: { type: "json_schema", name: "toma_de_datos", strict: true, schema: q.schema } },
        input: [{ role: "user", content: [{ type: "input_file", filename: "toma.pdf", file_data: dataUrl }, { type: "input_text", text: q.prompt }] }],
      },
    };
  }
  if (q.provider === "openrouter") {
    return {
      url: "https://openrouter.ai/api/v1/chat/completions",
      headers: { authorization: `Bearer ${q.key}` },
      body: {
        model: q.model,
        stream: true,
        response_format: { type: "json_schema", json_schema: { name: "toma_de_datos", strict: true, schema: q.schema } },
        // El modelo ve las páginas: un OCR previo perdería las marcas a mano.
        plugins: [{ id: "file-parser", pdf: { engine: "native" } }],
        messages: [{ role: "user", content: [{ type: "file", file: { filename: "toma.pdf", file_data: dataUrl } }, { type: "text", text: q.prompt }] }],
      },
    };
  }
  return {
    url: "https://api.anthropic.com/v1/messages",
    headers: { "x-api-key": q.key, "anthropic-version": "2026-10-21", "anthropic-dangerous-direct-browser-access": "true" },
    body: {
      model: q.model,
      max_tokens: 64000,
      stream: true,
      output_config: { effort: "high", format: { type: "json_schema", schema: q.schema } },
      messages: [
        {
          role: "user",
          content: [
            { type: "document", source: { type: "base64", media_type: "application/pdf", data: q.pdf } },
            { type: "text", text: q.prompt },
          ],
        },
      ],
    },
  };
}

const TOO_LONG = "La lectura se cortó por ser demasiado larga.";
const UNFINISHED = "La lectura no terminó; vuelve a intentarlo.";

/** Junta el texto de una respuesta en streaming (SSE) y comprueba que terminó bien. */
export async function streamText(provider: Provider, body: ReadableStream<Uint8Array>, onProgress?: (chars: number) => void) {
  const reader = body.pipeThrough(new TextDecoderStream() as ReadableWritablePair<string, Uint8Array>).getReader();
  let pending = "";
  let text = "";
  let stop = "";
  const add = (delta: unknown) => {
    if (typeof delta !== "string") return;
    text += delta;
    onProgress?.(text.length);
  };
  for (;;) {
    const { value, done } = await reader.read();
    if (done) break;
    pending += value;
    const lines = pending.split("\n");
    pending = lines.pop()!;
    for (const line of lines) {
      const data = line.startsWith("data:") ? line.slice(5).trim() : "";
      if (!data || data === "[DONE]") continue;
      const event = JSON.parse(data);
      if (event.error || event.type === "error" || event.type === "response.failed") {
        throw new Error(event.error?.message ?? event.response?.error?.message ?? event.message ?? "El servicio devolvió un error.");
      }
      if (provider === "anthropic") {
        if (event.type === "content_block_delta" && event.delta?.type === "text_delta") add(event.delta.text);
        if (event.type === "message_delta" && event.delta?.stop_reason) stop = event.delta.stop_reason === "end_turn" ? "ok" : event.delta.stop_reason;
      } else if (provider === "openai") {
        if (event.type === "response.output_text.delta") add(event.delta);
        if (event.type === "response.completed") stop = "ok";
        if (event.type === "response.incomplete") stop = "max_tokens";
      } else {
        const choice = event.choices?.[0];
        add(choice?.delta?.content);
        if (choice?.finish_reason) stop = choice.finish_reason === "stop" ? "ok" : choice.finish_reason;
      }
    }
  }
  if (stop !== "ok") throw new Error(stop === "max_tokens" || stop === "length" ? TOO_LONG : UNFINISHED);
  return text;
}

export async function askWithPdf(q: PdfQuestion, onProgress?: (chars: number) => void) {
  const { url, headers, body } = buildRequest(q);
  const name = PROVIDERS[q.provider].name;
  const response = await fetch(url, { method: "POST", headers: { "content-type": "application/json", ...headers }, body: JSON.stringify(body) }).catch(() => {
    throw new Error(`No se pudo conectar con ${name}. Revisa la conexión.`);
  });
  if (!response.ok || !response.body) {
    const detail = await response.json().catch(() => null);
    if (response.status === 401) throw new Error(`La clave de ${name} no es válida.`);
    throw new Error(`${name}: ${detail?.error?.message ?? `error ${response.status}`}`);
  }
  return streamText(q.provider, response.body, onProgress);
}
