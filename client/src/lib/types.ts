export type Severity = "verde" | "amarillo" | "naranja" | "rojo";

export type ElementStatus = "por_revisar" | "abierto" | "reparado" | "ok";

export interface InspectionElement {
  id: string;
  zona: string;
  estanteria: string;
  nivel: string;
  ubicacion: string;
  componente: string;
  dano: string;
  severidad: Severity;
  accion: string;
  observaciones: string;
  estado: ElementStatus;
  /** Id del elemento equivalente en la inspección anterior (herencia anual). */
  originId: string | null;
  photoIds: string[];
  createdAt: number;
  updatedAt: number;
  /** Columnas del Anexo II (tabla de no conformidades). */
  anexo?: AnexoFields;
}

export interface AnexoFields {
  /** Texto exacto de la columna ESTADO del Excel (AMBAR, *, vacío…). */
  estadoTexto?: string;
  medida?: string;
  seccion?: string;
  modulo?: string;
  dt?: string;
  lado?: string;
  unidades?: string;
  /** Hoja del Excel (o id de la estantería nueva) donde va el daño. */
  hoja?: string;
  /** Daño nuevo añadido por la lectura automática (se sustituye al volver a leer). */
  leido?: boolean;
  /** El técnico decidió dejarlo en ámbar pese a haber pasado el plazo. Vale solo para este año. */
  ambarMantenido?: boolean;
  /** Texto de FOTO/INFO que no es un número de foto. */
  info?: string;
}

export interface AnexoShelf {
  id: string;
  /** Hoja del Excel anterior; null si la estantería es nueva. */
  sheet: string | null;
  /** Celdas de cabecera cambiadas, por referencia ("C9", "H13"…). */
  cells: Record<string, string>;
  generalPhotoId?: string | null;
  /** Estantería nueva creada por la lectura automática. */
  leido?: boolean;
}

export interface AnexoData {
  informe?: string;
  coverPhotoId?: string | null;
  shelves: AnexoShelf[];
}

export type CellKind = "empty" | "number" | "date" | "text";

export interface CellEdit {
  value: string;
  previous: string;
  previousKind: CellKind;
  ts: number;
}

/** Ediciones por hoja; clave "fila:columna" (1-based). */
export type SheetEdits = Record<string, Record<string, CellEdit>>;

export interface AnchoredPhoto {
  id: string;
  photoId: string;
  sheet: string;
  row: number;
  col: number;
  width: number;
  height: number;
}

export interface Inspection {
  id: string;
  projectId: string;
  year: number;
  fecha: string; // yyyy-mm-dd
  tecnico: string;
  notas: string;
  prevId: string | null;
  elements: InspectionElement[];
  cellEdits: SheetEdits;
  anchoredPhotos: AnchoredPhoto[];
  anexo?: AnexoData;
  createdAt: number;
  updatedAt: number;
}

export interface Project {
  id: string;
  cliente: string;
  centro: string;
  direccion: string;
  tecnico: string;
  normas: string;
  createdAt: number;
  updatedAt: number;
}

export interface Photo {
  id: string;
  inspectionId: string;
  blob: Blob;
  width: number;
  height: number;
  caption: string;
  /** Elemento al que está vinculada (opcional). */
  elementId: string | null;
  /** "excel" si está anclada a una celda, "dano" si pertenece a un daño, "suelta". */
  kind: "excel" | "dano" | "suelta";
  takenAt: number;
  /** Nombre del archivo original (IMG_0292.JPG), para buscarla por número. */
  name?: string;
}

/** work: Excel de trabajo; prev: Excel anterior; notes: toma de datos escrita a mano (PDF). */
export type FileRole = "work" | "prev" | "notes";

export interface StoredFile {
  key: string;
  inspectionId: string;
  role: FileRole;
  name: string;
  size: number;
  savedAt: number;
  buffer: ArrayBuffer;
}

export interface ProjectBundle {
  format: "gsa-ite-project";
  version: 1;
  exportedAt: number;
  project: Project;
  inspections: Inspection[];
  files: { inspectionId: string; role: FileRole; name: string; buffer: string }[];
  photos: {
    id: string;
    inspectionId: string;
    caption: string;
    elementId: string | null;
    kind: Photo["kind"];
    takenAt: number;
    name?: string;
    dataUrl: string;
  }[];
}

export const SEVERITIES: {
  id: Severity;
  label: string;
  short: string;
  color: string;
  soft: string;
  text: string;
  rank: number;
  description: string;
}[] = [
  {
    id: "rojo",
    label: "Rojo · Riesgo grave",
    short: "Rojo",
    color: "#C62828",
    soft: "#FBE9E9",
    text: "#8E1B1B",
    rank: 4,
    description: "Descargar inmediatamente y sustituir antes de volver a cargar.",
  },
  {
    id: "naranja",
    label: "Naranja · Riesgo importante",
    short: "Naranja",
    color: "#E8590C",
    soft: "#FDF0E7",
    text: "#9C3A08",
    rank: 3,
    description: "Descargar en plazo definido; reparar o sustituir el elemento.",
  },
  {
    id: "amarillo",
    label: "Amarillo · Riesgo leve",
    short: "Amarillo",
    color: "#D4A106",
    soft: "#FCF6DC",
    text: "#7A5C00",
    rank: 2,
    description: "No afecta a la seguridad a corto plazo; vigilar en próxima inspección.",
  },
  {
    id: "verde",
    label: "Verde · Sin riesgo",
    short: "Verde",
    color: "#2E7D32",
    soft: "#E9F4EA",
    text: "#1E5B22",
    rank: 1,
    description: "Estado correcto, sin acción.",
  },
];

export const SEVERITY_ORDER: Severity[] = ["rojo", "naranja", "amarillo", "verde"];

export function severityInfo(id: Severity) {
  return SEVERITIES.find(s => s.id === id) ?? SEVERITIES[3];
}

export function severityRank(id: Severity) {
  return severityInfo(id).rank;
}

export const STATUSES: { id: ElementStatus; label: string; color: string; soft: string }[] = [
  { id: "por_revisar", label: "Por revisar", color: "#5F6B7A", soft: "#EEF1F4" },
  { id: "abierto", label: "Abierto", color: "#C62828", soft: "#FBE9E9" },
  { id: "reparado", label: "Reparado", color: "#2E7D32", soft: "#E9F4EA" },
  { id: "ok", label: "Revisado OK", color: "#2563A8", soft: "#E8F0FA" },
];

export function statusInfo(id: ElementStatus) {
  return STATUSES.find(s => s.id === id) ?? STATUSES[0];
}

export const COMPONENTS: string[] = [
  "Montante",
  "Larguero",
  "Placa de base",
  "Arriostramiento horizontal",
  "Arriostramiento diagonal",
  "Barra de seguridad de larguero",
  "Conector / lóbrega",
  "Cruce de montante",
  "Junta de montante",
  "Protección de montante",
  "Tope / grapa de palé",
  "Malla de fondo",
  "Guía de suelo",
  "Señalización de carga",
  "Pasillo / suelo",
  "Estructura en general",
];

export const DEFECTS: string[] = [
  "Abolladura",
  "Deformación / flexión",
  "Giro / torsión",
  "Fisura / rotura",
  "Corrosión / óxido",
  "Daño por carretilla",
  "Larguero desplazado",
  "Larguero suelto / mal enclavado",
  "Falta de barra de seguridad",
  "Falta de protección de montante",
  "Falta de señalización",
  "Tornillo / fijación suelta",
  "Soldadura dañada",
  "Ausencia de elemento",
  "Otro",
];

export const ACTIONS: string[] = [
  "Sustituir elemento",
  "Descargar y precintar",
  "Descargar, reparar y recargar",
  "Reparar en taller",
  "Enderezar en obra",
  "Apretar / sustituir fijación",
  "Instalar elemento que falta",
  "Sustituir por pieza compatible",
  "Repintar / tratar corrosión",
  "Vigilar en próxima inspección",
  "Sin acción",
];

export const NORMAS_DEFAULT = "UNE 58014:2010 · UNE-EN 15635";

export function locationKey(e: Pick<InspectionElement, "zona" | "estanteria" | "nivel" | "ubicacion" | "componente" | "dano">) {
  const n = (s: string) => s.trim().toLowerCase().replace(/\s+/g, " ");
  return [e.zona, e.estanteria, e.nivel, e.ubicacion, e.componente, e.dano].map(n).join("|");
}

export function elementLocation(e: InspectionElement) {
  const parts = [e.zona && `Zona ${e.zona}`, e.estanteria && `Est. ${e.estanteria}`, e.nivel && `Niv. ${e.nivel}`, e.ubicacion && `Ub. ${e.ubicacion}`];
  return parts.filter(Boolean).join(" · ");
}

export const CHANGE_TYPES = [
  { id: "nuevo", label: "Nuevo", color: "#C62828", soft: "#FBE9E9", description: "Daño no registrado el año anterior." },
  { id: "empeorado", label: "Empeorado", color: "#E8590C", soft: "#FDF0E7", description: "Mismo daño con mayor severidad." },
  { id: "persistente", label: "Persistente", color: "#B7791F", soft: "#FBF3E2", description: "Mismo daño y severidad que el año anterior." },
  { id: "mejorado", label: "Mejorado", color: "#2563A8", soft: "#E8F0FA", description: "Mismo daño con menor severidad." },
  { id: "reparado", label: "Reparado", color: "#2E7D32", soft: "#E9F4EA", description: "Daño del año anterior ya corregido." },
  { id: "no_localizado", label: "No localizado", color: "#5F6B7A", soft: "#EEF1F4", description: "Daño del año anterior no encontrado ni marcado." },
  { id: "por_revisar", label: "Por revisar", color: "#7A5C00", soft: "#FCF6DC", description: "Heredado del año anterior, pendiente de comprobar." },
] as const;

export type ChangeType = (typeof CHANGE_TYPES)[number]["id"];

export function changeTypeInfo(id: ChangeType) {
  return CHANGE_TYPES.find(c => c.id === id) ?? CHANGE_TYPES[2];
}
