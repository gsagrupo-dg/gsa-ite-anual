/**
 * NTP 852 (INSST): un daño en ámbar que no se repara en 4 semanas pasa a tratarse como rojo.
 * Entre una ITE anual y la siguiente ese plazo siempre ha pasado.
 */
import { statusText } from "./anexo";
import type { InspectionElement } from "./types";

export function ambarVencido(e: InspectionElement) {
  return (
    !!e.originId &&
    (e.estado === "abierto" || e.estado === "por_revisar") &&
    e.severidad === "amarillo" &&
    /[aá]mbar|amarillo/i.test(statusText(e)) &&
    !e.anexo?.ambarMantenido
  );
}

export function pasarARojo(e: InspectionElement): InspectionElement {
  return { ...e, severidad: "rojo", anexo: { ...e.anexo, estadoTexto: undefined }, updatedAt: Date.now() };
}
