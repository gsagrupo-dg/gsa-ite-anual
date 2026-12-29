# Arquitectura — GSA ITE Anual

## Stack
- React 19 + Vite (modo estático, `pnpm dev:static`), TypeScript, Tailwind CSS 4, shadcn/ui, wouter, sonner.
- Persistencia 100% cliente con IndexedDB (librería `idb`). Stores: `projects`, `inspections`, `photos` (Blob comprimido), `files` (ArrayBuffer del Excel de trabajo y del anterior).
- Procesamiento de Excel con `exceljs` en el navegador (lectura con estilos, edición, imágenes, escritura).
- Imágenes comprimidas en canvas (máx. 1600 px, JPEG 0.8) antes de guardar.
- Sin backend: no hay login ni datos compartidos entre dispositivos; la transferencia se hace con exportar/importar proyecto (JSON con imágenes en base64).

## Módulos
- `client/src/lib/types.ts` — modelo de dominio y catálogos (componentes, defectos, severidades, estados).
- `client/src/lib/db.ts` — acceso a IndexedDB (CRUD de proyectos, inspecciones, fotos, archivos).
- `client/src/lib/AppData.tsx` — contexto React con proyectos/inspecciones y refresco; caché de URLs de fotos.
- `client/src/lib/images.ts` — compresión de fotos y conversión Blob ↔ dataURL.
- `client/src/lib/compare.ts` — comparación de daños entre inspecciones y diff de celdas de dos Excel.
- `client/src/lib/excel.ts` — cargar/guardar libro ExcelJS, aplicar ediciones, insertar fotos, añadir hojas de resultados y resaltar cambios.
- `client/src/lib/ite-real.ts` — adaptador del formato real GSA Anexo II; detecta las hojas de equipo y convierte sus no conformidades en elementos de inspección.
- `client/src/lib/grid.ts` — adaptador ExcelJS → modelo de rejilla (valores, estilos CSS, combinaciones).
- `client/src/lib/projectIO.ts` — exportación/importación de proyecto.
- `client/src/pages/ProjectsPage.tsx`, `ProjectPage.tsx`, `InspectionPage.tsx` + `client/src/pages/inspection/*` (pestañas).

## Rutas
- `/` — Proyectos
- `/proyecto/:id` — Proyecto (inspecciones por año)
- `/proyecto/:id/inspeccion/:iid` — Inspección (Resumen, Excel, Toma de datos, Comparativa, Fotos, Exportar)

## Estilos de diseño considerados
1. **Expediente técnico suizo-industrial** — papel blanco, grafito, rejilla de formulario, rojo carmín GSA y acentos de señalización tipo cinta de peligro. (p=0.07, elegido)
2. Blueprint nocturno — azul marino profundo con líneas cian de plano técnico. (p=0.05)
3. Almacén modular — tarjetas neumórficas con sombras suaves y esquinas redondeadas. (p=0.04)

## Diseño elegido: Expediente técnico suizo-industrial

- **Movimiento**: Swiss International Style aplicado a documentación técnica de campo (estilo FEM/EN forms).
- **Principios**: precisión y jerarquía tipográfica; datos sobre decoración; denso pero legible; color reservado para señalizar (severidad y marca GSA).
- **Filosofía de color**: base papel (#F6F4F1) y blanco para las hojas; grafito (#1E2227) para texto; rojo carmín GSA #962E33 como color propio de marca (acciones primarias, logo, barra activa). Semáforo estándar (verde #2E7D32, amarillo #E0A800, naranja #E8590C, rojo #C62828) exclusivamente para severidad, siempre con etiqueta.
- **Paradigma de layout**: no centrado; encabezados tipo "expediente" con número de sección ("01 / EXCEL", "02 / TOMA DE DATOS"), columnas laterales de metadatos, rejillas con líneas finas como formularios de inspección. En móvil todo colapsa a una columna con acciones fijas inferiores.
- **Elementos característicos**: (1) líneas de "cinta de señalización" diagonales rojo carmín/grafito en cabeceras; (2) etiquetas monoespaciadas con número de sección; (3) rejilla de formulario con bordes finos y celdas de datos en monoespaciada.
- **Interacción**: directa, sin animaciones llamativas; feedback inmediato (marcas de guardado), teclado en escritorio, botones grandes en móvil.
- **Animación**: transiciones 120–160 ms ease-out en hover/foco; fade de 150 ms al cambiar pestaña; nada más.
- **Tipografía**: `IBM Plex Sans` (texto) + `IBM Plex Mono` (datos, celdas, etiquetas de sección, números). Títulos en Plex Sans 600 con tracking ajustado; etiquetas monoespaciadas en mayúsculas 11 px.
- **Esencia de marca**: La libreta de inspección de campo de GSA, ordenada y lista para entregar al cliente. Preciso, sobrio, fiable.
- **Voz**: telegráfica y profesional. Ej.: "Sube el Excel del año pasado y empieza la revisión.", "7 daños siguen abiertos en Zona 3."
- **Wordmark**: logo GSA original (rojo carmín) + etiqueta monoespaciada "ITE ANUAL".
- **Color firma**: Carmín GSA #962E33.
