# GSA ITE Anual

React / Express / tRPC / Drizzle starter, adapted from the Sandbox web-db-user template.

- `pnpm dev`: development server; honors `PORT` (default 3000).
- `pnpm build` / `pnpm start`: build and serve `dist/index.js` and `dist/public/`.
- `pnpm db:migrate`: apply checked-in migrations. `pnpm db:push`: generate and apply new schema changes.
- `pnpm check` / `pnpm test`: types and application tests.

Start with the Webdev skill's default-template guide. Platform login, storage, payments and service contracts live in its shared references; read the relevant capability before extending its helper.

`server/_core/publicConfig.ts` exposes only named public runtime values. Private keys stay server-side. The platform serves managed `/manus-storage/` assets; the application does not register a second proxy.

Platform configuration is readable and editable through `webdev.config`. Default settings are initial values, not enforced constraints. The agent may modify the files, commands and configuration or follow the flexible guide for another stack.

## Anexo II (pestaña «Anexo II»)

1. Subir el Excel del Anexo II del año anterior, las fotos del día y, para verla al lado, la toma de datos escrita a mano (PDF).
2. Marcar cada daño como «Sigue» o «Reparado», añadir daños, modificaciones y estanterías nuevas, y poner cada foto por su número o su hora.
3. Generar el Excel (mismo formato que el anterior) y el PDF.

El generador está en `client/src/lib/anexo.ts` (Excel) y `client/src/lib/anexo-pdf.ts` (PDF). Los datos se guardan solo en el navegador.

Lectura automática: el botón «Leer toma de datos y rellenar» envía el PDF anotado y los datos del año anterior a la API de Claude (`client/src/lib/lectura.ts`) con una clave que introduce cada usuario y que se guarda solo en su navegador. Lo leído se revisa antes de generar.
