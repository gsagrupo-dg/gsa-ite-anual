# GSA ITE Anual

React / Express / tRPC / Drizzle starter, adapted from the Sandbox web-db-user template.

- `pnpm dev`: development server; honors `PORT` (default 3000).
- `pnpm build` / `pnpm start`: build and serve `dist/index.js` and `dist/public/`.
- `pnpm db:migrate`: apply checked-in migrations. `pnpm db:push`: generate and apply new schema changes.
- `pnpm check` / `pnpm test`: types and application tests.

Start with the Webdev skill's default-template guide. Platform login, storage, payments and service contracts live in its shared references; read the relevant capability before extending its helper.

`server/_core/publicConfig.ts` exposes only named public runtime values. Private keys stay server-side. The platform serves managed `/manus-storage/` assets; the application does not register a second proxy.

Platform configuration is readable and editable through `webdev.config`. Default settings are initial values, not enforced constraints. The agent may modify the files, commands and configuration or follow the flexible guide for another stack.

## Actualizar una ITE

1. En «Credenciales», poner una clave de Anthropic, OpenAI u OpenRouter (se guarda solo en el navegador).
2. En «Actualizar ITE», subir el Excel del Anexo II del año anterior, la toma de datos anotada a mano (PDF) y las fotos.
3. Revisar lo leído en la pestaña «Anexo II» y generar el Excel y el PDF.

Sin clave todo funciona igual, pero los cambios se escriben a mano. Código: `client/src/lib/anexo.ts` (Excel), `anexo-pdf.ts` (PDF), `lectura.ts` e `ia.ts` (lectura con IA).
