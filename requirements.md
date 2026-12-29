# Requisitos — GSA ITE Anual

Aplicación web (uso en oficina y en almacén desde móvil/tablet) para técnicos de GSA que realizan la
Inspección Técnica de Estanterías (ITE, UNE 58014 / UNE-EN 15635) de forma anual en los almacenes de clientes.

## Flujo principal pedido por el usuario

1. Subir la toma de datos y el Excel de la inspección anterior (o un Excel nuevo / plantilla de este año).
2. Tomar los nuevos datos y las fotografías de la inspección de este año.
3. Generar el nuevo Excel actualizado con **todos los cambios** respecto al año anterior (resaltados y con hoja de comparativa).

## Funcionalidades

### Proyectos (almacén / cliente)
- Crear proyecto con cliente, centro/almacén, dirección, técnico, normativa aplicable.
- Listado de proyectos con estado de la última inspección, contador de daños abiertos y año de la última ITE.
- Abrir y eliminar proyecto. Exportar e importar un proyecto completo (JSON) para pasarlo a otro dispositivo/navegador.

### Inspecciones anuales
- Cada año se crea una inspección nueva dentro del proyecto; si existe una anterior, la nueva parte de ella.
- Datos generales de la inspección: fecha, técnico, notas.
- Al partir de una inspección anterior se heredan los daños pendientes con estado "Por revisar", las zonas y la estructura (no las fotos ni las ediciones de Excel del año anterior, que quedan archivadas en su año).

### Excel
- Subir Excel de trabajo (.xlsx) de la inspección (plantilla nueva o el del año anterior para actualizarlo).
- Reconocer automáticamente el formato real GSA “ANEXO II RESULTADOS ITE”: hojas `PORTADA`, `DATOS INTERNOS. NO IMPRMIR` y hojas de equipo tipo `GENERAL`, `GENERAL (2)`, `GENERAL 1` o `GENERAL 2`.
- Al cargar un Anexo II, importar las filas de “DESCRIPCIÓN NO CONFORMIDADES” como registros de toma de datos, conservando estado/severidad, zona, número de estantería, módulo, nivel, medida, unidades y referencia de foto/info.
- Si la inspección tiene una anterior, su Excel queda como "Excel anterior" para comparar.
- Visualización fiel del Excel (estilos, anchos, combinaciones) por pestañas.
- Edición celda a celda para meter nuevos datos; las celdas editadas se marcan visualmente.
- Comparación con el Excel anterior: detección automática de celdas cambiadas, nuevas y vaciadas.
- Insertar fotografías ancladas a una celda.
- Descargar una copia rápida del Excel de trabajo actual.

### Toma de datos de daños
- Registro de daños por elemento: zona, estantería, nivel, ubicación (cuerpo), componente, tipo de daño, severidad (Rojo / Naranja / Amarillo / Verde), acción recomendada, observaciones, fotos.
- Estado de cada daño: Por revisar, Abierto, Reparado, Revisado OK.
- Lista filtrable por zona, severidad y estado, con edición, duplicado rápido, borrado.
- Fotos desde la cámara del móvil o galería, comprimidas automáticamente; varias por daño; visualizador; cada foto conserva fecha y hora local de captura y se incluye en el Excel exportado.
- Estadísticas por severidad y por zona.

### Comparativa año a año
- Cálculo automático del estado de cada daño respecto al año anterior: Nuevo, Persistente, Empeorado, Mejorado, Reparado, No localizado.
- Cambios en el Excel respecto al Excel anterior (hoja, celda, valor anterior, valor nuevo).
- Filtros y exportación de la comparativa.

### Exportación del Excel nuevo
- Copia del Excel de trabajo con: ediciones aplicadas, fotos ancladas, celdas cambiadas resaltadas.
- Hojas añadidas: Resumen ITE (datos del centro, recuentos por severidad y cambios), Comparativa anual, Registro de daños con fotos incrustadas, Fotografías, Cambios en Excel.
- Si no hay Excel base, se genera un libro nuevo con las hojas de resultados.
- Opciones: incluir fotos, resaltar cambios, incluir comparativa.

### Persistencia
- Todo se guarda localmente en el navegador (IndexedDB): proyectos, inspecciones, Excel y fotos.

## Restricciones de plataforma
- Frontend estático (sin servidor ni base de datos gestionada): el procesamiento de Excel (ExcelJS) y las fotos ocurren en el navegador.
- Idiomas: interfaz en español. Zona horaria de fechas: local.
