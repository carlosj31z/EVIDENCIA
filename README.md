# FASC-205 · Evidencia visual de Controles de Cambio

App web estática (Vercel) con Supabase como base de datos y almacenamiento de imágenes.

## Qué hace
- **Importar Excel de CC**: lee el Excel de controles de cambio pendientes (hoja 1, encabezado "CÓDIGO CC"). Une las filas de continuación (celdas combinadas, varias líneas de descripción, varios responsables). Al reimportar, actualiza los datos del Excel sin borrar imágenes ni lo editado; las acciones que ya no figuran se ocultan.
- **Tabla con filtros tipo Excel**: cada columna tiene ▾ con ordenar A→Z / Z→A, buscador, "(Seleccionar todo)" y conteo por valor. Búsqueda global arriba.
- **Filtro inverso**: en el buscador de cada columna elige *Contiene* o *No contiene* (p. ej. `RMD` → *No contiene* muestra todo menos RMD). La búsqueda global tiene el mismo botón *Contiene / Excluye*. Se pueden poner varios términos separados por coma: `RMD, LM`.
- **Panel de la acción**: sección, planta (1/2), anexo y texto de la acción precargados desde el Excel y editables. Pegar imágenes con **Ctrl+V**, arrastrar o elegir archivos. Ordenar, eliminar y **editar** (rotar, recortar, resaltar con recuadro, flecha, deshacer, restaurar original).
- **Vista previa** del formato tal como se imprime (A4 vertical, escala 95 %), página por página.
- **Descargar**: genera `FASC-205-03 EVIDENCIA VISUAL <CÓDIGO> ACCION <N>.xlsx` sobre la plantilla original (logo, encabezado "GARANTÍA DE LA CALIDAD", pie "FASC-205-03", márgenes y área de impresión). Imágenes centradas; 1, 2 o 4 por hoja (automático o elegido). Si hay más hojas, se repite el encabezado del formato (filas 1–17) en cada una.

## Puesta en marcha
1. **Supabase** → SQL Editor → pega y ejecuta `supabase/setup.sql` (crea `cc_acciones`, `cc_evidencias`, el bucket privado `evidencias` y las políticas).
2. `config.js` ya tiene la URL y la anon key del proyecto.
3. **Vercel**: sube esta carpeta a un repositorio de GitHub e impórtalo en Vercel (Framework preset: *Other*, sin build command, output = raíz). También sirve `npx vercel` desde la carpeta.
4. Abre la app → **Importar Excel de CC** → elige el Excel de pendientes.

## Cargar los pendientes DOC desde el Registro de CC completo
El Excel "REGISTRO DE CONTROLES DE CAMBIO P1-P2" (hojas ACCIONES CC y REGISTRO CC) se importa directo con **Importar Excel de CC**: la app lo reconoce y carga todas las acciones DOC abiertas. Las que se cierran en un Excel más nuevo se ocultan al reimportar.
Alternativa sin la app (base nueva):
1. `python3 scripts/generar_doc_pendientes.py "<ruta>/REGISTRO_DE_CONTROLES_DE_CAMBIO_P1-P2.xlsx"`
2. Genera en `datos/` (carpeta ignorada por git: contiene información interna):
   - `levantar_bd.sql`: esquema + todas las acciones DOC abiertas (vencidas y en plazo) de P1 y P2, clasificadas en listas de materiales, hojas de ruta, versiones de fabricación, RMD u Otro, con la sección y el estado del CC tomados de REGISTRO CC. Pégalo en Supabase → SQL Editor → Run. Se puede volver a ejecutar: actualiza los datos sin borrar imágenes ni lo editado en la app.
   - `DOC_pendientes_P1_P2.xlsx`: resumen frente al indicador DOC y lista de acciones.

## Seguridad
Las políticas permiten leer/escribir con la anon key: cualquiera que tenga el link puede usar la app. Para uso interno conviene activar **Vercel → Settings → Deployment Protection** (contraseña o solo miembros del equipo) o agregar login con Supabase Auth y cambiar las políticas a `authenticated`.

## Archivos
- `index.html` · interfaz y estilos
- `app.js` · lógica y plantilla (importación, filtros, editor, vista previa, generación del .xlsx)
- (la plantilla FASC-205-03 y el logo van incluidos dentro de `app.js`)
- `config.js` · conexión a Supabase
- `supabase/setup.sql` · tablas, bucket y políticas
