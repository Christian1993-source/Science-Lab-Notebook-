# Science Lab Notebook

Aplicación web académica para redactar informes de laboratorio con formato institucional y descarga directa en PDF.

## Funcionalidades principales

- Diseño moderno y adaptable con espacios separados para MYP y DP.
- Campo `Class Code` dentro de Student Information para anotar el código indicado en clase.
- MYP conserva las 12 secciones del informe actual.
- DP organiza el informe en Research Design, Data Analysis, Conclusion y Evaluation.
- Cada sección puede excluirse y restaurarse; solo las activas aparecen en el PDF.
- Información obligatoria del estudiante:
  - `Title of Experiment`
  - `Student Name`
  - `Date`
- 12 secciones del informe (texto + tablas editables para `Raw Data` y `Processed Data`).
- En `Processed Data` se incluye `Sample Calculations`.
- Restricción anti copy-paste:
  - Bloquea `Ctrl+V / Cmd+V`
  - Bloquea evento `paste`
  - Bloquea clic derecho/context menu
  - Muestra alerta: `Paste is disabled. Please write your own work.`
  - Bloquea cortar, copiar, pegar, arrastrar y soltar, menú contextual e inserciones masivas anormales.
  - Registra en el informe final la cantidad de intentos bloqueados.
- Autosave dual:
  - Cada 15 segundos
  - 3 segundos después de dejar de escribir
  - Guarda en base de datos (Supabase) y en `localStorage` como respaldo offline.
- Botones visibles: `Save Draft` y `Download Final Report`.
- Estados de documento:
  - `Draft`
  - `Submitted` (bloquea edición)
- Entrega final:
  - Genera PDF académico con márgenes de 1 inch.
  - Si la libreta se abre directamente desde Finder o el servidor no está disponible, genera el PDF localmente como respaldo.
  - Incluye solo secciones con contenido.
  - Numera secciones automáticamente.
  - Dibuja tablas con líneas visibles.
  - Descarga automática del PDF al estudiante.

## Science Practice

`practice.html` provides MYP Chemistry, DP Physics 1, and DP Physics 2 practice. Add teacher-supplied quizzes to the matching course in `practice-data.json`; keep existing quiz IDs and questions when adding new topics. Course lists show titles in bullet points. Selecting an answer immediately shows correct/incorrect feedback and the correct answer, then locks that question for the attempt. Numeric answers are checked on change after entry. After every question is answered, the final score and percentage appear automatically without submission. Unlimited retries start a fresh attempt. Scores are displayed for the current attempt only; there is no teacher gradebook or cross-device storage.

Each quiz has a unique `id` within its course, a `title`, optional `description`, and a nonempty `questions` array. Each question is worth one point. Supported question formats:

```json
{ "type": "choice", "prompt": "Teacher-supplied question", "options": ["Option A", "Option B"], "answer": 0, "explanation": "Optional teacher-supplied explanation" }
```

Choice `answer` is a zero-based option index. Numeric questions use a numeric `answer`, optional nonnegative absolute `tolerance` (default 0), and optional display `unit`:

```json
{ "type": "numeric", "prompt": "Teacher-supplied problem", "answer": 2.5, "tolerance": 0.01, "unit": "m/s" }
```

Keep course quiz lists empty until actual questions are supplied. Content is public, as appropriate for student practice; answer keys are included in the downloaded quiz data.

## Stack

- Frontend: HTML + CSS + JavaScript moderno
- Backend: Node.js + Express
- Base de datos: Supabase (con fallback en memoria para desarrollo sin credenciales)
- PDF: PDFKit en el servidor + jsPDF y jsPDF-AutoTable incluidos localmente para conservar el mismo formato al abrir desde Finder.

## Instalación local

1. Entrar al proyecto:

```bash
cd libreta-de-laboratorio
```

2. Instalar dependencias:

```bash
npm install
```

3. Crear `.env` desde `.env.example`:

```bash
cp .env.example .env
```

4. Configurar Supabase en `.env`.

5. (Supabase) Crear tabla ejecutando:

Archivo: `sql/supabase_schema.sql`

6. Levantar servidor:

```bash
npm run dev
```

7. Abrir:

`http://localhost:3000`

## Variables de entorno

- `PORT`: puerto del servidor.
- `SUPABASE_URL`: URL del proyecto Supabase.
- `SUPABASE_SERVICE_ROLE_KEY`: key con permisos para insertar/actualizar.
- `SUPABASE_TABLE`: nombre de la tabla (default `lab_reports`).

## Subir a GitHub

```bash
git add .
git commit -m "feat: science lab notebook with autosave and local PDF download"
git push
```

## Revisión de posible automatización en informes

La versión de revisión detiene la edición y la descarga del informe cuando se activa una regla de `writing-guard.js`. Los umbrales son provisionales. Deben probarse con los métodos de entrada autorizados en clase. Un aviso no identifica una herramienta ni demuestra falta académica. El detector considera los campos de texto de las secciones del informe. Excluye los campos que permiten pegar enlaces, los datos personales, los ensayos y las actividades de práctica. Al cargar un ejemplo o restaurar un informe se actualiza el punto de partida.

Cada campo de texto del informe puede activar el bloqueo por sí solo si acumula 35 caracteres en 4 segundos sin una pausa de 1.5 segundos ni una corrección. El detector también comprueba la escritura rápida sin correcciones ni pausas de 1.5 segundos, aunque varíe el ritmo. Activa una revisión si se introducen 330 caracteres en 30 segundos, o 200 en 25 segundos repartidos entre al menos tres campos de 25 caracteres o más cada uno. Los contadores se mantienen en memoria. El aviso «Writing monitor active · v6» se muestra al iniciar el monitor.

Para evaluar el ritmo, la libreta calcula la media y la variación de los intervalos entre inserciones simples. Una secuencia de al menos 40 segundos y 160 intervalos con un coeficiente de variación de hasta 0.18, o de al menos 90 segundos y 300 intervalos con un coeficiente de hasta 0.33, activa la revisión. Una pausa de 1.5 segundos, una corrección o una entrada exenta interrumpe la secuencia. Estas reglas son hipótesis de trabajo pendientes de validación en clase.

La libreta guarda contadores por segundo, agregados y el tiempo del último cambio en memoria, sin historial de teclas. El bloqueo guarda en el perfil del navegador un identificador de incidente, el identificador aleatorio del informe, una hora y un motivo. La copia de recuperación se cifra en IndexedDB antes de retirar la sesión y el borrador local que corresponde al mismo informe. Si falla ese paso, se muestra un aviso y se conserva el trabajo previo. Las demás pestañas de la libreta quedan pausadas. Hay que dejarlas abiertas para conservar sus cambios.

La clave docente permite restaurar el informe en la pestaña del desbloqueo. El informe se abre directamente después del desbloqueo. La contraseña de clase se usa al iniciar una sesión normal. Al restaurar, usar **Save Draft** antes de cerrar la pestaña. La clave docente se conserva fuera del repositorio. El archivo `review-key.js` contiene la clave pública y la privada cifrada. Cambiar el par de claves sin recuperar primero los informes pausados impediría abrirlos con la clave nueva.

El sitio estático solo dispone de controles locales. El bloqueo no se extiende a otros perfiles, navegadores o equipos. Borrar los datos del sitio elimina también la copia de recuperación. La validación local no sustituye el control de acceso del servidor o la administración del equipo por la escuela.

Para ejecutar las pruebas de simulación y recuperación con Node 24, usar `node --test writing-guard.test.js`.
