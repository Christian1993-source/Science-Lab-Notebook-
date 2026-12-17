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

## Recuperación de informes pausados

El detector automático está desactivado. Los informes pausados en una versión anterior se pueden recuperar con la clave docente. La copia permanece en el navegador. La opción de eliminar el informe desde esta pantalla se retiró.

Para ejecutar las pruebas del código de detección retirado y de recuperación con Node 24, usar `node --test writing-guard.test.js`.
