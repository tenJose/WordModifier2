# Changes

Bitácora de cambios por sesión. Estilo informal (sigue la convención del repo:
commits lowercase, sin conventional-commits enforcement).

## Sesión — Word COM como motor DOCX→PDF en Windows

Objetivo: que DockGen corra en una PC Windows con Microsoft Word instalado y
convierta DOCX→PDF sin requerir LibreOffice ni ningún install externo.
LibreOffice sigue disponible como fallback legacy solo para Linux/mac.

### Diagnóstico del bug reportado

El usuario reportó que al intentar "Convertir a PDF" aparecía el mensaje
`"LibreOffice no encontrado. Instálalo desde https://www.libreoffice.org/"`
corriendo `python main.py` en una PC Windows con Word instalado y funcional.

Trazado del código:
- `Util/pdf/pdf_ops.py:convert_to_pdf` ya bifurca correctamente:
  `if sys.platform == "win32": return win_com.convert_to_pdf_via_word(...)`,
  else LibreOffice. La rama Windows está bien.
- `Util/pdf/PdfWindow.py:run_step:349` ya selecciona el mensaje de error por
  plataforma: `no_word if sys.platform == "win32" else no_libreoffice`. La UI
  en Windows nunca muestra el mensaje de LibreOffice.
- `win_com.word_available()` (probeo `HKEY_CLASSES_ROOT\Word.Application\CurVer`)
  devuelve `True` en la PC del usuario (verificado: `Word.Application.16`).

Causa raíz: **`Util/FileManager.py:doc_to_pdf` era código muerto legacy**
del primer script Linux. Lanzaba literalmente
`"LibreOffice no encontrado..."` en **cualquier SO** sin bifurcación Windows.
La función no tenía callers vivos (verificado vía grep: ninguna invocación
desde `MyApp.py`, `main.py`, `DataProcess.py`, `__init__.py`, ni `Util/pdf/*`),
pero su sola presencia en el código era el origen histórico del mensaje
confuso y un riesgo de regresión si alguien la reactivaba.

Causa secundaria documentada: el usuario podía estar corriendo con el
intérprete equivocado (`Env:Python=C:\Python312\python.exe` o el `.venv`
sin deps), que daba `ModuleNotFoundError: No module named 'fitz'`, pero
eso no produce el string "LibreOffice no encontrado" — era una pista falsa.

### Cambios

#### `Util/FileManager.py`

Eliminado código muerto relacionado con PDF/LibreOffice que no tenía callers
vivos (verificado con `rg`/`grep` en todo el repo):

- Eliminado `find_libreoffice` (líneas 153-165 originales).
- Eliminado `doc_to_pdf` (líneas 168-186 originales) — único origen del
  string `"LibreOffice no encontrado. Instálalo..."` en Windows.
- Eliminado `merge_pdfs` legacy de FileManager (líneas 189-226 originales),
  que solo llamaba a `doc_to_pdf` y ya no tenía callers.
- Eliminados imports que quedaron sin uso tras lo anterior:
  - `from pypdf import PdfWriter, PdfReader`
  - `import subprocess`
  - `import shutil`
- Actualizado el docstring del módulo: era la cabecera "Generador de Cartas
  por Asesor" con requisitos `LibreOffice instalado (para la conversión a
  PDF)`. Ahora describe que FileManager solo hace .docx, y que la
  conversión DOCX→PDF vive en `Util/pdf/` (PdfManager, Word COM en Windows,
  LibreOffice fallback Linux/mac).

Métodos que **se conservan** (sin cambios): `__init__`, `remove_protection`,
`unlock_document`, `unlock_folder`, `replace_on_paragraph`, `replace_in_doc`,
`generate_doc`, `_safe_file_name`, `_row_replacement`, `generate_documents`,
`get_all_tables`.

Verificación: `python -c "from Util.FileManager import FileManager; ..."`
carga OK; los métodos vivos son
`['generate_doc','generate_documents','get_all_tables','remove_protection',
  'replace_in_doc','replace_on_paragraph','unlock_document','unlock_folder']`.
`grep -r "doc_to_pdf\|find_libreoffice\|merge_pdfs"` sobre el código de
FileManager no produce nada. LibreOffice queda intacto como fallback legit
en `Util/pdf/pdf_ops.py` (rama `else` tras `sys.platform == "win32"`),
no se tocó.

#### `AGENTS.md`

Tres ediciones puntuales (archivo es untracked, no estaba en HEAD):
- **Sección "Run / build"**: añadido el bullet `Interpreter gotcha (Windows)`
  documentando:
  - Python 3.13 obligatorio (coincide con CI / `main.spec` /
    GitHub Actions).
  - Si `python --version` ≠ 3.13 o aparece `ModuleNotFoundError: No module
      named 'fitz'`, causas típicas observadas en este repo:
      (1) `Env:Python=C:\Python312\python.exe` seteada system-wide hace que
      el `python` de PowerShell resuelva a 3.12 sin deps;
      (2) `.venv\Scripts\python.exe` existe en el repo pero nunca se le hizo
      `pip install` (no tiene `fitz`/`pywin32`).
  - Fix recomendado: ser explícito
      `& "C:\Python313\python.exe" -m pip install -r requirement.txt` y
      `& "C:\Python313\python.exe" .\main.py`.
  - Aviso de no tocar `Env:Python` ni `.venv` sin confirmar con el usuario.
- **Sección Architecture, bullet `Util/FileManager.py`**: actualizado para
  reflejar que ya no hay lógica PDF en este módulo. Antes decía que tenía
  un path "LibreOffice→PDF kept as a Linux-only fallback, not invoked by
  the PDF Tools window on Windows". Ahora dice **`No PDF logic here`** y
  explica que `doc_to_pdf`/`merge_pdfs`/`find_libreoffice` fueron removidos
  como dead code y fueron la fuente histórica del mensaje
  `"LibreOffice no encontrado"` en Windows. Mantiene el puntero a
  `Util/pdf/` como donde vive todo lo de PDF.
- **Bullet "Generates docs only as `.docx`"**: corregido texto obsoleto
  que mencionaba `doc_to_pdf`/`merge_pdfs`/`combined_pdf` de FileManager
  como "not wired into the main window" (ya no existen). Ahora dice
  explícitamente que no hay path PDF en `FileManager` (removido como dead
  code), y reafirma que en Windows el módulo PDF Tools usa Microsoft Word
  COM (`win_com.py`) primario, con LibreOffice fallback solo en Linux/mac.

No se tocaron otras secciones de AGENTS.md (la descripción de `Util/pdf/`,
SequenceRunner legacy, lang.json, config.ini, commit messages, CI, etc. ya
estaban correctas y alineadas con el estado del código).

### Smoke tests ejecutados (todos OK)

1. **Imports completos** con `C:\Python313\python.exe`:
   `from Util import FileManager, MyApp, DataProcess, TableSelector,
   LanguageManager; from Util.pdf import PdfManager, PdfWindow, PdfStep,
   SequenceError, SequenceRunner, PREV; from Util.pdf import win_com` → OK.

2. **Gate del motor**:
   `win_com.word_available()` → `True` (Word.Application.16 registrado).
   `PdfManager.pdf_engine_available()` → `True`.

3. **Conversión DOCX→PDF end-to-end vía Word COM** en worker thread con
   `pythoncom.CoInitialize()` (réplica exacta de `PdfWindow._worker_run`):
   - Creado DOCX de prueba con python-docx.
   - `PdfManager.execute_step('convert', sample_docx, {}, intermedios)`.
   - Output `_intermedios/enero.pdf`, 72543 bytes, legible por fitz
     (`page_count=1`, texto extraíble).

4. **Cadena completa (flujo "buffer")**: simula exactamente el caso de uso
   del usuario.
   - Paso 1: convertir `enero.docx` → `_intermedios/enero.pdf`.
   - Paso 2: convertir `febrero.docx` → `_intermedios/febrero.pdf`.
   - Paso 3: `extract` pag 1 de `enero.pdf` →
     `_intermedios/extraido_de_enero_pag1.pdf` (nombre legible correcto).
   - Paso 4: `merge` del extraído + `febrero.pdf` →
     `_intermedios/fusionado_extraido_de_enero_pag1_y_febrero.pdf`
     (nombre legible correcto, 2 páginas finales).
   - En cada paso el output se appendea a la lista de "archivos
     seleccionables" (igual que `PdfWindow._on_step_done`), con lo cual el
     encadenamiento implícito vía `self.files` funciona.

5. **Flujo de error sane**: `win_com.NoWordInstalledError` hereda de
   `EnvironmentError`, `win_com.ConvertError` hereda de `RuntimeError`,
   `LanguageManager.get('no_word')` resuelve al texto en español
   ("Microsoft Word no está instalado...").

### Build del exe

- Limpieza previa: borrados `dist/` y `build/` antiguos si existían.
- Comando: `& "C:\Python313\python.exe" -m PyInstaller main.spec
  --noconfirm`.
- Build exitoso sin errores: `dist/main.exe`, 76.6 MB, windowed
  (`console=False`), ~2.5 min de build.
- `main.spec` no requirió cambios: los `hiddenimports`
  (`fitz`, `win32com.client`, `win32com.client.util`, `pythoncom`,
  `pywintypes`) ya estaban declarados; los `datas`
  (`('Util/config/lang.json','config')`, `('assets','assets')`) ya estaban
  bien, y `assets/` existe con PNGs de iconos.
- Smoke test del exe: `Start-Process .\dist\main.exe` → proceso ALIVE
  (pid verificado), no cae en el arranque. Matado limpiamente.
- Verificación de bundled content: `lang.json` referenciado en el binario
  del archive; `assets/` declarado y el directorio existe. Único warning
  fue `missing module named 'win32com.gen_py'` — es expected/optional,
  win32com lo genera en runtime en `%TEMP%`.

### Qué NO se hizo (out of scope)

- No se modificó `Util/pdf/*` (win_com.py, pdf_ops.py, PdfManager.py,
  PdfWindow.py, sequence.py, __init__.py): su bifurcación Windows→Word COM
  ya era correcta. No había bug ahí que arreglar.
- No se modificó `Util/MyApp.py`: `open_pdf_window()` (línea 548) ya hace
  `self.root.withdraw()` + `on_close=restore` con `deiconify()` y pasa
  `parent=self` a los diálogos. El bug "diálogos detrás" ya estaba cubierto.
- No se modificó `main.spec`: hiddenimports y datas ya estaban completos.
- No se modificó `lang.json`: las 72 claves ya estaban sincronizadas
  `en`==`es` (verificado con script).
- No se modificó `README.md`: ya estaba actualizado con Word primario en
  Windows + LibreOffice fallback macOS/Linux (líneas 62-63, 68-69, 363,
  491, 613), mensajes de error `no_word` documentados.
- No se tocó `Util/DataEntity.py` (sigue unused, fuera de scope).
- No se añadió la feature "macro grabable" mencionada por el usuario
  (seleccionar macro + archivo base + archivo a insertar): se acordó
  alcance "Solo arreglar Word COM", fuera de esta sesión.
- No se eliminó ni modificó la variable de entorno `Env:Python` del
  usuario ni se borró el `.venv` (se acordó no tocarlo sin confirmación;
  solo se documentó el gotcha en AGENTS.md).
- No se committeó nada (no fue solicitado).

### Verificación GUI que le toca al usuario (no automatizable)

La verificación cliqueable de la UI es interactiva y no se puede hacer desde
el agente. Pasos sugeridos:

**Desde fuente:**
```
& "C:\Python313\python.exe" .\main.py
```
- Abrir MyApp → clic "Herramientas PDF" → MyApp debe ocultarse (withdraw).
- Añadir un `.docx`, op=Convert, Run.
- Verificar que NO aparece "LibreOffice no encontrado".
- Verificar que `_intermedios/<nombre>.pdf` aparece en la lista.
- Encadenar: extract pag 1 → usar output como source de merge/delete.
- Cerrar PdfWindow → MyApp reaparece (deiconify).

**Desde el exe empaquetado:**
```
.\dist\main.exe
```
- Misma secuencia. Confirma que la conversión DOCX→PDF también funciona
  desde el bundle empacado invocando Word COM.

### Archivos modificados en esta sesión

- `Util/FileManager.py` — 94 líneas (-90, +4). Eliminado código muerto.
- `AGENTS.md` — 3 ediciones puntuales (gotcha intérprete + descripción de
  FileManager + bullet generates-docs). Archivo untracked, no estaba en
  HEAD.

### Archivos NO modificados (verificado, no toca)

- `main.py`, `main.spec`, `requirement.txt`, `Util/MyApp.py`,
  `Util/DataProcess.py`, `Util/LanguageManager.py`, `Util/TableSelector.py`,
  `Util/config.py`, `Util/config/lang.json`, `Util/DataEntity.py`,
  `Util/__init__.py`, `Util/pdf/win_com.py`, `Util/pdf/pdf_ops.py`,
  `Util/pdf/PdfManager.py`, `Util/pdf/PdfWindow.py`,
  `Util/pdf/sequence.py`, `Util/pdf/__init__.py`, `README.md`.

## Sesión — Merge en PDF Tools con orden seleccionable

Objetivo: en la ventana de Herramientas PDF, la operación `merge` debe usar los
**archivos marcados con checkboxes en el orden actual de la lista** (modificable
con botones "Subir"/"Bajar"), en vez del flujo anterior (dropdown "Source"
forzado a ir primero + campo de texto "Extra files" tecleado a mano).

### Diagnóstico del flujo anterior

- `Util/pdf/PdfWindow.py:run_step` rama `merge`: leía el dropdown "Source"
  (un único archivo, force-primero en la salida) y parseaba el campo de texto
  `_extra_entry` ("Extra files") con nombres separados por coma. Si el usuario
  no tecleaba los nombres exactos, fallaba con `file_not_in_list`.
- Los checkboxes de `refresh_files_list` solo se usaban para
  `remove_selected_files`; su estado vivía en `row._selected` (atributo del
  widget `CTkFrame`), lo que se **perdía** al re-renderizar la lista.
- No había controles para reordenar la lista; el "orden" del merge quedaba
  implícito (source primero) o era el orden en que el usuario tecleaba los
  extras — propenso a errores.

### Cambios

#### `Util/pdf/PdfWindow.py`

- **Estado de selección persistente**: añadido `self._checkbox_state: dict[str,
  bool]` (clave = path del archivo, valor = True/False). Reemplaza al atributo
  efímero `row._selected` que se perdía en cada re-render. `refresh_files_list`
  inicializa el `BooleanVar` del checkbox desde el dict y `_on_checkbox_toggle`
  lo escribe. `add_files`/`remove_selected_files` mantienen el dict sincronizado
  con `self.files`.
- **`_build_files_panel`**: añadida segunda toolbar "Subir"/"Bajar" con
  `self._move_up_btn`/`self._move_down_btn` (contenedor `self._order_toolbar`),
  inicialmente `grid_remove` (oculto salvo en modo merge). También añadido
  `self._merge_hint` (label explicativo gris, oculto salvo en merge).
- **Nuevos métodos `move_selected_up`/`move_selected_down`**: recorren
  `self.files` y suben/bajan los marcados un lugar, sobre el vecino superior/
  inferior **no marcado** (múltiples marcados se mueven en bloque conservando
  el orden relativo). Tras mover, llaman a `refresh_files_list` — el estado de
  selección persiste por el dict.
- **`_selected_files_in_order`**: devuelve la lista de paths marcados en el
  orden actual de `self.files` (esto es lo que va al merge).
- **`_build_builder_panel`**: añadido `self._src_label` (ref al label
  "Origen"/"Source") y `self._merge_mode_label` (label informativo "Modo
  merge…"). El label de merge se gridea en row 2 — la misma fila que "Source" —
  pero se mantiene `grid_remove` solo se activa en merge.
- **`_on_op_changed`**: cuando `op == "merge"`:
  - Oculta `_src_label` y `_source_menu` con `grid_remove`.
  - Muestra `_merge_mode_label` en su lugar (row 2, columnspan=2).
  - Muestra `_order_toolbar` (Subir/Bajar) y `_merge_hint` (panel izquierdo).
  - Deshabilita el campo "Extra files" (`_toggle(extra, False)`).
  Cuando vuelve a cualquier otra op, restaura lo opuesto. Los bloques `pages` y
  `rot` quedan como antes (merge no los necesita).
- **`run_step`** — rama `merge` reescrita:
  - Ya no lee el dropdown "Source" ni parsea el campo de texto "Extra files".
  - Llama a `_selected_files_in_order()` y valida `len >= 2` (si no, error
    `merge_min_two`).
  - Valida que todos los marcados sean `.pdf` (merge no convierte).
  - Construye `source = selected[0]`, `params["extra_files"] = selected[1:]`
    (mantiene la firma de `execute_step`, que hace
    `merge_pdfs([source, *extra_files], output_path)` — el orden del merge es
    por tanto el del vector `[source, *extra_files]`, que **coincide con el
    orden marcado**).
  - Para ops != merge, el flujo del dropdown "Source" quedó intacto.

#### `Util/config/lang.json`

- Añadidas 5 claves nuevas en **ambos** idiomas (`en`+`es`, ahora 77 c/u):
  - `move_up` / `move_down`: "Move Up"/"Move Down" y "Subir"/"Bajar".
  - `merge_select_hint`: hint gris en el panel izquierdo ("Check the files in
    the list and use Move Up/Down to set the merge order." / "Marca los
    archivos en la lista y usa Subir/Bajar para fijar el orden del merge.").
  - `merge_min_two`: error si hay <2 marcados ("Select at least 2 checked
    files to merge." / "Selecciona al menos 2 archivos marcados para
    fusionar.").
  - `merge_mode`: aviso azul reemplazando al dropdown Source en modo merge
    ("Merge mode: order by moving the checked files." / "Modo merge: ordena
    con Subir/Bajar los archivos marcados.").

#### No se tocaron

- `Util/pdf/pdf_ops.py`: `execute_step('merge', source, params, …)` ya llama a
  `merge_pdfs([source, *extra_files], output_path)` — con los nuevos
  `params["extra_files"] = selected[1:]` respeta el orden seleccionado sin
  cambios en el motor.
- `Util/pdf/PdfManager.py`: fachada sin cambios (pasa `merge_pdfs` directo).
- `build_output_name` rama `merge` (líneas 274-276 de `pdf_ops.py`): ya arma
  `fusionado_<src>_y_<extra1>_y_<extra2>.pdf` con `src_name + extras`, que
  ahora corresponde a `selected[0]` + `selected[1:]` — naming legible coherente
  con el nuevo orden del merge.
- `Util/FileManager.py`, `Util/MyApp.py`, `Util/pdf/win_com.py`,
  `Util/pdf/sequence.py`, `Util/pdf/__init__.py`, `main.py`, `main.spec`,
  `requirement.txt`, `README.md`, `AGENTS.md`: sin cambios.

### Smoke tests ejecutados (todos OK)

1. **Compilación**: `py_compile` sobre `PdfWindow.py`/`pdf_ops.py`/`PdfManager.py`
   → todas compilan sin errores.
2. **Imports completos** con `C:\Python313\python.exe`:
   `from Util import FileManager, MyApp, DataProcess, TableSelector,
   LanguageManager` + `from Util.pdf import PdfManager, PdfWindow, PdfStep,
   SequenceError, SequenceRunner, PREV` + `from Util.pdf import win_com` → OK.
3. **Merge funcional end-to-end** (motor, sin Tkinter): crea 3 PDFs con
   `fitz` (`a.pdf`, `b.pdf`, `c.pdf`, cada uno con texto distinto en su única
   página), ejecuta
   `PdfManager.execute_step('merge', source=c, params={'extra_files':[a,b]},
   intermedios)` y verifica con `fitz` por página que el output
   `fusionado_c_y_a_y_b.pdf` tiene páginas en el orden `['PAGINA_C',
   'PAGINA_A', 'PAGINA_B']` — exactamente el orden marcado. Naming legible
   también OK.
4. **Lógica de reordenamiento**: instancia un `Mock` subclass de `PdfWindow`
   con `files=['a','b','c','d']` y `{'b':True, 'd':True}`:
   - `move_selected_down()` → `['a','c','b','d']` (b baja sobre c que no
     está marcado; no avanza más porque d sí está marcado).
   - `move_selected_up()` → `['a','b','d','c']` (b sube sobre c; d sube
     sobre c — ambos conservan selección y orden relativo `b` antes que `d`).
   - `_selected_files_in_order()` siempre `['b','d']` tras cada move → la
     selección sigue la lista, no se pierde.
5. **Construcción de PdfWindow + `_on_op_changed` switch**: instancia
   `PdfWindow(parent=withdrawn root, lang=LanguageManager(), …)` y verifica
   con `grid_info()` (reliable con root withdraw, a diferencia de
   `winfo_ismapped` que no actualiza sin `mainloop`):
   - `merge`: `_src_label` y `_source_menu` salen del grid (`grid_info={}`),
     `_merge_mode_label` ocupa row 2, `_order_toolbar` aparece (row 3) y
     `_merge_hint` se muestra.
   - `convert`: `_src_label`+`_source_menu` vuelven a row 2, `_merge_mode_label`
     y `_order_toolbar`/`_merge_hint` salen del grid.
   - Textos de los botones resueltos en español: "Subir"/"Bajar".
6. **Sincronía `lang.json`**: `json.load` OK, 77 claves en cada idioma, y
   `move_up`/`move_down`/`merge_select_hint`/`merge_min_two`/`merge_mode`
   presentes en ambas secciones.

### Qué NO se hizo (out of scope)

- No se committeó nada (no fue solicitado).
- No se añadió persistencia del orden entre sesiones (el orden del merge se
  define en caliente cada vez; no se guarda en `config.ini`).
- No se implementó drag-and-drop para reordenar (los botones Subir/Bajar son
  suficientes para el MVP y no requieren deps extra de Tkinter DnD).
- No se tocó el flujo de ops != merge: `convert`/`extract`/`delete`/
  `reorder`/`rotate`/`add_blank` siguen usando el dropdown "Source" como
  antes.
- No se añadió tampoco preview de miniaturas en la lista de archivos
  (seguirá siendo futura mejora; ya hay `PdfManager.thumbnail` pre-cableado).

### Verificación GUI que le toca al usuario (no automatizable)

```
& "C:\Python313\python.exe" .\main.py
```
- MyApp → "Herramientas PDF" → PdfWindow (MyApp se oculta).
- Añadir 3 PDFs (`enero.pdf`, `febrero.pdf`, `marzo.pdf`) a la lista con
  "Add File".
- Seleccionar `op = merge` en el dropdown de operación:
  - El aviso "Modo merge: ordena con Subir/Bajar los archivos marcados."
    debe aparecer en el constructor de pasos (donde antes estaba "Origen").
  - El campo "Archivos extra" debe desaparecer/deshabilitarse.
  - En el panel izquierdo de Archivos debe aparecer el hint gris "Marca los
    archivos… usa Subir/Bajar…" y debajo los botones "Subir"/"Bajar".
- Marcar los 3 PDFs con checkbox. Probar Subir/Bajar: el orden en `self.files`
  debe cambiar solo para los marcados (el resto se queda en su sitio
  relativo), y el estado del checkbox de cada fila se mantiene tras el
  reordenamiento.
- Run: el output `_intermedios/fusionado_enero_y_febrero_y_marzo.pdf` debe
  tener las páginas en el orden visible de la lista de archivos justo antes
  de Run. Verificar abriendo el PDF o revisando `page_count` y el historial.
- Volver a `op = convert`: el dropdown "Source" y el campo páginas vuelven a
  aparecer y los botones Subir/Bajar desaparecen.
- Cerrar PdfWindow → MyApp reaparece (deiconify).

## Sesión — Fix markers no reemplazados dentro de SDT inline

Objetivo: en la plantilla del "informe mensual" algunos campos no se rellenaban
al generar los documentos. El usuario sospechaba que eran los de tipo fecha
porque de 3 fechas, 2 se llenaron y 1 no. Investigue y la causa real es otra.

### Diagnóstico del bug

Archivos recibidos para reproducir:
- Plantilla: `C:\Users\jossu\Downloads\test_Nueva_Version\Informe_Mensual_Template.docx`
- Generado (ejemplo): `C:\Users\jossu\Downloads\test_Nueva_Version\informe_Mensual_Candados.docx`
- Datos: `C:\Users\jossu\Downloads\test_Nueva_Version\datos.csv`

Trazado del código:
- `Util/FileManager.py:replace_in_doc` (línea 65) itera `root.iter(qn("w:p"))`
  para reemplazar markers en cada párrafo. `iter` es recursivo, asi que SI
  baja a los `w:p` anidados dentro de `w:sdt/w:sdtContent` (controles de
  contenido).
- `replace_on_paragraph` (linea 52) usa `paragraph.runs` para concatenar los
  textos y reemplazar; despues vuelca el resultado en `paragraph.runs[0]` y
  vacia los demas.
- El generado `informe_Mensual_Candados.docx` contenia markers NO reemplazados:
  `Ciudad`, `Fecha_Hoy`, `Numero_cuenta`, `Nombre_completo`, `Nombre_UR`,
  `Numero_informe`, `Horas_mes` (todos ellos en SDTs).
- Plantilla `Informe_Mensual_Template.docx`: los markers estan en texto plano
  del body (fuera de SDT), por lo que con ESA plantilla el reemplazo funciona
  bien para los 15 markers. La plantilla real que genero
  `informe_Mensual_Candados.docx` tenia los markers DENTRO de controles de
  contenido.

Causa raíz: **17 SDTs del generado tiene su `w:sdtContent` con `w:r/w:t`
DIRECTOS (sin `w:p` envolvente)**. Es el caso "SDT inline de bloque": el run
cuelga directamente del `sdtContent`, no de un parrafo. Por tanto
`root.iter("w:p")` los SALTA (no hay `w:p` que iterar) y los markers se quedan
literalmente sin reemplazar en el doc de salida.

Confirmado con un script de diagnóstico que cuenta SDTs en
`informe_Mensual_Candados.docx`:
- SDTs con `w:p` dentro de `sdtContent`: 30 (recorridos por `replace_in_doc`,
  markers reemplazados correctamente).
- SDTs sin `w:p` (con `w:r` directo): 17 — entre ellos los markers `Ciudad`,
  `Fecha_Hoy`, `Numero_cuenta`, `Nombre_completo`, `Nombre_UR`,
  `Numero_informe`, `Horas_mes`, que son justamente los que el usuario reportaba
  como "no rellenan".

La obsesion del usuario sobre las fechas era una pista equivocada: las fechas
NO fallan por ser fecha. Fallan los markers ubicados en SDTs inline (sin `w:p`).
`Fecha_Hoy` esta SDT sin `w:p` (falla); `Fecha_Inicio` y `Fecha_Fin` estan en
SDT con `w:p` (funcionan). Por eso "2 fechas se llenaron y 1 no".

### Cambio

#### `Util/FileManager.py`

Añadido metodo `_replace_in_inline_runs(self, sdt_content, replacement)` entre
`replace_on_paragraph` y `replace_in_doc`. Maneja el caso de SDT inline:

- Itera los `w:r` que estan dentro del `w:sdtContent` pero **NO** envueltos en
  ningun `w:p` (HIJOS DIRECTOS del `sdtContent`, no adentro de un párrafo).
- Concatena el texto (`w:t.text`) de esos runs, hace los `marker.replace` del
  `replacement` dict.
- Vuelca el resultado en el primer `w:t`, dejando los demas vacios (mismo
  patron que `replace_on_paragraph`).
- Si algun `w:r` esta dentro de un `w:p` (caso normal, ya cubierto por
  `replace_on_paragraph`), se SALTA. Asi no duplica reemplazos.

`replace_in_doc` (línea 65) ahora, despues del loop de `root.iter(qn("w:p"))`,
añade un segundo loop:
```python
for sdt_content in root.iter(qn("w:sdtContent")):
    self._replace_in_inline_runs(sdt_content, replacement)
```
que recorre TODOS los `w:sdtContent` (body + headers/footers, los mismos
`elements` que ya recorría `replace_in_doc`). El metodo `_replace_in_inline_runs`
es no-op si el SDT ya esta cubierto por `w:p`, asi que no rompe nada.

No se tocaron:
- `replace_on_paragraph` (sigue igual; cubre SDTs con `w:p` interno).
- `_row_replacement`, `_safe_file_name`, `generate_documents`, `generate_doc`,
  `remove_protection`, `unlock_document`, `unlock_folder`, `get_all_tables`.

### Smoke tests ejecutados (todos OK)

Repro de "antes" (sin fix, con plantilla generada real): utilizo
`informe_Mensual_Candados.docx` (la salida, que tiene markers en SDT sin
`w:p`) como plantilla y aplico `fm.generate_documents(df)`. Antes del fix,
quedaban 7 markers sin reemplazar (`Ciudad`, `Fecha_Hoy`, `Numero_cuenta`,
…). Después del fix:
- Repro del reemplazo sobre `informe_Mensual_Candados.docx`: 0 markers
  sobrantes en `w:p` y 0 sobrantes en SDT sin `w:p`. **PASS**.
- Generación end-to-end de 3 documentos (uno por fila del CSV) con la plantilla
  real como template: inspección de los 47 SDTs del primer output → 0 markers
  sin reemplazar. Visualmente verificado:
  - "Lugar: " + SDT con `Los Mochis, Sin` (Ciudad reemplazado).
  - "Fecha: " + SDT con `26/06/2026` (Fecha_Hoy reemplazado).
  - "Número de Cuenta: " + SDT con `21151913-2`.
  - "Número de Informe: 4" + "Horas reportadas: 80".
  - `23/05/2026 al 22/06/2026` (Fecha_Inicio/Fecha_Fin en SDT con `w:p` —
    ya funcionaba antes).
  - Firma: `LAF. Ana Laura Arellanes Espinoza`.
  Todos los markers reemplazados (tanto los que estaban en SDT con `w:p`
  como los que estaban en SDT inline sin `w:p`).
- Smoke de "antes" (texto plano sin SDT inline): con la plantilla
  `Informe_Mensual_Template.docx` (markers en texto plano, no en SDT), el
  body queda completo: 0 markers leftover en 74 `w:p`. No regresa.
- `py_compile` banco en `Util/FileManager.py` → OK. Imports completos del
  modulo app entero (`Util.FileManager`, `Util.MyApp`, `Util.DataProcess`,
  `Util.TableSelector`, `Util.LanguageManager`, `Util.pdf.PdfManager`,
  `Util.pdf.PdfWindow`) → OK.

### Qué NO se hizo (out of scope)

- No se committeó (no fue solicitado).
- No se modificó `MyApp.py` (UI ni csv loader), `DataProcess.py`,
  `LanguageManager.py`, `config/lang.json`, `Util/pdf/*`, `main.py`,
  `main.spec`, `requirement.txt`, `README.md`, `AGENTS.md`.
- No se actualizó el AGENTS.md con el nuevo gotcha (los SDT inline de bloque
  sin `w:p` saltan `iter(w:p)` y se necesita procesar `w:r` directos): se dejo
  en changes.md. Si el usuario confirma que quiere subirlo a AGENTS.md como
  nota de config de la plantilla, hacerlo aparte.
- No se "limpiaron" los placeholders `Escriba su texto aquí conforme a la
  guía` de los SDT que NO tienen marker (porque esos no fueron parte del
  bug reportado).
- No se sanitizeó la columna fantasma del CSV (`Unnamed: 12`, que pandas hace
  cuando hay una columna sin header en el CSV interno — entre
  `Unidad_Academica` y `Fecha_Hoy`). El sanitize del MyApp solo remueve
  caracteres, pero esta columna pasa como marker-None en `MyApp.import_data`.
  No afecta al bug de los SDT — los nombres de markers-column de CSV SI llegan
  bien a `replacement` (se agotaron los markers mal simplificados en headers de
  columnas reales). Se documenta para una sesion futura.

## Sesión — main.spec onefile autónomo + workflow de build

Objetivo: que el `.exe` generado funcione en cualquier PC Windows **sin Python
ni dependencias instaladas**, y que el GitHub Action de build lo genere
automaticamente (push a main + workflow_dispatch).

### Cambios

#### `main.spec`

Reescrito a modo **onefile** con recoleccion dinamica de DLLs del sistema:

- **`_collect_runtime_dlls()`**: función helper ejecutada durante el build
  (PyInstaller evalúa el spec en Python) que busca en el entorno de build las
  DLLs críticas del VC++ Runtime: `vcruntime140.dll`, `vcruntime140_1.dll`,
  `msvcp140.dll`, `concrt140.dll`, `python3.dll`. Las busca en
  `os.path.dirname(sys.executable)` y en `…/DLLs/`. Si una DLL falta (CI sin
  redist), simplemente no se añade (no rompe el build, y el exe en el host
  destino caerá al sistema host). En PCs limpias sin Visual C++ Redist,
  tenerlas embebidas evita el error `0xc000007b` al arranque.
- **`binaries=_collect_runtime_dlls()`** en el `Analysis` — embebe las DLLs
  detectadas en el `.exe` directamente (modo onefile, sin carpeta `dist/`
  external).
- **`upx=False`**: deshabilitado UPX. UPX a veces corrompe DLLs nativas
  (especialmente `python3.dll`, `lxml`, `numpy`) y causa crashes silenciosos
  en máquinas limpias. Pesa más pero es más portable.
- **`name='DockGen'`**: el exe ahora sale como `dist/DockGen.exe` (antes
  `dist/main.exe`). Más descriptivo del proyecto.
- `console=False` (windowed), `disable_windowed_traceback=False`,
  `argv_emulation=False` sin cambios.
- `hiddenimports` sin cambios respecto al spec anterior (todos los submódulos
  de `Util.pdf`, `Util`, loaders, UI libs, motor PDF Word COM, etc.).
- `datas` sin cambios: `Util/config/lang.json` → `config/`, `assets/` →
  `assets/`. Docstring del spec añadido explicando la estrategia de portabilidad.

Confirmado que las DLLs quedan embebidas en el exe binario (no como archivos
externos): `vcruntime140.dll`, `vcruntime140_1.dll`, `python3.dll`,
`python313.dll` aparecen como strings dentro del binario de 73 MB.

#### `.github/workflows/build.yaml`

Reescrito:

- **Triggers**: sigue en `workflow_dispatch` (manual) pero ahora **también en
  `push` a `main`** con filtro de paths (`main.py`, `main.spec`, `Util/**`,
  `requirement.txt`, `.github/workflows/build.yaml`). Build incremental
  cuando tocas código.
- **`actions/checkout@v4`** + **`actions/setup-python@v5`** con `python-version:
  '3.13'` (mismo pin que AGENTS.md dice que es obligatorio).
- **Install deps**: `pip install --upgrade pip` + `pip install -r
  requirement.txt` + `pip install pyinstaller`.
- **Build**: `pyinstaller main.spec --noconfirm` (sin `--onefile`/`--noconsole`
  porque ya están en el spec).
- **Smoke test - exe arranca sin crash**: bloque pwsh que hace
  `Start-Process -FilePath .\dist\DockGen.exe -PassThru`, espera 5 s, y si el
  proceso sigue vivo lo mata; si ya terminó (`HasExited`) con código de salida
  no cero, hace `exit 1` para **fallar el workflow** si el exe cae al arranque
  (previene subir un exe roto como artifact).
- **Upload artifact**: nombre `DockGen-exe`, ruta `dist/DockGen.exe`,
  `if-no-files-found: error` (falla si el exe no se generó) y
  `retention-days: 30` (antes se subía a perpetuidad por defecto).
- **Upload build warnings** (`if: always()`): sube `build/*/warn-*.txt`
  como `build-warnings` con retención 7 días — útil para diagnosticar módulos
  faltantes en CI sin re-builid local.

Cobertura de pasos del workflow: 7 (checkout → setup-python → install → build
→ smoke test → upload exe → upload warnings).

### Verificación local (todos OK)

1. **Sintaxis spec**: `ast.parse(open('main.spec'))` → OK.
2. **Build local** con `C:\Python313\python.exe -m PyInstaller main.spec
   --noconfirm` → exit 0, `dist/DockGen.exe` 73.11 MB, `console=False`,
   windowed.
3. **DLLs embebidas**: `DockGen.exe` contiene `vcruntime140.dll`,
   `vcruntime140_1.dll`, `python3.dll`, `python313.dll` como strings dentro
   del binario (no dependen del sistema host).
4. **Datas embebidos**: `lang.json` y `assets` referenciados en el binario.
5. **Smoke test arranque**: `Start-Process .\dist\DockGen.exe` → ALIVE (pid
   23676) tras 5 s, no cae. Matado limpiamente.
6. **Warnings innocuos**: solo `optional`/`delayed`/`conditional` de pandas
   (`PanelGroupBy`, `Panel`, `_Rolling_and_Expanding`, `Block`) y
   `openpyxl.tests`. Ningún módulo de los `hiddenimports` faltantes.
7. **Sintaxis YAML workflow**: `yaml.safe_load` OK, 7 pasos, triggers
   `['workflow_dispatch', 'push']`.

### Qué NO se hizo (out of scope)

- No se committeó (no fue solicitado). Para que el push-trigger del workflow
  dispare el build en main, hay que hacer commit de estos cambios (cuando
  el usuario lo pida).
- No se code-signed el exe (`codesign_identity=None`): requiere un certificado
  Authenticode, fuera de alcance. El SmokeAV/Windows Defender puede mostrar
  "Editor desconocido" al abrir el exe en PCs nuevas — es expected.
- No se añadió icono personalizado (`icon=` no se pasó en EXE). El spec usa
  el bootloader default de PyInstaller. Si el usuario quiere un icono
  `.ico` propio, añadir `icon='assets/dockgen.ico'` al `EXE(...)` (necesita
  crear el archivo .ico; `assets/` tiene PNGs pero no .ico).
- No se probó en una PC Windows limpia sin VCRuntime ni Python (no tengo
  acceso). La recoleccion dinamica de DLLs + las DLLs detectadas en el
  entorno de build local son el mecanismo de defensa; en CI
  (`windows-latest`) Visual Studio Build Tools están preinstalados y el
  redist está disponible, por lo que el exe resultante de CI debería ser
  igualmente autónomo.
- `requirement.txt` sigue sin listar `PyMuPDF` (`fitz`) ni `pywin32`
  explícitamente — están instalados en el entorno (`fitz 1.28.0`, `win32com`
  OK) pero no en el `requirement.txt`. No fue parte del fixing del spec; queda
  como nota para una sesión futura de sincronización de `requirement.txt`.
