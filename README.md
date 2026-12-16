# Manual de Usuario — DockGen

> Genera documentos Word de forma masiva a partir de una o varias plantillas y una tabla de datos, y combina/edita PDFs con la ventana de **Herramientas PDF**.

---

## Índice

1. [¿Qué es DockGen?](#1-qu%C3%A9-es-dockgen)
2. [Requisitos previos](#2-requisitos-previos)
3. [Instalación y primer arranque](#3-instalaci%C3%B3n-y-primer-arranque)
4. [Conceptos que debes conocer](#4-conceptos-que-debes-conocer)
5. [Preparación de la plantilla de Word](#5-preparaci%C3%B3n-de-la-plantilla-de-word)
6. [Conociendo la interfaz](#6-conociendo-la-interfaz)
7. [Flujo de trabajo paso a paso](#7-flujo-de-trabajo-paso-a-paso)
8. [Tipos de archivo de datos admitidos](#8-tipos-de-archivo-de-datos-admitidos)
9. [Herramientas PDF](#9-herramientas-pdf)
10. [Catálogo de errores y soluciones](#10-cat%C3%A1logo-de-errores-y-soluciones)
11. [Cómo funciona por dentro](#11-c%C3%B3mo-funciona-por-dentro)
12. [Preguntas frecuentes (FAQ)](#12-preguntas-frecuentes-faq)
13. [Glosario rápido](#13-glosario-r%C3%A1pido)
14. [Soporte y versión](#14-soporte-y-versi%C3%B3n)

---

## 1. ¿Qué es DockGen?

DockGen es una aplicación de escritorio que te permite **crear muchos documentos Word de una sola vez**, de forma automática. Para ello solo necesitas dos cosas:

- 📄 Una **plantilla** (un archivo `.docx` o `.odt` con huecos marcados para rellenar).
- 📊 Una **tabla de datos** (puede venir de Excel, CSV, otro Word o introducirse a mano).

La aplicación toma cada fila de la tabla y genera un documento Word nuevo, rellenando automáticamente los huecos de la plantilla con los valores de esa fila.

Además, DockGen incluye una **ventana de Herramientas PDF** que permite convertir Word a PDF y encadenar operaciones (fusionar, extraer, borrar, reordenar, rotar páginas, añadir páginas en blanco) en una secuencia, similar a iLovePDF pero con todas las acciones seguidas en un mismo flujo.

### ¿Para quién está pensado este manual?

Para **cualquier persona**, incluso si nunca ha usado programas similares. Las instrucciones siguientes están escritas paso a paso y evitando tecnicismos.

### ¿Qué casos de uso tiene?

- Cartas personalizadas para un listado de clientes.
- Certificados para una lista de alumnos.
- Contratos o constancias con datos individuales.
- Cualquier documento repetitivo donde solo cambian algunos datos (nombre, fecha, importe, etc.).

---

## 2. Requisitos previos

### Sistema operativo

- ✅ Windows 10 / 11
- ✅ macOS 11 o superior
- ✅ Linux (Ubuntu, Debian, Fedora, etc.)

### Si vas a convertir el resultado a PDF

La **ventana de Herramientas PDF** permite convertir Word (`.docx`/`.doc`) a PDF y combinar/editar los PDFs resultantes.

- **En Windows** utiliza **Microsoft Word** (vía automatización COM). Por tanto necesitas **Office (Word) instalado** en el equipo — la situación habitual en máquinas de oficina. No requiere LibreOffice.
- **En macOS / Linux** DockGen recurre a **LibreOffice** como alternativa. Sin él, en estos sistemas no se podrá convertir Word a PDF (pero sí seguirás pudiendo generar documentos `.docx` desde la pantalla principal).

| Sistema | Requisito | Enlace / Comando |
|---|---|---|
| Windows | Microsoft Word (Office) | https://www.microsoft.com/es/microsoft-365/word |
| macOS | LibreOffice (alternativa) | `brew install --cask libreoffice` |
| Linux | LibreOffice (alternativa) | `sudo apt install libreoffice` |

> :information_source: **Sin nada de lo anterior** la pantalla principal sigue funcionando: podrás importar datos y generar `.docx` a partir de la plantilla. Solo fallará la conversión/operaciones con PDFs.

### Permisos

- Permiso de lectura sobre la carpeta donde está la plantilla.
- Permiso de escritura sobre la carpeta de destino (donde se guardarán los documentos generados).
- No necesita conexión a Internet.

### Archivos con los que trabaja

DockGen **solo lee y escribe**, no envía tus datos a ningún servidor externo.

---

## 3. Instalación y primer arranque

### Si tienes el archivo ejecutable (`.exe` recomendado para el usuario normal)

1. Localiza el archivo `bins/DockGen.exe` (o `DockGen.exe` si te lo compartieron por separado).
2. Haz **doble clic** sobre él.
3. Si Windows muestra la pantalla de "SmartScreen — Windows protegió su PC":
   - Pulsa en **"Más información"**.
   - Pulsa en **"Ejecutar de todas formas"**.
4. Aparecerá la ventana principal de DockGen. ¡Listo!

> :information_source: **No requiere instalación, Python ni paquetes adicionales**. `DockGen.exe` contiene el runtime, la interfaz, los motores PDF y todos los recursos de la aplicación. Puedes copiar este único archivo a una memoria USB y usarlo en otro equipo Windows compatible.

El primer arranque puede tardar algunos segundos mientras Windows prepara el ejecutable. La conversión de archivos Word a PDF sí requiere Microsoft Word instalado; las demás herramientas PDF y la generación de documentos funcionan con lo incluido en DockGen.

### Si tu equipo es Mac o Linux

1. Descarga la versión correspondiente (por ejemplo `DockGen` sin extensión, o `.AppImage`).
2. En Mac, si el sistema lo bloquea, ve a **Preferencias del sistema → Privacidad y seguridad** y pulsa "Abrir de todas formas".
3. Haz doble clic para iniciar.

### Solución de problemas al arrancar

| Síntoma | Causa probable | Solución |
|---|---|---|
| Doble clic y no pasa nada | Sistema bloqueó el ejecutable | Ver instrucciones de SmartScreen arriba. |
| Mensaje "Falta una DLL" / "VCRUNTIME140" | Ejecutable incompleto o descarga dañada | Descarga nuevamente `DockGen.exe`; el runtime de Visual C++ ya está incorporado. |
| La ventana se abre y se cierra de inmediato | Sistema sin librerías gráficas muy antiguo | Actualiza el sistema o solicita la versión con instalador. |
| Ventana en blanco o con textos muy pequeños | Resolución de pantalla muy alta | Cambia la escala de pantalla desde *Configuración → Pantalla*. |

---

## 4. Conceptos que debes conocer

Antes de empezar conviene entender cuatro ideas básicas:

### :page_facing_up: Plantilla
Es un archivo Word (`.docx`) "tipo" con el formato y el texto fijo que quieres mantener. Contiene huecos que serán sustituidos por los datos de cada registro.

### :label: Marcador
Es **un texto cualquiera** que tú colocas en la plantilla para indicar qué parte se va a sustituir. Por convención se usan identificadores descriptivos como `Nombre_completo`, `Fecha_emision`, `Importe_total`, etc., pero **puede ser cualquier texto único**.

El programa busca ese texto en el documento y lo cambia por el valor correspondiente de la tabla de datos.

### :bar_chart: Datos
Es una tabla con filas y columnas. Cada **fila** es un documento nuevo a generar. Cada **columna** corresponde a un marcador de la plantilla.

Ejemplo de tabla:

| Nombre_completo | Fecha_emision | Importe_total |
|---|---|---|
| Ana García López | 12-03-2026 | 150,00 € |
| Pedro Suárez Vidal | 12-03-2026 | 220,00 € |

El resultado serán **dos documentos** Word, uno por fila, con los huecos rellenados.

### :open_file_folder: Carpeta de salida
Es la carpeta donde se guardarán los documentos generados.

---

## 5. Preparación de la plantilla de Word

### Paso 1 — Diseña el documento

Crea un `.docx` con el texto y formato que quieras mantener (logo, márgenes, encabezado, pie de página, etc.).

### Paso 2 — Inserta los marcadores

Escribe los marcadores **exactamente como aparecerán** en los nombres de columna de tu futura tabla de datos.

> :bulb: **Consejo:** usa un prefijo para identificarlos más fácilmente, por ejemplo `Nombre_completo:`, `Fecha_emision:`, `Importe_total:`. El texto a la izquierda de los dos puntos es el marcador; el texto posterior es solo contexto visual en el documento.
>
> Ejemplo dentro del Word:
> ```
> Estimado/a Nombre_completo:
>
> Por la presente se certifica que la cantidad de Importe_total euros
> ha sido abonada en la fecha Fecha_emision.
> ```

Una vez generados los documentos, esos marcadores serán sustituidos por el valor de la columna correspondiente, de modo que el Word finalizará como:

```
Estimado/a Ana García López:

Por la presente se certifica que la cantidad de 150,00 € euros
ha sido abonada en la fecha 12-03-2026.
```

### Paso 3 — Guarda la plantilla

Guarda la **plantilla** como `.docx` o `.odt`. Las plantillas ODT se convierten temporalmente a DOCX mediante LibreOffice antes del reemplazo; el archivo original no se modifica y los resultados se guardan como `.docx`. El formato antiguo `.doc` también se prepara mediante Microsoft Word en Windows o LibreOffice en Linux/macOS. Para usar `.odt` o `.doc` en Linux/macOS, LibreOffice debe estar instalado y su comando `libreoffice` o `soffice` debe estar disponible.

### :warning: Cosas que debes evitar

- **Marcadores duplicados dentro de la misma plantilla.** Cada marcador debe aparecer solo en los puntos donde realmente quieras sustitución. Si la misma palabra aparece en otro lugar por casualidad, será reemplazada también. Elige nombres únicos.
- **Marcadores partidos entre varios "runs"** de Word. Si copias y pegas texto desde otro programa y Word lo divide en varios fragmentos internos, el reemplazo puede fallar. Para evitarlo:
  - Escribe los marcadores directamente en el Word, sin pegar.
  - O bien, después de pegarlos, reescríbelos a mano dentro del mismo párrafo.
- **Marcadores con espacios al principio o al final.** El programa procesa los nombres, pero procura que coincidan exactamente con el nombre de la columna.
- **Caracteres extraños en los nombres de columna.** Evita usar `:`, `?`, `/`, `\`, `*`. Si la columna se llama así, DockGen la limpia automáticamente (`Nombre:` pasa a `Nombre`), pero pueden perderse datos.

---

## 6. Conociendo la interfaz

Al abrir DockGen verás una pantalla dividida en **tres zonas principales**:

```
+------------------------------------------------------------------------+
| CABECERA: [ Desbloquear documento ] [ Generar documentos ] [ Herramientas PDF ] |
+----------------+-------------------------------------------------------+
| PANEL IZQUIERDO| PANEL DERECHO                                        |
|                |                                                      |
| [Plantilla(s)] | Registros                                            |
|  [Seleccionar] | [Limpiar Todo] [Generar Seleccionados] [Filas Vacías]|
|  [Carpeta sal.]| +---------------------------------------------------+ |
|                | | ☑ | TABLA DE DATOS (editable)                    | |
| [Marcadores]   | |                                                  | |
|  [añadir...]   | |                                                  | |
|  [reglas / ×]  | |                                                  | |
|                | |                                                  | |
| [Datos]        | |                                                  | |
|  [Importar]    | +---------------------------------------------------+ |
|  [Añadir man.] |                                                      |
|  [Extraer]     |                                                      |
+----------------+-------------------------------------------------------+
```

### :triangular_ruler: Cabecera

| Elemento | Función |
|---|---|
| **Desbloquear documento** | Quita contraseñas / marcas "Solo lectura / Edición limitada" de un `.docx`. |
| **Generar documentos** | Inicia en segundo plano la creación de todos los `.docx` finales y muestra su progreso. |
| **Herramientas PDF** | Abre la ventana de PDF Tools (ver sección [9. Herramientas PDF](#9-herramientas-pdf)). |

### :open_file_folder: Sección *Plantilla*

- **Seleccionar plantilla(s)** → abre un diálogo donde eliges uno o varios `.docx`, `.odt` o `.doc` con los marcadores. Todas las plantillas seleccionadas usan los mismos registros.
- **Seleccionar carpeta de destino** → eliges dónde se guardarán los documentos generados.

Al elegir una sola plantilla aparece su nombre. Si eliges varias, DockGen muestra cuántas quedaron seleccionadas.

### :label: Sección *Marcadores*

- Escribe un marcador en el campo de texto y pulsa **Enter** para añadirlo.
- Cada marcador aparece como un botón con su nombre y el número de reglas configuradas.
- **Haz clic en el nombre** para abrir sus reglas de salida; usa el botón **×** para eliminar el marcador.
- El botón con icono circular (esquina superior derecha) elimina **todos** los marcadores de una vez.

#### Reglas de salida por marcador

Una regla permite sustituir el valor original de una columna por otro texto antes de escribirlo en Word. Por ejemplo, para el marcador `Genero` puedes configurar:

| Valor de entrada | Texto de salida |
|---|---|
| `hombre` | `observador` |
| `masculino` | `observador` |
| `mujer` | `observadora` |
| `otro` | `observadxr` |

La comparación no distingue mayúsculas/minúsculas e ignora espacios al principio y al final. Así, ` MUJER ` también produce `observadora`. Si un valor no tiene una regla, se escribe sin cambios. Para asignar varios sinónimos a la misma salida, agrega una fila por cada valor de entrada.

### :bar_chart: Sección *Datos*

| Botón | Qué hace |
|---|---|
| **Importar Datos** | Abre un archivo (CSV, XLSX, DOCX con tablas) y carga sus filas. |
| **Agregar Datos Manualmente** | Abre una pequeña ventana para escribir un registro a mano, campo por campo. Guardar permanece deshabilitado hasta que exista al menos un valor. |
| **Eliminar Columnas Vacías** | Quita aquellas columnas que estén vacías en todos los registros. |
| **Casilla "Extraer de Marcadores"** | Si está marcada, importa únicamente las columnas de la tabla cuyos encabezados coincidan con los marcadores actuales. La comparación tolera mayúsculas/minúsculas, espacios frente a `_` y `:`. |

### :card_index_dividers: Panel *Registros*

Muestra la **tabla con todos los registros cargados**.

- Puedes **editar las celdas**: haz doble clic y escribe.
- La primera columna contiene una **casilla por registro**. Marca las filas que quieras procesar y pulsa **Generar Seleccionados** para crear documentos únicamente de esas filas.
- Los cambios se aplican automáticamente.
- Si introduces un valor que no encaja con el tipo de la columna (por ejemplo, letras en una columna numérica), se mostrará un aviso y se revertirá el cambio.
- **Limpiar Todo** → elimina registros y marcadores.
- **Eliminar Filas Vacías** → borra las filas que estén completamente vacías.

---

## 7. Flujo de trabajo paso a paso

Trabaja siempre en este orden; saltarse pasos produce errores.

### :one: Preparar la plantilla (uno sola vez)

1. Abre Word y diseña tu documento.
2. Inserta los marcadores que necesites.
3. Guarda como `.docx`.

### :two: Preparar la tabla de datos

Puedes usar:
- **Excel** (recomendado por su sencillez).
- **CSV** (un único bloque de texto con columnas separadas por comas o punto y coma).
- **Otro Word** con una tabla.
- O bien escribir los datos manualmente más tarde.

Asegúrate de que **el nombre de cada columna coincide con el marcador** de la plantilla.

### :three: Arrancar DockGen

Doble clic sobre el ejecutable. La ventana principal aparece vacía.

### :four: Seleccionar la plantilla

1. Pulsa **Seleccionar plantilla(s)**.
2. Elige uno o varios `.docx`, `.odt` o `.doc` en el mismo diálogo.
3. El nombre del archivo, o la cantidad de plantillas seleccionadas, aparece bajo el botón.

### :five: Seleccionar la carpeta de salida

1. Pulsa **Seleccionar carpeta de destino**.
2. Elige (o crea) una carpeta donde se guardarán los resultados.
3. Aparece el nombre de la carpeta como solo lectura.

### :six: Cargar los datos

Tienes dos opciones:

- **Opción A — Importar:**
  1. Pulsa **Importar Datos**.
  2. Elige el archivo (`.xlsx`, `.csv`, `.json`, `.docx` o `.doc`, entre otros).
  3. Si el libro de Excel tiene varias hojas, DockGen te pide elegir una.
  4. DockGen detecta automáticamente las regiones tabulares. Si encuentra varias tablas en la hoja, documento Word o JSON, muestra su rango, tamaño y encabezados para que elijas una.
  5. Las filas aparecen en el panel derecho.

- **Opción B — Manual:**
  1. Pulsa **Agregar Datos Manualmente**.
  2. Rellena la ventana que aparece.
  3. Introduce al menos un valor; entonces se habilita **Guardar** para añadir la fila.
  4. Repite para cada registro.

> :bulb: Tras la primera carga, los **marcadores** se generan automáticamente a partir de los nombres de columna. Si quieres reordenarlos o renombrarlos, añade/elimina los chips manualmente.

Si un marcador necesita producir textos distintos según su valor, haz clic en él y agrega sus reglas de entrada y salida. Las mismas reglas se aplicarán a todas las plantillas seleccionadas.

### :seven: Revisar la tabla

- Comprueba que todas las celdas tengan el valor esperado.
- Corrige los errores tipográficos directamente en la celda (doble clic).
- Si te has equivocado de archivo, pulsa **Limpiar Todo** y vuelve al paso anterior.

### :eight: Generar los documentos

1. Pulsa **Generar documentos** en la cabecera para procesar todas las filas. Para generar sólo algunas, marca sus casillas y pulsa **Generar Seleccionados** sobre la tabla.
2. La generación continúa en segundo plano y aparece una barra con la plantilla actual y el avance total. La ventana permanece disponible y Windows no debería marcarla como *No responde*.
3. DockGen procesa una plantilla completa antes de comenzar la siguiente; no intenta generar todas simultáneamente.
4. Al terminar aparece un mensaje con la cantidad de documentos y plantillas procesadas.
5. Con una sola plantilla, los documentos se guardan directamente en la carpeta de destino, como antes.
6. Con varias plantillas, DockGen crea una carpeta por plantilla: `<nombre_de_plantilla>_output`. Cada carpeta contiene un `Document_<nombre>.docx` por cada fila procesada.
7. El nombre del archivo se forma tomando el valor de la primera columna (por defecto), sustituyendo espacios por guiones bajos y barras por guiones.

> :information_source: En lotes grandes, el guardado de miles de archivos Word puede tardar varios minutos según el tamaño de la plantilla, el disco y el antivirus. La barra confirma que el proceso sigue activo y permite continuar moviendo o consultando la ventana mientras termina.

#### Cómo leer la barra de progreso

Durante la generación se muestra un texto similar a:

```text
Plantilla 2/3: Constancia.docx · Documentos 1450/3000
```

- **Plantilla 2/3** indica cuál plantilla se está procesando. DockGen termina todos sus registros antes de pasar a la siguiente.
- **Documentos 1450/3000** es el avance global: suma todos los registros de todas las plantillas.
- La barra llega al 100% cuando todos los archivos se han guardado correctamente.
- Los botones **Generar documentos** y **Generar seleccionados** permanecen deshabilitados mientras existe una generación activa, evitando iniciar el mismo lote dos veces.
- Los datos, marcadores, reglas, plantillas y carpeta de destino se copian al iniciar. Los cambios que hagas en pantalla después de pulsar *Generar* no modifican el lote que ya está en ejecución.

> :warning: No cierres DockGen mientras la barra está activa. Si cierras la aplicación, la generación se interrumpe y los documentos ya guardados permanecen en la carpeta de salida, pero el lote queda incompleto.

### :nine: (Opcional) Desbloquear documentos protegidos

Si tu plantilla tenía contraseña o restricciones de edición:
- Pulsa **Desbloquear documento** antes de generar.
- DockGen elimina las marcas de protección y guarda una copia en la carpeta de destino.

---

## 8. Tipos de archivo de datos admitidos

DockGen detecta el tipo de archivo por su **extensión** y aplica una lógica distinta en cada caso.

| Extensión | Programa que lo abre | Cómo se interpreta | Limitaciones |
|---|---|---|---|
| `.csv`, `.tsv` | Excel / Bloc de notas | Cada línea es una fila; la primera suele ser el encabezado. Detecta coma, punto y coma, tabulador o barra vertical, además de UTF-8, UTF-16 y la codificación común de Windows. | Un archivo con filas rotas o un dialecto no estándar muestra un error de parseo en lugar de descartar datos silenciosamente. |
| `.xlsx`, `.xlsm`, `.xltx`, `.xltm` | Excel | Primero permite elegir la hoja y después detecta tablas separadas vertical u horizontalmente. Reconoce también las tablas formales de Excel y omite títulos sueltos antes del encabezado. | No abre el formato binario antiguo `.xls`. Las macros no se ejecutan. Las fórmulas usan el valor calculado guardado por Excel/LibreOffice. |
| `.docx`, `.doc` (tablas) | Word / LibreOffice | Lee tablas del cuerpo, encabezados, pies y tablas anidadas. Si hay varias, permite elegirlas por vista previa. Para `.doc`, crea temporalmente un `.docx` mediante Word (Windows) o LibreOffice. | La conversión de `.doc` requiere Microsoft Word o LibreOffice. Celdas combinadas gravemente dañadas pueden producir una advertencia parcial; las demás tablas siguen disponibles. |
| `.json`, `.jsonl`, `.ndjson` | — | Reconoce listas de objetos, columnas representadas como listas, matrices, orientación `columns`/`data`, objetos indexados y colecciones anidadas. Si existen varias colecciones tabulares, permite elegir una. | Los objetos o listas anidados dentro de una celda se conservan como un valor compuesto y se convierten a texto al generar documentos. |
| `.sav` | SPSS | Archivos de SPSS. | Necesita SPSS instalado; soporte limitado. |

> :warning: **Cualquier otra extensión** (XLS antiguo, TXT, ODS, RTF, PDF, etc.) muestra un error de formato no compatible. Convierte previamente a CSV o XLSX.

### Convención de limpieza automática de nombres de columna

Para evitar problemas al generar nombres de archivo, DockGen aplica esta limpieza al cargar datos:

- Quita **espacios** al inicio y al final.
- Sustituye los **espacios internos** por guiones bajos (`_`).
- Elimina los **dos puntos** (`:`).

Ejemplo: la columna `Nombre: completo` se convierte en `Nombre_completo`. Asegúrate de que ese mismo identificador aparece en la plantilla, o ajústalo después añadiendo manualmente el marcador correspondiente.

---

## 9. Herramientas PDF

La ventana **Herramientas PDF** (botón con el mismo nombre en la cabecera) es un espacio aparte donde puedes **convertir Word o imágenes a PDF** y encadenar operaciones sobre PDFs, igual que harías en una web tipo iLovePDF, pero ejecutando todo en tu ordenador y en un único flujo.

> :information_source: **Requisito para Word→PDF:** en **Windows** necesita **Microsoft Word** instalado (vía automatización COM). En **macOS / Linux** recurre a **LibreOffice** (ver [Requisitos previos](#2-requisitos-previos)). Sin uno u otro, la conversión de Word no funciona, pero imagen→PDF y las operaciones sobre PDFs existentes sí.

### :bulb: ¿Para qué sirve?

- Convertir uno o varios `.docx`/`.doc` a `.pdf`.
- Convertir imágenes `.png`, `.jpg`, `.jpeg`, `.bmp`, `.gif`, `.tif`, `.tiff` o `.webp` a `.pdf`.
- Fusionar varios PDFs en uno.
- Extraer, borrar, reordenar o rotar páginas concretas.
- Añadir páginas en blanco.
- **Encadenar varias operaciones.** A diferencia de iLovePDF (donde haces una acción, descargas, subes de nuevo, etc.), aquí cada paso que añades **se ejecuta en el acto** y su PDF resultante se **añade automáticamente** a la lista de archivos seleccionables, de modo que puedes usarlo como origen del siguiente paso. Por ejemplo: convertir dos Word a PDF, tomar la primera página del primero, quitar la primera del segundo y fusionar los resultados — todo sin abandonar la ventana.

### :framed_picture: Partes de la ventana

```
+----------------------------------------------------------+
| Herramientas PDF                  [Seleccionar carpeta]   |
|                                   [Guardar PDF final]     |
+-------------------+--------------------------------------+
| ARCHIVOS          | HISTORIAL                            |
| [+ Añadir Archivo]| [Limpiar Historial]                 |
|  ▢ enero.docx     | 1. extraido_de_enero_pag1.pdf        |
|  ▢ enero.pdf      | 2. borrado_de_febrero_pag1.pdf       |
|  ▢ febrero.docx   | 3. fusionado_enero_y_febrero.pdf      |
|  ▢ febrero.pdf    |                                      |
|  ▢ enero_sin_p1   | (etiqueta y ruta de cada paso         |
| CONSTRUCTOR DE    |   ejecutado, en orden cronológico)    |
| PASOS             |                                      |
| Operación: [▼]    |                                      |
| Origen:    [▼]    |                                      |
| Páginas: [1,3]    |                                      |
| [Añadir y         |                                      |
|  Ejecutar Paso]   |                                      |
+-------------------+--------------------------------------+
```

- **Archivos** (izquierda, arriba): lista los archivos cargados **y los PDFs intermedios que vas generando**. Cada vez que ejecutas un paso, su resultado aparece aquí con un nombre legible. Marca las casillas y pulsa *Quitar Seleccionados* para eliminarlos de la lista.
- **Constructor de pasos** (izquierda, abajo): eliges operación, origen y parámetros, y al pulsar **Añadir y Ejecutar Paso** se ejecuta inmediatamente. El resultado entra en la lista de Archivos.
- **Historial** (derecha): registro textual (no editable) de los pasos ejecutados con su etiqueta y ruta de salida, para trazabilidad. *Limpiar Historial* solo borra el registro, no los archivos en disco.

### Operaciones disponibles

| Operación | Qué hace | Parámetros |
|---|---|---|
| **Convert** | Convierte un Word (`.docx`/`.doc`) o una imagen compatible a PDF. Word usa Microsoft Word en Windows y LibreOffice en Linux/mac; las imágenes se convierten localmente con PyMuPDF. | Origen = archivo de la lista. |
| **Imágenes a PDF** | Crea un solo PDF a partir de una o varias imágenes compatibles (`.png`, `.jpg`, `.jpeg`, `.jfif`, `.bmp`, `.gif`, `.tif`, `.tiff`, `.webp`), sin recortarlas ni deformarlas. Cada imagen ocupa una página. | Marca las imágenes y usa *Subir/Bajar* para definir el orden de las páginas. |
| **Merge** | Fusiona dos o más PDFs en el orden visible de la lista. | Marca los PDFs y usa *Subir/Bajar* antes de ejecutar. |
| **Extract** | Crea un PDF nuevo solo con las páginas indicadas. | Páginas = lista 1-based separada por comas (p. ej. `1, 3, 5`). |
| **Delete** | Igual que Extract pero conserva todas las páginas **excepto** las indicadas. | Páginas. |
| **Reorder** | Reordena las páginas según una secuencia 1-based que debe incluir todas las páginas una sola vez. | Orden = p. ej. `4, 1, 2, 3`. |
| **Rotate** | Rota las páginas indicadas 90, 180 o 270 grados. | Páginas + Rotación. |
| **AddBlank** | Añade una página en blanco al final. | Sin parámetros en la interfaz actual. |

### Naming legible de los intermedios

Cada paso produce un PDF cuyo nombre describe la operación. Ejemplos:

| Origen | Operación + parámetros | Nombre generado |
|---|---|---|
| `enero.docx` | Convert | `enero.pdf` |
| `portada.png` + `contraportada.jpg` | Imágenes a PDF | `imagenes_portada_y_1_mas.pdf` |
| `enero.pdf` | Extract pag=1 | `extraido_de_enero_pag1.pdf` |
| `febrero.pdf` | Delete pag=1 | `borrado_de_febrero_pag1.pdf` |
| `enero.pdf` + `febrero.pdf` | Merge | `fusionado_enero_y_febrero.pdf` |
| `enero.pdf` | Rotate pag=1, 90° | `rotado_90deg_enero_pag1.pdf` |

Si el nombre ya existe, se añade `_2`, `_3`, etc. para no sobrescribir.

### Ejemplo: reporte mensual combinando dos Word

Objetivo: producir un único PDF que tenga la primera página del Word de enero seguida del Word de febrero sin su primera página.

1. Pulsa **Seleccionar carpeta** y elige la carpeta de salida.
2. Pulsa **Añadir Archivo** y selecciona `enero.docx` y `febrero.docx` (puedes seleccionar varios a la vez). Aparecen ambos en la lista.
3. **Paso 1 — convertir enero**:
   - Operación: `Convert` · Origen: `enero.docx` · Pulsas **Añadir y Ejecutar Paso**.
   - Aparece `enero.pdf` en la lista de Archivos.
4. **Paso 2 — extraer la página 1 de enero**:
   - Operación: `Extract` · Origen: `enero.pdf` (ya aparece en la lista) · Páginas: `1` · Pulsas **Añadir y Ejecutar Paso**.
   - Se genera `extraido_de_enero_pag1.pdf` y se añade a la lista.
5. **Paso 3 — convertir febrero**:
   - Operación: `Convert` · Origen: `febrero.docx` · **Añadir y Ejecutar Paso**.
   - Aparece `febrero.pdf`.
6. **Paso 4 — borrar la página 1 de febrero**:
   - Operación: `Delete` · Origen: `febrero.pdf` · Páginas: `1` · **Añadir y Ejecutar Paso**.
   - Se genera `borrado_de_febrero_pag1.pdf` y se añade a la lista.
7. **Paso 5 — fusionar**:
   - Operación: `Merge`.
   - Marca `extraido_de_enero_pag1.pdf` y `borrado_de_febrero_pag1.pdf`.
   - Usa **Subir/Bajar** para dejar la página extraída de enero antes que el cuerpo de febrero y pulsa **Añadir y Ejecutar Paso**.
   - Se genera `fusionado_extraido_de_enero_pag1_y_borrado_de_febrero_pag1.pdf` y se añade a la lista.
8. **Guardar el resultado final**:
   - Pulsa **Guardar PDF final**, escribe el basename del último PDF (p. ej. `fusionado_extraido_de_enero_pag1_y_borrado_de_febrero_pag1.pdf`).
   - DockGen lo copia de `<salida>/_intermedios/` a `<salida>/`, donde queda visible como PDF final. Los intermedios permanecen en `_intermedios/` por si los necesitas.

### Convención de páginas

- Las páginas se indican **en base 1** en la interfaz (la primera es `1`, no `0`).
- Internamente la app convierte a base 0. En la API/SequenceRunner también se aceptan negativos (`-1` = última página).

### Macros reutilizables

El botón **Macros** abre una biblioteca de automatizaciones que puedes ejecutar con archivos nuevos, grabar desde el historial, importar y exportar.

DockGen incluye la macro **Informe mensual**, que solicita dos entradas:

1. **Portada:** una imagen compatible o un PDF.
2. **Informe:** un documento Word o PDF.

La macro prepara ambas entradas como PDF, elimina la primera página del informe y fusiona la portada nueva antes del resto del documento. El resultado se guarda con el nombre indicado en la carpeta de salida.

Para crear una macro propia:

1. Ejecuta manualmente las operaciones necesarias en **Herramientas PDF**.
2. Abre **Macros**.
3. Pulsa **Grabar historial actual** y asigna un nombre.
4. La receta guardada convierte los archivos originales en parámetros, por lo que podrás ejecutarla posteriormente con otros documentos.

Las macros se exportan como archivos `.dockgen-macro.json`. Estos archivos no incluyen los documentos originales, sólo la definición de entradas, pasos y relaciones entre resultados. Puedes enviarlos a otro equipo e importarlos desde la misma ventana.

### Limitaciones actuales

- La **vista previa de miniaturas** de cada archivo está en preparación; por ahora la lista y el historial muestran solo texto.
- Esta ventana **no** depende de que hayas cargado una plantilla ni datos en la pantalla principal; ambas partes de la app son independientes. Mientras la ventana de Herramientas PDF está abierta, la pantalla principal de DockGen se **oculta** y reaparece al cerrarla (para evitar que los diálogos de archivos se monten detrás).
- El historial manual no se guarda entre sesiones. Las macros grabadas y los PDFs generados sí permanecen guardados.

---

## 10. Catálogo de errores y soluciones

A continuación, todos los mensajes que DockGen puede mostrar, con su causa y la forma de resolverlos.

### Mensajes en pantalla

| Mensaje (castellano de la app) | Cuándo aparece | Solución |
|---|---|---|
| *"No se ha seleccionado una plantilla. Por favor, seleccione una plantilla antes de importar datos."* | Pulsas *Importar Datos* sin haber elegido plantilla. | Primero pulsa *Seleccionar plantilla(s)*. |
| *"No hay marcadores disponibles. Por favor, agregue marcadores antes de añadir registros."* | Pulsas *Agregar Datos Manualmente* o *Importar Datos* con la opción *Extraer de Marcadores* sin tener ningún marcador creado. | Añade al menos un marcador en el campo *Marcadores* antes de continuar. |
| *"El marcador no puede estar vacío"* | Pulsas Enter con el campo de marcador vacío. | Escribe un nombre antes de pulsar Enter. |
| *"El marcador 'XXX' ya existe."* | Intentas añadir un marcador que ya está en la lista. | Usa otro nombre distinto. |
| *"Seleccionar hoja"* | El libro de Excel contiene varias hojas. | Elige la hoja que contiene los registros; después podrás elegir una tabla si se detectan varias. |
| *"No se detectó ninguna tabla utilizable…"* | La hoja, Word o JSON está vacío o no tiene una estructura tabular reconocible. | Revisa que exista una fila de encabezados y al menos una fila de datos; separa tablas distintas con una fila o columna vacía. |
| *"No se pudo analizar…"* | El archivo está dañado, protegido, tiene JSON/CSV inválido o usa un formato incompatible con su extensión. | Abre y vuelve a guardar el archivo en su programa original; el detalle técnico de la ventana indica el punto del fallo. |
| *"No se pudo preparar el documento Word antiguo…"* | Intentas importar `.doc` y no hay un conversor disponible o éste falló. | En Windows instala/abre Microsoft Word; en cualquier sistema puedes instalar LibreOffice. Cierra el documento si otro programa lo tiene bloqueado. |
| *"El archivo X fue omitido porque sus columnas no coinciden con los marcadores actuales."* | Importas un segundo archivo cuyas columnas no coinciden con las del primero. | Haz que los nombres de columna coincidan con los marcadores, o limpia todo y vuelve a empezar con un único archivo. |
| *"Tipo de valor inválido. Se esperaba {dtype}."* | Al editar una celda, introduces un valor no convertible al tipo original de la columna (p. ej., letras en un campo numérico). | Escribe un valor válido o edita la columna desde el archivo original. |
| *"No hay registros cargados."* | Pulsas *Eliminar selección* sin haber cargado datos. | Carga datos primero. |
| *"No se ha seleccionado ningún registro."* | Pulsas *Eliminar selección* sin haber seleccionado filas en la tabla. | Haz clic en la fila a borrar. |
| *"Confirmar eliminación — ¿Está seguro de que desea eliminar N registro(s) seleccionado(s)?"* | Al borrar varios registros a la vez. | Pulsa *Sí* para confirmar o *No* para cancelar. |
| *"Documento Desbloqueado"* / *"Error al desbloquear"* | Al usar la función *Desbloquear Documento*. | Si aparece error, comprueba que el archivo no esté abierto en otro programa. |
| *"Se generaron N documento(s) con P plantilla(s)."* | Generación correcta. | Verifica la carpeta de salida o, si usaste varias plantillas, cada subcarpeta `<plantilla>_output`. |
| *"No se ha seleccionado carpeta de destino."* | En *Herramientas PDF* pulsas *Ejecutar* sin carpeta de salida. | Selecciona primero la carpeta. |
| *"Lista de páginas inválida..."* | En *Extract*/*Delete*/*Rotate* escribiste algo que no son números 1-based separados por comas. | Escribe p. ej. `1, 3, 5`. |
| *"Microsoft Word no está instalado..."* | En *Herramientas PDF* pulsas un paso que convierte Word→PDF sin tener Word en Windows. | Instala Microsoft Office (Word), o en Linux/mac instala LibreOffice. |
| *"La conversión falló..."* | Word/LibreOffice no pudo convertir el archivo (abierto en otro programa, Protected View, dañado). | Cierra el archivo si está abierto; desbloquéalo (clic derecho > Propiedades > Desbloquear); si está dañado, prueba con otro. |
| *"No se pudo completar la macro..."* | Alguna entrada falta, tiene un formato incompatible o un paso no pudo ejecutarse. | Revisa las entradas solicitadas y el detalle del error. |

### Errores no traducidos (mensajes técnicos en inglés o cierre de la app)

| Mensaje técnico | Significado | Solución |
|---|---|---|
| `output_folder is required to generate documents` | No has elegido carpeta de salida y has pulsado *Generar documentos*. | Selecciona primero la *Carpeta de destino*. |
| `data must be a pandas DataFrame` | Error interno; suele indicar archivo de datos vacío o ilegible. | Comprueba que el archivo no esté dañado; prueba abrirlo en Excel. |
| `LibreOffice no encontrado. Instálalo desde https://www.libreoffice.org/` | En Linux/mac intentas convertir a PDF sin LibreOffice. | Instala LibreOffice (en Windows no aplica: usa Word). |
| `Error al convertir {archivo}: ...` | Word (Windows) o LibreOffice (Linux/mac) no pudo convertir el archivo a PDF. | Verifica que el `.docx` no esté corrupto, no esté ya abierto en Word, y que tengas permisos de escritura en la carpeta destino. Si viene de internet, desbloquéalo (Propiedades > Desbloquear). |
| Ventana se cierra al abrir | Falta una dependencia del sistema. | Reinstala *Microsoft Visual C++ Redistributable* o usa otra versión de DockGen. |
| La tabla aparece vacía tras importar | El archivo no contenía registros o el encabezado quedó separado de los datos por filas/columnas vacías. | Agrupa cada tabla en una región continua, con encabezados y al menos una fila de datos. |
| El icono del programa no aparece | No es un error; tu carpeta no contiene los Assets. | Contacta con soporte; algunos archivos son necesarios para mostrar los iconos. |
| Elimina todos los marcadores al pulsar el botón circular | Estás pulsando *Limpiar Todo* por confusión. | Si solo quieres eliminar uno, pulsa el botón **×** a su derecha. |
| Al editar una celda el cambio se revierte | Estás escribiendo un valor del tipo incorrecto. | Ajusta el valor al tipo esperado. |
| Windows muestra *No responde* durante la generación | En una versión anterior, la generación se ejecutaba en el mismo hilo que la interfaz. | Usa la versión actual: la barra debe aparecer y la ventana debe poder moverse y repintarse mientras trabaja. |
| La barra avanza lentamente, pero sigue cambiando | La plantilla es grande, el disco es lento o el antivirus analiza cada `.docx` nuevo. | Espera a que termine. Cierra Word si tiene documentos de salida abiertos y usa una carpeta local con espacio suficiente. |
| La barra se detuvo y aparece un mensaje de error | Una plantilla no pudo abrirse o no fue posible guardar uno de los archivos. | Revisa el mensaje, los permisos y el espacio disponible. Los archivos terminados antes del error permanecen en la carpeta de salida. |
| Faltan archivos después de cerrar DockGen durante un lote | La generación se interrumpió antes de llegar al 100%. | Ejecuta nuevamente el lote. No cierres la aplicación hasta ver el mensaje final. |

---

## 11. Cómo funciona por dentro

Si tienes curiosidad, esta sección explica el proceso en términos sencillos (sin entrar en código).

### :mag: Paso a paso simplificado

```
 PLANTILLAS (.docx/.odt/.doc)               DATOS (tabla)
        │                                        │
        └──────────────────┬─────────────────────┘
                           ▼
             ┌─────────────────────────┐
             │ Hilo de trabajo separado│
             └────────────┬────────────┘
                          ▼
             ┌─────────────────────────┐
             │ Toma una plantilla      │
             │ y la carga una sola vez │
             └────────────┬────────────┘
                          ▼
             ┌─────────────────────────┐
             │ Por cada fila: copia,   │
             │ reemplaza y guarda DOCX │
             └────────────┬────────────┘
                          │
            ┌─────────────┴─────────────┐
            ▼                           ▼
  Actualiza la barra          Termina la plantilla
  sin congelar la UI          y continúa con la siguiente
```

### Lo que ocurre "por la trastienda"

1. **Preparación del lote.** Al pulsar *Generar*, DockGen toma una copia de los datos, marcadores, reglas, plantillas y carpeta de salida. Después inicia un hilo de trabajo separado, de modo que la interfaz puede seguir atendiendo a Windows y actualizando la barra.

2. **Lectura de datos.** La tabla que importas se interpreta con la librería *pandas*. Cada columna mantiene su tipo de dato (texto, número entero, número decimal, fecha). Esto permite que, si editas después una celda, DockGen pueda avisarte cuando el valor sea incompatible.

   La lectura está separada en importadores sin dependencias de Tkinter dentro de `Util/data_import/`. La fachada `DataProcess` conserva compatibilidad con el programa actual, mientras que `inspect_data_source`, `list_excel_sheets` y `read_table` forman una base reutilizable para una futura API.

3. **Procesamiento por plantilla.** Las plantillas se trabajan una por una, en el orden seleccionado. Si la plantilla es `.odt` o `.doc`, DockGen crea primero un DOCX temporal mediante LibreOffice (o Microsoft Word en Windows). Después carga esa estructura una sola vez y crea copias independientes en memoria para sus registros; así evita convertir o analizar desde disco la misma plantilla miles de veces.

4. **Generación en bucle.** Para cada fila de la plantilla actual:
   - Se crea **una copia independiente** de la plantilla cargada. La plantilla original nunca se modifica.
   - Se recorre cada párrafo del documento (incluyendo los de encabezados y pies de página buscando etiquetas de marcador) buscando los textos exactos de cada marcador.
   - Cada coincidencia se reemplaza por el valor de la columna que tenga el mismo nombre o por la salida configurada en sus reglas.
   - El archivo se guarda con un nombre seguro (espacios → `_`, barras → `-`). Si no hay valor para usar como nombre, se usa `row_1`, `row_2`, etc.
   - El hilo de trabajo comunica el nuevo conteo a la interfaz mediante una cola segura; la barra se actualiza sin manipular widgets desde el trabajador.

5. **Filtrado por marcadores.** Con *Extraer de Marcadores* activado, DockGen sigue leyendo la tabla seleccionada, pero conserva únicamente las columnas cuyos encabezados coincidan con los marcadores existentes. Los encabezados importados se renombran al texto exacto del marcador para mantener el contrato de reemplazo con la plantilla.

6. **Desbloqueo.** Si la plantilla tenía marcas de protección (w:documentProtection / w:writeProtection), DockGen las elimina antes de generar.

7. **Herramientas PDF.** En la ventana de PDF Tools, cada paso que añades se **ejecuta inmediatamente** y su resultado se añade automáticamente a la lista de archivos seleccionables, con un nombre legible (ej. `extraido_de_enero_pag1.pdf` para "extraer la página 1 de enero.pdf"). Los PDFs intermedios se guardan en `<carpeta salida>/_intermedios/`; solo el PDF final (botón *Guardar PDF final*) se copia a la carpeta principal. La conversión Word→PDF se realiza con **Microsoft Word** en Windows (vía COM, en segundo plano) o **LibreOffice** en Linux/mac. Las operaciones sobre PDFs existentes usan las librerías `PyMuPDF` (fitz) y `pypdf`.

8. **Motor de macros.** Una macro guarda entradas con nombre y una lista ordenada de pasos. Las salidas de un paso pueden utilizarse como origen de otro sin guardar rutas absolutas. Esto permite exportar la receta y ejecutarla con archivos distintos en otro equipo.

### Privacidad

- DockGen trabaja **en local**. Ningún dato se envía a Internet.
- Los archivos generados se crean en la carpeta de destino que tú elijas.

---

## 12. Preguntas frecuentes (FAQ)

**P: ¿Qué pasa si me equivoco de plantilla después de cargar datos?**
R: DockGen recuerda las plantillas seleccionadas, pero las puedes cambiar pulsando otra vez *Seleccionar plantilla(s)*. Los datos cargados no se pierden, aunque ten en cuenta que los nombres de columna deben coincidir con los nuevos marcadores; de lo contrario la sustitución no funcionará.

**P: ¿Puedo usar una plantilla protegida con contraseña?**
R: Sí. Primero pulsa *Desbloquear documento* para crear una copia sin protección y luego trabaja con esa copia.

**P: ¿Hay límite de filas?**
R: No hay un límite duro. El programa puede manejar tablas grandes en segundo plano, pero cuanto más compleja sea la plantilla, más tardará cada archivo. El total se calcula como `registros × plantillas`: 1,000 registros con 3 plantillas producen 3,000 documentos. Revisa la barra para confirmar el avance.

**P: ¿Puedo iniciar otra generación mientras la primera continúa?**
R: No. Los botones de generación se deshabilitan hasta terminar para evitar documentos duplicados y competencia por el disco. Al finalizar vuelven a estar disponibles.

**P: ¿Puedo editar la tabla mientras se generan los documentos?**
R: La interfaz continúa respondiendo, pero el lote usa una copia de los datos tomada al pulsar *Generar*. Los cambios posteriores sólo se aplicarán a una nueva generación.

**P: ¿Qué ocurre si una plantilla falla en un lote de varias?**
R: La generación se detiene y muestra el error. Las plantillas y documentos completados antes del fallo permanecen guardados; corrige la plantilla o los permisos y ejecuta nuevamente el lote.

**P: ¿Por qué generar miles de Word todavía tarda varios minutos?**
R: Cada resultado es un archivo `.docx` completo que debe comprimirse y escribirse en disco. DockGen evita releer la plantilla para cada fila y mantiene la interfaz activa, pero el tiempo final también depende del tamaño de la plantilla, la velocidad del almacenamiento y el análisis del antivirus.

**P: ¿Por qué mis archivos se llaman `Document_<algo>` y no con otro formato?**
R: Por defecto DockGen usa el valor de la primera columna para nombrar el archivo. Los caracteres problemáticos (espacios, barras) se reemplazan automáticamente para mantener nombres válidos en Windows, Mac y Linux.

**P: ¿Puedo abrir un archivo `.xls` (formato antiguo)?**
R: No directamente. Ábrelo en Excel y *Guardar como…* `.xlsx`.

**P: ¿Por qué al pulsar Enter sobre la tabla me salta de celda pero no edita?**
R: La tabla está pensada para edición con doble clic. Pulsa Enter dentro de una celda para confirmar el cambio una vez hayas escrito el valor.

**P: ¿Por qué no puedo escribir tildes ni acentos en la plantilla?**
R: Sí puedes. Las plantillas pueden contener tildes, eñes y cualquier carácter Unicode. Solo asegúrate de que el *archivo de plantilla* esté codificado correctamente al guardarlo desde Word.

**P: ¿Los archivos generados respetan el formato (negrita, cursiva, estilos)?**
R: Sí, los formatos se mantienen. Lo único que cambia es el texto sustituido; conserva la fuente, tamaño y estilo del marcador original.

**P: He añadido un marcador pero no aparece en los chips. ¿Qué ha pasado?**
R: Probablemente escribiste un marcador que ya existía o dejaste el campo vacío. DockGen muestra un mensaje emergente en ambos casos.

**P: ¿Cómo cambio el idioma de la interfaz?**
R: La interfaz principal está en español. Existe soporte para inglés, pero el cambio requiere editar el archivo de configuración; consulta con el administrador de tu organización si lo necesitas.

**P: ¿La aplicación modifica mis archivos originales?**
R: No. La plantilla original **nunca** se modifica. Si usas *Desbloquear Documento*, DockGen guarda una copia sin protección en la carpeta de destino.

**P: ¿Herramientas PDF necesita que haya cargado datos o plantilla?**
R: No. La ventana de Herramientas PDF es independiente: puedes abrirla aunque la pantalla principal esté vacía y trabajar con cualquier `.docx`/`.doc`/`.pdf` del disco.

**P: ¿Por qué falla la conversión a PDF?**
R: Casi siempre porque falta el motor de conversión. En **Windows** necesitas Microsoft Word instalado; en **Linux/mac** LibreOffice. Verifica que el `.docx` no esté ya abierto en Word / en otro programa. Si descargaste el archivo desde internet, puede estar en **Protected View** (Windows): clic derecho > Propiedades > marca "Desbloquear".

---

## 13. Glosario rápido

| Término | Significado |
|---|---|
| **Plantilla** | Archivo Word base sobre el que se generan los documentos finales. |
| **Marcador** | Texto que aparece en la plantilla y será reemplazado por un valor. |
| **Dato / Registro** | Una fila de la tabla; equivale a un documento generado. |
| **Columna** | Cada campo de la tabla (se corresponde con un marcador). |
| **Carpeta de salida** | Carpeta donde DockGen guarda los documentos generados. |
| **CSV** | Archivo de texto plano con valores separados por comas. |
| **XLSX** | Formato estándar de hoja de cálculo de Excel (a partir de 2007). |
| **DOCX** | Formato estándar de documento Word (a partir de 2007). |
| **PDF** | Formato de documento portable (solo lectura). En Windows requiere Microsoft Word para generarse; en Linux/mac, LibreOffice. |
| **Desbloquear** | Quitar marcas de protección ("Solo lectura", "Edición limitada") del documento. |
| **Token / Run** | Fragmento interno de texto dentro de un párrafo de Word. |
| **Herramientas PDF** | Ventana independiente de DockGen para convertir Word→PDF y encadenar operaciones sobre PDFs. |
| **Paso** | Una operación dentro de una secuencia de *Herramientas PDF* (convertir, extraer, borrar, etc.). |
| **`$prev`** | Referencia especial al PDF resultante del paso inmediatamente anterior en una secuencia. |
| **Secuencia** | Lista ordenada de pasos que se ejecutan uno tras otro para producir un PDF final. |

---

## 14. Soporte y versión

### Versión del manual

- **Manual:** 1.0
- **Aplicación:** DockGen (WordModifier)

### Soporte

Si encuentras un problema no cubierto en este manual:

1. Vuelve a leer la sección :point_right: **[Catálogo de errores y soluciones](#10-cat%C3%A1logo-de-errores-y-soluciones)**.
2. Comprueba que tu sistema cumple los [Requisitos previos](#2-requisitos-previos).
3. Si utilizas una versión corporativa, contacta con el administrador o soporte interno.
4. Si eres usuario particular, vuelve a descargar la última versión desde la fuente original.

### Información útil para reportar un problema

Cuando contactes con soporte, incluye:

- Sistema operativo y versión (ej. *Windows 11 23H2*).
- Pasos exactos que seguiste antes del error.
- Mensaje de error (si lo hay, copia el texto literal).
- Tipo de archivo que intentabas procesar (extensión y tamaño aproximado).

---

> :lock: **Aviso legal.** DockGen trabaja sobre tus archivos en local. Asegúrate de cumplir la normativa vigente de protección de datos personales aplicable a la información que procesas.
