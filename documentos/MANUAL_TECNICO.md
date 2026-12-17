# Manual Técnico — Generador de Etiquetas

## 1. Descripción general

**Generador de Etiquetas** es una aplicación de escritorio para Windows (Python + customtkinter) que convierte un archivo Excel de productos en un lote de etiquetas individuales en PDF (con texto seleccionable/copiable) y en Word (.docx), conforme a las Normas Oficiales Mexicanas (NOM) configuradas en el sistema.

Flujo en una frase: **subes un Excel → el sistema detecta la norma de cada fila por la columna `CODIGO FORMATO` → genera un PDF y un Word por etiqueta en la carpeta que elige el usuario.**

La app tiene dos secciones:

| Sección | Para qué sirve |
|---|---|
| **Generador** | Subir el Excel, revisar el análisis y disparar la generación de PDFs y Word |
| **Configuración** | Dar de alta nuevas normas o editar qué campos lleva cada una, sin tocar código |

La app **no guarda un historial** de lo generado: los PDF y Word solo existen en la carpeta de salida (`Etiquetas_<excel>_<fecha>`) que se crea dentro de la ubicación que elige el usuario, y al terminar se abre esa carpeta. Si los archivos se pierden, se vuelven a generar desde el Excel.

---

## 2. Stack tecnológico

| Capa | Tecnología | Rol |
|---|---|---|
| Interfaz | `customtkinter` sobre Tkinter | Ventana, widgets, temas |
| Drag & drop | `tkinterdnd2` (opcional) | Arrastrar el Excel al dropzone; si no está disponible, la app cae a solo selector de archivo |
| Lectura de Excel | `pandas` + `openpyxl` (.xlsx) / `xlrd` (.xls) | Convertir cada fila del Excel a un `dict` |
| Generación de PDF | `reportlab` | Escribe la etiqueta como texto real (Arial Bold incrustada) en un PDF del tamaño exacto de la etiqueta, para que el texto se pueda seleccionar, copiar y pegar |
| Generación de Word | `python-docx` | Crea un `.docx` del mismo tamaño y acomodo (tabla de una celda con borde) para editar la etiqueta |
| Empaquetado a `.exe` | `PyInstaller` | Ver [`build_exe.bat`](#9-empaquetado-build_exebat) |

Todas las versiones exactas están fijadas en [`requierements`](#10-dependencias-requierements) (nombre del archivo tal cual está en el repo, con la falta de ortografía incluida).

---

## 3. Estructura del repositorio

```

Generador Etiquetas/
├── app.py                  # Interfaz gráfica completa (una sola clase, una sola ventana)
├── armadoEtiqueta.py        # Lógica de negocio: Excel → validación → PDF + Word
├── plantilla_asignaciones.py # Plantilla de impresión: hoja membretada con la etiqueta (PDF + Word)
├── configuracion.py         # CRUD de normas sobre data/config_etiquetas.json
├── nom004.py                # Reglas de la NOM-004 (insumo, forro, cuidado)
├── nom050.py                # Reglas de la NOM-050 (leyenda del CONTENIDO)
├── catalogos.py             # Lectura/escritura de los catálogos editables de las normas
├── reglas_normas.py         # Qué reglas y catálogos tiene cada norma (para la pantalla Configuración)
├── build_exe.bat            # Script de empaquetado a ejecutable de Windows
├── requierements             # Dependencias pip (congeladas por versión)
├── img/                      # icono.ico (ejecutable) y Membrete.png (fondo de cada hoja, se lee en runtime)
└── data/
    ├── config_etiquetas.json # Catálogo de normas y sus campos (editable desde "Configuración")
    ├── fibras_nom004.json    # Catálogo de fibras naturales y químicas (NOM-004)
    ├── cuidado_nom004.json   # Frases adicionales de cuidado (NOM-004)
    ├── unidades_nom050.json  # Unidades que llevan "CONTENIDO NETO" (NOM-050)
    └── etiquetas/             # Excel→JSON crudo de cada archivo subido (ver ciclo de vida abajo)
```

`app.py` y `armadoEtiqueta.py` resuelven todas las rutas de `data/` como **rutas relativas al directorio de trabajo actual**, no hay un mecanismo de rutas absolutas ni de recursos empaquetados (`sys._MEIPASS`). Esto es intencional para que el ejecutable compilado siga leyendo/escribiendo junto a sí mismo, pero significa que **la app debe ejecutarse siempre desde la carpeta del proyecto** (o, una vez compilada, desde la carpeta donde vive el `.exe` junto a su copia de `data/`).

---

## 4. Arquitectura de datos en disco

El estado persistente es solo la configuración (normas y catálogos) y el volcado crudo de cada Excel subido. Ninguno es una base de datos: todo es JSON plano.

### 4.1 `data/config_etiquetas.json` — catálogo de normas

Diccionario `{ "NOM-XXX-...": { "campos": [...] } }`. Es la única fuente de verdad sobre qué normas existen y qué campos lleva cada una. Se edita a mano o desde la pantalla **Configuración** (vía `configuracion.py`).

```json
{
  "NOM-020-SCFI-1997": {
    "campos": ["EAN", "MARCA", "INSUMOS", "PAIS ORIGEN", "IMPORTADOR"]
  }
}
```

### 4.2 `data/etiquetas/<nombre_excel>.json` — volcado crudo del Excel

Lista de `dict` con **todas las columnas del Excel tal cual**, sin procesar. Es un artefacto de depuración/trazabilidad (permite inspeccionar exactamente qué leyó `pandas` de cada celda); la app no lo vuelve a leer.

**Ciclo de vida** (lo más particular del proyecto — ha cambiado varias veces durante el desarrollo, esta es la versión vigente):

1. Al **subir** un Excel, `excel_a_json` lo escribe de inmediato en `data/etiquetas/<nombre>.json` (para poder inspeccionarlo aunque el usuario nunca termine de generar).
2. Si el usuario **nunca hace clic en "Generar Etiquetas"** y quita el archivo (botón ✕) o carga uno distinto, `app._limpiar_json_abandonado()` borra ese `.json` — no debe quedar huérfano un archivo que nunca se usó.
3. Si el usuario **sí genera** las etiquetas, `app._generacion_completada` marca `self._archivo_generado = True` y el `.json` se conserva **permanentemente**.

```mermaid
flowchart LR
    A[Subir Excel] --> B["excel_a_json() escribe\ndata/etiquetas/&lt;nombre&gt;.json"]
    B --> C{"¿Se generan\nlas etiquetas?"}
    C -- "No — se quita\no se carga otro" --> D["_limpiar_json_abandonado()\nborra el .json"]
    C -- "Sí" --> E["Se conserva para siempre"]
```

---

## 5. Flujo funcional completo

```mermaid
flowchart TD
    Subir["Usuario sube/arrastra un .xlsx o .xls"] --> Preview["previsualizar_etiquetas_desde_excel()\n(hilo aparte, no bloquea la UI)"]
    Preview --> Check{"¿Falta CODIGO FORMATO\nen alguna fila?"}
    Check -- "Sí" --> Bloqueo["Botón 'Generar Etiquetas' deshabilitado\n+ mensaje con las filas exactas"]
    Check -- "No" --> Habilita["Botón 'Generar Etiquetas' habilitado"]
    Habilita --> Click["Usuario hace clic en Generar"]
    Click --> Gen["generar_etiquetas_desde_excel()\n(hilo aparte)"]
    Gen --> PorFila["Por cada fila:\n_analizar_fila → calcular_plantilla → guardar_plantilla_pdf / guardar_plantilla_docx"]
    PorFila --> Resumen["Resumen en 'Actividad reciente'\n(generadas / filas con problemas)"]
    Resumen --> Abrir["Se abre la carpeta de salida\ncon los PDF y Word"]
```

Puntos clave de este flujo:

- **Análisis y generación corren en hilos (`threading.Thread`) separados del hilo de UI**, comunicándose de vuelta con `self.root.after(0, callback, ...)`. Esto es constante en toda la app: nunca se hace I/O pesado directamente en un callback de botón.
- `_analizar_fila` (en `armadoEtiqueta.py`) es la **única** función que decide si una fila es válida y con qué norma — la usan tanto la previsualización como la generación real, así que ambas siempre coinciden en qué fila pasa y cuál no.
- La validación de la columna `CODIGO FORMATO` (ver [sección 7.1](#71-codigo-formato-es-obligatorio-en-todas-las-filas)) se aplica **dos veces**: en la previsualización (para deshabilitar el botón con un mensaje claro) y otra vez dentro de `generar_etiquetas_desde_excel` (como último guardián, por si se llama a esa función directamente sin pasar por la UI).

---

## 6. Módulos y funciones

### 6.1 `armadoEtiqueta.py` — lógica de negocio pura

Sin dependencia de Tkinter; se podría usar desde una CLI (de hecho tiene un `main()` para eso: `python armadoEtiqueta.py <excel> <carpeta_salida>`).

| Función | Qué hace |
|---|---|
| `cargar_config_etiquetas(config_path)` | Lee `data/config_etiquetas.json` |
| `construir_mapa_numero_a_norma(config)` | Mapea el número de norma (ej. `4`, `20`, `50`) → su clave completa (`NOM-020-SCFI-1997`), extraído por regex `NOM-(\d+)` |
| `extraer_numero_norma(valor)` | Extrae el primer número de la celda `CODIGO FORMATO` (ej. `"NOM004TEXX"` → `4`) |
| `buscar_valor_columna(fila, campo)` | Busca un valor en la fila tolerando variaciones de mayúsculas/espacios en el nombre de columna |
| `formatear_valor(campo, valor)` | Aplica prefijos especiales por campo — ver [7.2](#72-formateo-especial-de-campos) |
| `extraer_campos_etiqueta(fila, campos)` | Arma la lista `(campo, texto_formateado)` para los campos con valor, en el orden que define la norma |
| `excel_a_json(excel_path, carpeta_salida)` | Lee el Excel con `pandas`, lo convierte a `list[dict]` y lo escribe de inmediato en `data/etiquetas/` |
| `_analizar_fila(fila, idx, mapa, config)` | Determina norma + campos + error de una fila. Punto único de verdad compartido por previsualización y generación |
| `_filas_sin_codigo_formato(registros)` | Lista de números de fila (1-based) sin valor en `CODIGO FORMATO` |
| `previsualizar_etiquetas_desde_excel(excel_path, ...)` | Analiza sin generar PDFs; devuelve resumen + `filas_sin_codigo_formato` para la UI |
| `_titulo_hoja(fila, ean)` | Título de la hoja: solo la asignación (o el EAN si no hay), ej. `TJX 123456` |
| `_nombre_con_asignacion(fila)` | Nombre del archivo si hay asignación: asignación + descripción + contenido, ej. `TJX028 CREMA FACIAL 50 ml` |
| `_ruta_salida_unica(output_dir, nombre_base, nombres_usados)` | Devuelve la ruta base (sin extensión); `nombres_usados` evita que dos etiquetas con el mismo nombre se sobreescriban (les agrega sufijo `_2`, `_3`, …) |
| `generar_etiquetas_desde_excel(excel_path, output_dir, ...)` | Orquesta todo: valida, genera un PDF y un Word por fila válida, devuelve el `detalle` completo del lote |

### 6.1.1 `plantilla_asignaciones.py` — plantilla de impresión

Replica `TJX028 CREMA FACIAL 50 ml.docx`: cada etiqueta sale en una **hoja carta** con `img/Membrete.png` de fondo y, de arriba abajo:

1. **Título** (Calibri negrita 11): únicamente la asignación, ej. `TJX 123456`. Si el Excel no trae columna de asignación se usa el EAN.
2. **Subtítulo** fijo (Tw Cen MT 14): constante `SUBTITULO`.
3. **Tipo** (Tw Cen MT 14): `Tipo: Costura` / `Tipo: Adherible`, de la columna `TIPO DE ETIQUETA` (o `TIPO`); si la fila no trae valor, se omite el renglón.
4. **Recuadro de la etiqueta** centrado, de 7 × 9 cm como mínimo (en horizontal se intercambian las medidas). Los campos van en Arial, centrados y **en el orden configurado en la norma**: `DESCRIPCION`/`DENOMINACION`/`EAN`/`MARCA` en negrita 11, `CONTENIDO` en negrita 14 y el resto en 10. Si el texto no cabe en la hoja, la letra se reduce hasta un 60 %.
5. **"Altura del contenido"** y debajo su valor (ej. `2mm`), a la izquierda del recuadro y a la altura del contenido, tomado de la columna `MEDIDAS`. Si el Excel trae **dos** columnas `MEDIDAS` (pandas nombra la segunda `MEDIDAS.1`), la segunda es la altura y la primera son las medidas del producto, que se siguen imprimiendo dentro de la etiqueta en las normas que las llevan; si trae una sola, esa es la altura (`_altura_contenido`). Si la fila no trae altura, no se muestra.

`TIPO DE ETIQUETA` / `TIPO` (y `MEDIDAS` cuando es la única columna de medidas) se muestran fuera del recuadro, así que **nunca se imprimen dentro de la etiqueta** aunque estén entre los campos de la norma.

| Función | Qué hace |
|---|---|
| `calcular_plantilla(campos_texto, titulo, tipo, altura_contenido, orientacion)` | Calcula en puntos la posición de todo lo que va en la hoja; lo comparten PDF y Word |
| `guardar_plantilla_pdf(plantilla, ruta_salida)` | Escribe el PDF con texto real (seleccionable/copiable) |
| `guardar_plantilla_docx(plantilla, ruta_salida)` | Escribe el `.docx` editable: membrete en el encabezado, detrás del texto; la etiqueta es una tabla de tres columnas (anotación, recuadro con borde, vacía) |

El membrete original viene en CMYK y pesa ~1 MB; `_membrete_rgb` lo convierte una sola vez en memoria a RGB a 200 dpi (python-docx no acepta ese JPEG tal cual) y se reutiliza en todas las hojas. Si no se encuentra `img/Membrete.png`, la generación se detiene con un mensaje antes de procesar filas.

Si la fila trae asignación, los archivos se llaman asignación + descripción + contenido (`TJX028 CREMA FACIAL 50 ml.pdf`); si no, como antes (`<EAN>_<norma>`).

### 6.2 `app.py` — interfaz gráfica

Una sola clase, `GenerdorEtiquetas`, que construye la ventana en `__init__` y entra a `self.root.mainloop()`. No hay separación de vistas en archivos aparte: las dos páginas (Generador y Configuración) son métodos `_crear_pagina_*` dentro de la misma clase, montados una vez y mostrados/ocultados con `.pack()` / `.pack_forget()` — nunca se destruyen.

#### Página Generador
`_crear_pagina_generador`, `_render_dropzone_*`, `_construir_stepper`, `_cargar_archivo`, `_analizar_en_hilo` / `_analisis_completado`, `generar_pdf`, `_generar_en_hilo` / `_generacion_completada`.

Stepper de 4 pasos (`Archivo cargado → Analizando datos → Generando PDF y Word → Finalizado`), zona de "Actividad reciente" que va acumulando entradas con `_agregar_actividad`, y un banner final de éxito/error.

#### Página Configuración
`_crear_pagina_configuracion` + `_refrescar_lista_normas` / `_refrescar_editor_norma`. Panel izquierdo con la lista de normas (clic para seleccionar), panel derecho como editor: agregar/quitar campos (`_agregar_campo_editor` / `_quitar_campo_editor`), crear norma nueva (`_iniciar_nueva_norma`), guardar (`_guardar_norma_editor`, delega la validación y persistencia a `configuracion.py`) o eliminar (`_eliminar_norma_editor`, con confirmación).

El editor de una norma existente tiene tres pestañas (`CTkTabview`):

- **Campos**: orientación y lista de campos, como se describió arriba.
- **Reglas** (`_renderizar_reglas_editor`): las validaciones que bloquean el lote y el formato que se aplica a cada campo de la norma, tomados de `reglas_normas.py`. Es solo lectura: las reglas viven en código.
- **Catálogos** (`_renderizar_catalogos_editor`, solo si la norma tiene alguno): selector de catálogo, búsqueda, lista (un `tk.Listbox` nativo; una fila de widgets CTk por elemento tardaba segundos con ~70 fibras) y agregar / editar (doble clic) / quitar (con confirmación). Cada cambio se guarda al momento.

Las pestañas Reglas y Catálogos se arman al abrirlas (`_cambiar_pestana_editor`). Una norma nueva solo muestra sus campos: sus reglas dependen de su número y se ven una vez guardada.

### 6.3 `configuracion.py` — CRUD de normas

Capa delgada sobre `data/config_etiquetas.json`, sin ninguna dependencia de Tkinter (la usa `app.py`, pero podría reutilizarse desde un script o una futura CLI).

| Función | Qué hace |
|---|---|
| `cargar_config` / `guardar_config` | Leer/escribir el JSON completo |
| `listar_normas` / `obtener_campos` | Consultas de solo lectura |
| `validar_nombre_norma(nombre, config, excluir)` | Exige el patrón `NOM-<número>` (el mismo regex que usa `armadoEtiqueta.construir_mapa_numero_a_norma`, para que una norma nueva sea realmente reconocible) y **rechaza que dos normas compartan el mismo número** — si eso pasara, el generador solo podría usar una de las dos, y silenciosamente ignoraría la otra |
| `agregar_norma` / `eliminar_norma` / `actualizar_campos_norma` | Mutaciones sobre el diccionario en memoria (no persisten solas — hay que llamar `guardar_config` después) |
| `agregar_campo` / `eliminar_campo` | Helpers de más bajo nivel, no usados actualmente por la UI (que maneja la lista de campos completa vía `actualizar_campos_norma`), disponibles para uso programático |

### 6.4 Reglas y catálogos de las normas (`nom004.py`, `nom050.py`, `catalogos.py`, `reglas_normas.py`)

Las reglas de cada norma se programan en su propio módulo (`nom004.py`, `nom050.py`) y se identifican por el número de la norma, igual que el generador. Las listas que usan esas reglas son **catálogos editables** en JSON (`{"clave": [valores]}`), que se crean con sus valores iniciales si no existen:

| Norma | Catálogo | Archivo / clave | Lo usa |
|---|---|---|---|
| NOM-004 | Fibras naturales y químicas | `fibras_nom004.json` / `naturales`, `quimicas` | Validación de insumo y forro |
| NOM-004 | Frases adicionales de cuidado | `cuidado_nom004.json` / `adicionales` | Se permiten en cualquier parte del cuidado sin afectar el orden |
| NOM-050 | Unidades de contenido neto | `unidades_nom050.json` / `contenido_neto` | `nom050.formatear_contenido` |

- `catalogos.py`: `cargar_lista`, `guardar_lista`, `agregar_valor`, `renombrar_valor`, `eliminar_valor`. Rechaza vacíos y repetidos (sin importar mayúsculas) y escribe con temporal + reemplazo, como `configuracion.guardar_config`.
- `reglas_normas.py`: registro por número de norma de los catálogos (`CATALOGOS`) y de la descripción de las validaciones (`VALIDACIONES`) y formatos de campo (`formatos_de`) que muestra la pestaña Reglas. **Si se programa una regla nueva, hay que describirla aquí** para que aparezca en Configuración.
- El generador relee los catálogos en cada análisis (`nom050` reconstruye su regex solo cuando cambia la fecha del archivo), así que los cambios hechos en Configuración aplican sin reiniciar la app.

---

## 7. Reglas de negocio

### 7.1 `CODIGO FORMATO` es obligatorio en **todas** las filas

Es la columna que le dice al sistema qué norma (y por lo tanto qué campos y qué armado) le corresponde a cada etiqueta. La regla, reforzada varias veces durante el desarrollo hasta llegar a la versión estricta actual:

> Si **cualquier fila** del Excel no trae un valor en `CODIGO FORMATO` (columna ausente o celda vacía), **no se genera nada** — ni siquiera las filas que sí están completas — hasta que se corrija el archivo.

Esto se aplica en dos capas independientes (`_filas_sin_codigo_formato`):
1. En la UI, al analizar el archivo (`app._analisis_completado`): deshabilita el botón y muestra un error con los números de fila exactos.
2. Dentro de `generar_etiquetas_desde_excel` misma, como `ValueError` — así que aunque algo llamara a esa función sin pasar por la UI, sigue sin poder generar un lote incompleto.

Si la celda dice `SIN NORMA`, el producto no lleva etiqueta: la fila se omite sin contarse como error (`omitidas` en el resultado) y el resto del lote se genera.

Los **demás** tipos de error de fila (código que no coincide con ninguna norma configurada, o fila sin datos para los campos de su norma) sí se comportan distinto: esa fila puntual se omite y se reporta en `errores`, pero el resto del lote se genera con normalidad.

### 7.2 Formateo especial de campos

`formatear_valor` antepone texto fijo a ciertos campos, sea cual sea su valor:

| Campo | Transformación | Ejemplo |
|---|---|---|
| `PAIS ORIGEN` / `PAIS DE ORIGEN` / `PAIS` | `"HECHO EN {valor}"` (mayúsculas) | `MEXICO` → `HECHO EN MEXICO` |
| `TALLA` | `"TALLA {valor}"` | `M` → `TALLA M` |
| `FORRO` | `"FORRO {valor}"` (mayúsculas) | `ALGODON` → `FORRO ALGODON`; `SIN FORRO` → `SIN FORRO` (las leyendas "SIN…", "NO LLEVA…", "NO TIENE…" se imprimen solas y no se valida su composición) |
| `CONTENIDO` | Sin prefijo: se imprime solo el valor, en negrita y más grande | `50 ml` → `50 ml` |
| `CONTENIDO` (solo NOM-050) | `nom050.formatear_contenido`: `"CONTENIDO NETO {valor}"` si trae una unidad del catálogo `unidades_nom050.json` (ml, l, lt, litros, g, gr, gramos, kg, kilos, k...); si no, `"CONTENIDO {valor}"`. Si la celda ya trae la leyenda se reemplaza por la correcta | `500ml` → `CONTENIDO NETO 500ml`; `12 pzas` → `CONTENIDO 12 pzas` |

> **Nota técnica:** la condición para `FORRO` está escrita como `if campo_norm in ("FORRO"):`. Al faltarle la coma final, Python no interpreta `("FORRO")` como una tupla de un elemento sino como el string `"FORRO"` plano, así que `in` hace **verificación de substring**, no de igualdad — el bloque se dispara para cualquier `campo_norm` que sea substring de `"FORRO"` (`"FOR"`, `"ORRO"`, `"R"`, etc.), no solo para el campo exactamente llamado `FORRO`. En la práctica no suele causar problemas porque los nombres de campo de las normas configuradas no chocan con substrings de "FORRO", pero conviene tenerlo presente si se agrega algún campo con un nombre corto parecido. La forma correcta sería `campo_norm == "FORRO"` o `campo_norm in ("FORRO",)`.

### 7.3 Nomenclatura y de-duplicación de archivos PDF / Word

Si la fila trae asignación (`ASIGN`), cada etiqueta se guarda como asignación + descripción + contenido, ej. `TJX028 CREMA FACIAL 50 ml.pdf`; si no, como `<EAN>_<NORMA>.pdf` y `<EAN>_<NORMA>.docx` (o `FILA<n>_<NORMA>` si la fila tampoco trae EAN). Si dos filas del mismo lote producen el mismo nombre, `_ruta_salida_unica` les agrega un sufijo incremental (`_2`, `_3`, …) usando el diccionario compartido `nombres_usados`, para que nunca se sobreescriban entre sí dentro de una misma corrida.

### 7.4 Validación de nombres de norma (pantalla Configuración)

`configuracion.validar_nombre_norma` exige:
- Que el nombre contenga `NOM-<número>` (mismo patrón que usa el motor de generación para reconocerla).
- Que no exista ya una norma con ese nombre exacto.
- Que **ningún otro** nombre de norma extraiga el mismo número — de lo contrario, dos normas competirían por la misma fila del Excel y una de las dos quedaría inalcanzable sin ningún aviso.

---

## 8. Rendimiento y decisiones de diseño

Estas decisiones existen porque el volumen real de datos (lotes de ~10,000 etiquetas) rompía la implementación ingenua original. Se documentan aquí porque no son obvias leyendo el código aislado.

| Problema original | Síntoma | Solución |
|---|---|---|
| El análisis y la generación ocurrían en el hilo de UI | La ventana se congelaba mientras se leía el Excel o se generaban miles de etiquetas | Ambos corren en `threading.Thread`. La barra de progreso solo se actualiza cuando cambia el porcentaje entero, porque un `after()` por fila satura la cola de eventos de Tk |
| Mostrar todas las filas de un lote en la ventana de análisis | Miles de widgets de Tkinter la congelarían al abrirla | **Paginación** de la tabla de análisis (`FILAS_POR_PAGINA_ANALISIS = 200`) |

Patrón repetido en toda la app para evitar bloquear el hilo de Tkinter: *lanzar hilo → hilo hace el trabajo pesado → `self.root.after(0, callback, resultado)` entrega el resultado de vuelta al hilo principal para tocar la UI.* Tkinter no es thread-safe, así que **ningún hilo secundario toca un widget directamente** — siempre pasa por `root.after`.

---

## 9. Empaquetado (`build_exe.bat`)

Genera un ejecutable de Windows de un solo archivo con PyInstaller:

```bat
python -m PyInstaller --noconfirm --clean --windowed --onefile ^
  --name GeneradorEtiquetas --icon "img\icono.ico" ^
  --hidden-import openpyxl --hidden-import xlrd --hidden-import PIL._tkinter_finder ^
  --collect-all customtkinter --collect-all tkinterdnd2 --collect-all reportlab ^
  --collect-all pillow --collect-all pymupdf ^
  app.py
```

Notas:
- `--hidden-import openpyxl` / `xlrd`: pandas los carga dinámicamente según la extensión del archivo (`.xlsx` vs `.xls`), y el análisis estático de PyInstaller no siempre los detecta solo.
- `--collect-all tkinterdnd2`: trae archivos binarios no-Python (paquete Tcl de `tkdnd`) que PyInstaller no incluye automáticamente sin este flag.
- `--collect-all pymupdf` quedó de la pantalla "Etiquetas generadas" (vista previa de PDF), que ya se quitó. El código ya no importa `fitz`, así que se puede eliminar del script para que el `.exe` pese menos.
- **Después del build**, el script copia `data/config_etiquetas.json` a `dist/data/config_etiquetas.json`. Es necesario porque, como se explicó en la [sección 3](#3-estructura-del-repositorio), la app resuelve `data/` como ruta relativa al directorio de ejecución — empaquetar la carpeta con `--add-data` no serviría porque PyInstaller la extraería a una carpeta temporal (`sys._MEIPASS`) que el código nunca consulta.
- El ejecutable resultante (`dist/GeneradorEtiquetas.exe`) debe distribuirse **junto con** `dist/data/`, no solo, para poder arrancar.

---

## 10. Dependencias (`requierements`)

Instalación: `pip install -r requierements` (el nombre del archivo tiene la falta de ortografía tal cual).

Las relevantes en runtime están descritas en la [sección 2](#2-stack-tecnológico). El resto (`pyinstaller-hooks-contrib`, `altgraph`, `pefile`, `pywin32-ctypes`, etc.) son dependencias transitivas de PyInstaller para el build, y `docxtpl`/`PyPDF2`/`tkcalendar`/`pyxlsb` no se usan actualmente en el código — parecen quedar de un alcance previo o futuro del proyecto.

---

## 11. Limitaciones conocidas

- **Un solo usuario, sin bloqueo de archivos concurrente.** Si dos instancias de la app corrieran a la vez sobre la misma carpeta `data/`, podrían pisarse escrituras (no hay locking).
- **Específico de Windows:** usa `os.startfile` para abrir carpetas del explorador, y la carga de fuente (`RUTAS_FUENTE`) prioriza rutas de Windows (`C:/Windows/Fonts/arialbd.ttf`) con un *fallback* a Liberation Sans (típico de Linux) y finalmente a la fuente por defecto de Pillow si ninguna se encuentra.
- **Sin historial de lo generado:** la app no recuerda lotes anteriores. Las instalaciones que vienen de versiones previas pueden tener `data/estado_app.json` y `data/lotes/`; ya no se usan y se pueden borrar.
- **La particularidad de `FORRO`** descrita en [7.2](#72-formateo-especial-de-campos).
- **`data/etiquetas/` no se limpia retroactivamente:** la lógica de "borrar si nunca se generó" solo aplica hacia adelante, a partir de la versión actual del código — archivos huérfanos de sesiones anteriores no se eliminan automáticamente.
