# ARMADO DE ETIQUETAS SEGUN NORMA (NOM) A PARTIR DE UN EXCEL #
import json
import os
import re

import pandas as pd

from nom004 import (
    NUMERO_NORMA as NUMERO_NOM004, Nom004Validador, cargar_adicionales as cargar_adicionales_cuidado,
    cargar_catalogo as cargar_catalogo_fibras, leyenda_sin_composicion,
)
from nom050 import NUMERO_NORMA as NUMERO_NOM050, formatear_contenido
import nom141
import nom189
from plantilla_asignaciones import (
    MEMBRETE_PATH, calcular_plantilla, guardar_plantilla_docx, guardar_plantilla_pdf, guardar_plantilla_png,
)

# Formatos de salida de generar_etiquetas_desde_excel.
FORMATO_PDF_WORD = "pdf_word"  # hoja membretada en PDF y Word
FORMATO_PNG = "png"            # solo la etiqueta como imagen

DEFAULT_CONFIG_PATH = os.path.join("data", "config_etiquetas.json")
DEFAULT_JSON_DIR = os.path.join("data", "etiquetas")

COLUMNA_NORMA = "CODIGO FORMATO"
# Valor de CODIGO FORMATO para productos que no llevan etiqueta: la fila se
# omite del lote sin contarse como error.
SIN_NORMA = "SIN NORMA"

# Columnas opcionales del Excel para el encabezado de la hoja (plantilla de
# asignaciones). Se aceptan varios nombres porque cada cliente los escribe
# distinto; si no vienen, esa parte del encabezado simplemente se omite.
COLUMNAS_ASIGNACION = ("ASIGN", "ASIGNACION", "ASIGNACIÓN")
COLUMNAS_DESCRIPCION = ("DESCRIPCION", "DESCRIPCIÓN", "DENOMINACION", "DENOMINACIÓN")
# El tipo (Costura / Adherible) va fuera del recuadro, bajo el subtítulo, así
# que estas columnas nunca se imprimen dentro de la etiqueta aunque estén
# entre los campos de la norma.
COLUMNAS_TIPO = ("TIPO DE ETIQUETA", "TIPO")
# La altura del contenido (ej. "2mm") se imprime fuera del recuadro, junto a
# la leyenda "Altura del contenido". Sale de una columna MEDIDAS: si el Excel
# trae dos, la segunda es la altura y la primera son las medidas del producto
# (van dentro de la etiqueta en las normas que las llevan); si trae una sola,
# esa es la altura. Ver _altura_contenido.
COLUMNA_MEDIDAS = "MEDIDAS"

_CARACTERES_INVALIDOS = re.compile(r'[<>:"/\\|?*]')

# pandas renombra los encabezados repetidos como "MEDIDAS.1", "MEDIDAS.2"...
_SUFIJO_COLUMNA_REPETIDA = re.compile(r"\.\d+$")

def _nombre_archivo_seguro(texto):
    texto = _CARACTERES_INVALIDOS.sub("_", str(texto).strip())
    return texto or "SIN_DATO"

def cargar_config_etiquetas(config_path=DEFAULT_CONFIG_PATH):
    with open(config_path, "r", encoding="utf-8") as f:
        return json.load(f)

def construir_mapa_numero_a_norma(config):
    """Mapea el número de una norma (ej. 4, 15, 50) a su clave completa del JSON."""
    mapa = {}
    for norma in config:
        match = re.search(r"NOM-(\d+)", norma.upper())
        if match:
            mapa[int(match.group(1))] = norma
    return mapa

def extraer_numero_norma(valor):
    """Extrae el primer número encontrado (ej. 'NOM004TEXX' -> 4)."""
    match = re.search(r"\d+", str(valor))
    if not match:
        return None
    return int(match.group())

def es_sin_norma(codigo_formato):
    """Si el CODIGO FORMATO indica que el producto no lleva etiqueta."""
    return " ".join(str(codigo_formato or "").split()).upper() == SIN_NORMA

def buscar_valor_columna(fila, campo):
    """Busca un valor en la fila tolerando variaciones de mayúsculas/espacios."""
    if campo in fila:
        return fila[campo]
    campo_norm = campo.strip().upper()
    for clave, valor in fila.items():
        if str(clave).strip().upper() == campo_norm:
            return valor
    return None

def _primer_valor(fila, columnas):
    """Primer valor no vacío entre varias columnas alternativas."""
    for columna in columnas:
        valor = buscar_valor_columna(fila, columna)
        texto = str(valor).strip() if valor is not None else ""
        if texto and texto.upper() not in ("NAN", "N/A", "NONE"):
            return texto
    return ""

def _antepone(prefijo, texto):
    if texto.upper().startswith(prefijo.rstrip(": ").upper()):
        return texto
    return f"{prefijo}{texto}"

#Reglas para anteponer titulos ej: HECHO EN... FORRO, TALLA, PAIS ORIGEN.
def formatear_valor(campo, valor):
    if valor is None:
        return None
    texto = str(valor).strip()
    if texto == "" or texto.upper() in ("NAN", "N/A", "NONE"):
        return None

    campo_norm = campo.strip().upper()
    # ANTEPONER HECHO EN ANTES DEL PAIS ORIGEN
    if campo_norm in ("PAIS DE ORIGEN", "PAIS", "PAIS ORIGEN"):
        return f"HECHO EN {texto.upper()}"
    # ANTEPONER FORRO ANTES DEL TEXTO DE FORRO
    if campo_norm == "FORRO":
        # "SIN FORRO", "NO LLEVA FORRO"... se imprimen solas, sin repetir FORRO
        leyenda = leyenda_sin_composicion(texto).upper()
        if leyenda.startswith("SIN") or "FORRO" in leyenda:
            return leyenda
        return f"FORRO {texto}"
    # # ANTEPONER TALLA ANTES DEL TEXTO DE TALLA
    # if campo_norm == "TALLA":
    #     return f"TALLA {texto}"
    # ANTEPONER INGREDIENTES (EN LA NORMA EL CAMPO SE LLAMA "INSUMOS/INGREDIENTES")
    if campo_norm in ("INGREDIENTES", "INSUMOS/INGREDIENTES"):
        return _antepone("Ingredientes: ", texto)
    # CONTENIDO, IMPORTADOR SE IMPRIMEN SOLO CON SU VALOR, SIN PREFIJO
    # (salvo CONTENIDO en la NOM-050, ver nom050.formatear_contenido)
    return texto

def extraer_campos_etiqueta(fila, campos):
    """Devuelve la lista de (campo, texto_formateado) para los campos con valor."""
    resultado = []
    for campo in campos:
        valor = buscar_valor_columna(fila, campo)
        texto = formatear_valor(campo, valor)
        if texto:
            resultado.append((campo, texto))
    return resultado

def excel_a_json(excel_path, carpeta_salida=DEFAULT_JSON_DIR):
    """Lee el Excel y lo guarda de inmediato como .json en `carpet
    a_salida`
    (se necesita ahí desde la subida, no solo tras generar, para poder
    inspeccionar cómo queda extraído el texto). Si el usuario nunca genera
    las etiquetas con este archivo, la app se encarga de borrar ese .json
    (ver app._cargar_archivo / _quitar_archivo)."""
    df = pd.read_excel(excel_path, dtype=str)
    df = df.fillna("")
    registros = df.to_dict(orient="records")

    os.makedirs(carpeta_salida, exist_ok=True)
    nombre_base = os.path.splitext(os.path.basename(excel_path))[0]
    json_path = os.path.join(carpeta_salida, f"{nombre_base}.json")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(registros, f, ensure_ascii=False, indent=2)

    return registros, json_path

def _columnas_medidas(fila):
    """Nombres de las columnas MEDIDAS de la fila, en el orden del Excel."""
    return [
        clave for clave in fila
        if _SUFIJO_COLUMNA_REPETIDA.sub("", str(clave)).strip().upper() == COLUMNA_MEDIDAS
    ]

def _altura_contenido(fila):
    """Devuelve (altura, medidas_van_en_etiqueta). Con dos columnas MEDIDAS la
    altura es la segunda y la primera se queda para la etiqueta; con una sola,
    esa es la altura y ya no se imprime dentro del recuadro."""
    columnas = _columnas_medidas(fila)
    if not columnas:
        return "", True
    columna_altura = columnas[1] if len(columnas) > 1 else columnas[0]
    return _primer_valor(fila, (columna_altura,)), len(columnas) > 1

def _titulo_hoja(fila, ean):
    """Título de la hoja: únicamente la asignación, ej. 'TJX 123456' (o el EAN
    si el Excel no trae asignación)."""
    return _primer_valor(fila, COLUMNAS_ASIGNACION) or ean

def _nombre_con_asignacion(fila):
    """Nombre del archivo cuando la fila trae asignación, ej. 'TJX028 CREMA
    FACIAL 50 ml': asignación, descripción y contenido."""
    partes = [
        _primer_valor(fila, COLUMNAS_ASIGNACION),
        _primer_valor(fila, COLUMNAS_DESCRIPCION),
        _primer_valor(fila, ("CONTENIDO",)),
    ]
    return " ".join(p for p in partes if p)

def _campos_nom141(fila, campos, campos_texto):
    """NOM-141: las LEYENDAS se arman según el tipo de producto de la
    DESCRIPCION (aunque el Excel no traiga esa columna) y el CONTENIDO va sin
    la leyenda "CONTENIDO"."""
    textos = dict(campos_texto)
    descripcion = _primer_valor(fila, COLUMNAS_DESCRIPCION)
    ingredientes = _primer_valor(fila, ("INSUMOS/INGREDIENTES", "INGREDIENTES"))
    generadas = nom141.generar_leyendas(descripcion, ingredientes)
    resultado = []
    for campo in campos:
        campo_norm = campo.strip().upper()
        texto = textos.get(campo)
        if campo_norm == "LEYENDAS":
            texto = nom141.combinar_leyendas(generadas, texto or "") or None
        elif campo_norm in ("CONTENIDO", "CONTENIDO NETO") and texto:
            texto = nom141.formatear_contenido(texto)
        if texto:
            resultado.append((campo, texto))
    return resultado

def es_nom189(norma):
    """Si el nombre de norma (clave de config) es la NOM-189."""
    match = re.search(r"NOM-(\d+)", str(norma or "").upper())
    return bool(match) and int(match.group(1)) == nom189.NUMERO_NORMA

def _analizar_fila(fila, idx, mapa_numero_a_norma, config):
    """Determina la norma, los campos y el estado de una fila del Excel.

    Se usa tanto en la previsualización como en la generación real para que
    ambas coincidan exactamente en qué fila es válida y con qué norma."""
    ean = buscar_valor_columna(fila, "EAN")
    marca = buscar_valor_columna(fila, "MARCA")
    codigo_formato = buscar_valor_columna(fila, COLUMNA_NORMA)

    item = {
        "fila": idx,
        "ean": str(ean).strip() if ean else "",
        "marca": str(marca).strip() if marca else "",
        "codigo_formato": str(codigo_formato).strip() if codigo_formato else "",
        "norma": None,
        "campos_texto": [],
        "orientacion": "vertical",
        "error": None,
        "omitida": False,
    }

    if not codigo_formato or not str(codigo_formato).strip():
        item["error"] = f"Falta la columna '{COLUMNA_NORMA}'"
        return item

    if es_sin_norma(codigo_formato):
        item["omitida"] = True
        return item

    numero = extraer_numero_norma(codigo_formato)
    if numero is None or numero not in mapa_numero_a_norma:
        item["error"] = f"Código '{codigo_formato}' no coincide con ninguna norma"
        return item

    norma = mapa_numero_a_norma[numero]
    altura_contenido, medidas_en_etiqueta = _altura_contenido(fila)
    fuera_de_etiqueta = COLUMNAS_TIPO if medidas_en_etiqueta else COLUMNAS_TIPO + (COLUMNA_MEDIDAS,)
    campos = [c for c in config[norma]["campos"] if c.strip().upper() not in fuera_de_etiqueta]
    campos_texto = extraer_campos_etiqueta(fila, campos)
    if numero == NUMERO_NOM050:
        campos_texto = [
            (campo, formatear_contenido(texto) if campo.strip().upper() == "CONTENIDO" else texto)
            for campo, texto in campos_texto
        ]
    elif numero == nom141.NUMERO_NORMA:
        campos_texto = _campos_nom141(fila, campos, campos_texto)

    item["norma"] = norma
    item["campos_texto"] = campos_texto
    item["orientacion"] = config[norma].get("orientacion", "vertical")
    item["asignacion"] = _primer_valor(fila, COLUMNAS_ASIGNACION)
    item["titulo"] = _titulo_hoja(fila, item["ean"])
    item["nombre_archivo"] = _nombre_con_asignacion(fila)
    item["tipo"] = _primer_valor(fila, COLUMNAS_TIPO).capitalize()
    item["altura_contenido"] = altura_contenido
    if not campos_texto:
        item["error"] = f"Sin datos para los campos de la norma {norma}"

    return item

def _filas_sin_codigo_formato(registros):
    """Números de fila (1-based) donde falta un valor en la columna
    'CODIGO FORMATO' (ya sea porque la columna no existe en el Excel o
    porque esa celda está en blanco). Esa columna es la que le dice al
    sistema qué norma y qué armado le corresponde a cada etiqueta, así que
    si falta en cualquier fila no se debe generar nada hasta corregirla."""
    return [
        idx for idx, fila in enumerate(registros, start=1)
        if not (buscar_valor_columna(fila, COLUMNA_NORMA) or "").strip()
    ]

def _revisar_normas(registros, bases_ulta=False):
    """Revisa las reglas de la NOM-004 (insumo, forro y cuidado) y de la
    NOM-141 (leyendas precautorias) en las filas de esas normas. Las leyendas
    de la NOM-189 no se revisan aquí: las evalúa el ejecutivo técnico a mano
    (ver generar_etiquetas_desde_excel, filas_sin_leyendas). Devuelve
    {fila: (revision, observaciones)}; si alguna fila trae observaciones no se
    genera nada del lote hasta corregir el Excel.

    `bases_ulta`: en las bases de ULTA el CUIDADO no se revisa; se imprime tal
    como viene declarado."""
    validador = None
    resultado = {}
    for idx, fila in enumerate(registros, start=1):
        numero = extraer_numero_norma(buscar_valor_columna(fila, COLUMNA_NORMA) or "")
        if numero == NUMERO_NOM004:
            if validador is None:
                validador = Nom004Validador(fibras=cargar_catalogo_fibras(), adicionales=cargar_adicionales_cuidado())
            revision = validador.revisar(fila, revisar_cuidado=not bases_ulta)
        elif numero == nom141.NUMERO_NORMA:
            revision = nom141.revisar(
                _primer_valor(fila, COLUMNAS_DESCRIPCION), _primer_valor(fila, ("LEYENDAS",)),
                _primer_valor(fila, ("INSUMOS/INGREDIENTES", "INGREDIENTES")),
            )
        else:
            continue
        resultado[idx] = (revision, Nom004Validador.observaciones(revision))
    return resultado

def _filas_con_observaciones(revisiones):
    """[(fila, observaciones)] de las filas que no cumplen alguna regla."""
    return [(idx, obs) for idx, (_, obs) in revisiones.items() if obs]

def previsualizar_etiquetas_desde_excel(excel_path, config_path=DEFAULT_CONFIG_PATH, json_dir=DEFAULT_JSON_DIR,
                                        bases_ulta=False):
    """Analiza el Excel y arma un resumen (fila, EAN, marca, norma, campos, error)
    sin generar imágenes ni PDFs, para que el usuario verifique antes de generar."""
    config = cargar_config_etiquetas(config_path)
    mapa_numero_a_norma = construir_mapa_numero_a_norma(config)

    registros, json_path = excel_a_json(excel_path, json_dir)
    revisiones = _revisar_normas(registros, bases_ulta=bases_ulta)

    detalle = []
    for idx, fila in enumerate(registros, start=1):
        item = _analizar_fila(fila, idx, mapa_numero_a_norma, config)
        revision, observaciones = revisiones.get(idx, ([], []))
        detalle.append({
            "fila": item["fila"],
            "ean": item["ean"],
            "marca": item["marca"],
            "codigo_formato": item["codigo_formato"],
            "norma": item["norma"],
            "descripcion": _primer_valor(fila, COLUMNAS_DESCRIPCION),
            "campos": [c for c, _ in item["campos_texto"]],
            "campos_texto": item["campos_texto"],
            "error": item["error"],
            "omitida": item["omitida"],
            "revision": revision,
            "observaciones": observaciones,
        })

    return {
        "total_filas": len(registros),
        "listas": sum(1 for d in detalle if not (d["error"] or d["omitida"] or d["observaciones"])),
        "omitidas": sum(1 for d in detalle if d["omitida"]),
        "detalle": detalle,
        "json_path": json_path,
        "filas_sin_codigo_formato": _filas_sin_codigo_formato(registros),
        "filas_con_observaciones": _filas_con_observaciones(revisiones),
    }

def _ruta_salida_unica(output_dir, nombre_base, nombres_usados):
    """Ruta base (sin extensión) para los archivos de una etiqueta.

    `nombres_usados` es un dict compartido entre llamadas para evitar que dos
    etiquetas con el mismo EAN + norma se sobreescriban entre sí.
    """
    nombre = _nombre_archivo_seguro(nombre_base)
    contador = nombres_usados.get(nombre, 0)
    nombres_usados[nombre] = contador + 1
    nombre_final = nombre if contador == 0 else f"{nombre}_{contador + 1}"

    os.makedirs(output_dir, exist_ok=True)
    return os.path.join(output_dir, nombre_final)

def generar_etiquetas_desde_excel(
    excel_path,
    output_dir,
    config_path=DEFAULT_CONFIG_PATH,
    json_dir=DEFAULT_JSON_DIR,
    log_callback=None,
    filas_sin_leyendas=(),
    formato=FORMATO_PDF_WORD,
    bases_ulta=False,
):
    """`filas_sin_leyendas`: números de fila de la NOM-189 que el ejecutivo
    técnico marcó como libres de leyendas precautorias; se imprimen sin el
    campo LEYENDAS.

    `formato`: FORMATO_PDF_WORD (hoja membretada en .pdf y .docx) o
    FORMATO_PNG (solo la etiqueta como imagen .png).

    `bases_ulta`: no se revisa el CUIDADO; se imprime tal como viene."""
    if formato not in (FORMATO_PDF_WORD, FORMATO_PNG):
        raise ValueError(f"Formato de salida desconocido: {formato}")
    filas_sin_leyendas = set(filas_sin_leyendas)

    def log(mensaje):
        if log_callback:
            log_callback(mensaje)

    # Sin el membrete no se puede armar ninguna hoja; se avisa una sola vez
    # en lugar de marcar error en cada fila. El PNG no lleva membrete.
    if formato == FORMATO_PDF_WORD and not os.path.exists(MEMBRETE_PATH):
        raise FileNotFoundError(
            f"No se encontró el membrete '{MEMBRETE_PATH}'. Debe estar en la carpeta img "
            "junto a la aplicación."
        )

    config = cargar_config_etiquetas(config_path)
    mapa_numero_a_norma = construir_mapa_numero_a_norma(config)

    registros, json_path = excel_a_json(excel_path, json_dir)
    log(f"Excel convertido a JSON: {json_path}")

    filas_sin_codigo_formato = _filas_sin_codigo_formato(registros)
    if filas_sin_codigo_formato:
        filas_txt = ", ".join(str(f) for f in filas_sin_codigo_formato[:15])
        extra = "…" if len(filas_sin_codigo_formato) > 15 else ""
        raise ValueError(
            f"Falta la columna '{COLUMNA_NORMA}' en la(s) fila(s): {filas_txt}{extra}. "
            "Esa columna es indispensable para saber qué norma y qué armado le corresponde a "
            "cada etiqueta, así que hay que completarla en todas las filas antes de generar."
        )

    filas_con_observaciones = _filas_con_observaciones(_revisar_normas(registros, bases_ulta=bases_ulta))
    if filas_con_observaciones:
        filas_txt = ", ".join(str(f) for f, _ in filas_con_observaciones[:15])
        extra = "…" if len(filas_con_observaciones) > 15 else ""
        raise ValueError(
            f"La(s) fila(s) {filas_txt}{extra} no cumplen las reglas de su norma (NOM-004: insumo, "
            "forro o cuidado; NOM-141: leyendas). Corrige el Excel y vuelve a subirlo antes de generar."
        )

    os.makedirs(output_dir, exist_ok=True)

    archivos_generados = []
    archivos_word = []
    errores = []
    omitidas = 0
    detalle = []
    nombres_usados = {}

    for idx, fila in enumerate(registros, start=1):
        item = _analizar_fila(fila, idx, mapa_numero_a_norma, config)
        if idx in filas_sin_leyendas and es_nom189(item["norma"]):
            item["campos_texto"] = [(c, t) for c, t in item["campos_texto"] if c.strip().upper() != "LEYENDAS"]
        registro = {
            "fila": item["fila"],
            "ean": item["ean"],
            "marca": item["marca"],
            "norma": item["norma"],
            "campos": [c for c, _ in item["campos_texto"]],
            "error": item["error"],
            "omitida": item["omitida"],
            "pdf_path": None,
            "docx_path": None,
            "png_path": None,
        }

        if item["omitida"]:
            omitidas += 1
            detalle.append(registro)
            continue

        if item["error"]:
            errores.append(f"Fila {idx}: {item['error']}")
            detalle.append(registro)
            continue

        try:
            plantilla = calcular_plantilla(
                item["campos_texto"], item["titulo"], item["tipo"],
                item["altura_contenido"], item["orientacion"],
            )
        except Exception as e:
            mensaje = f"error generando la etiqueta ({e})"
            errores.append(f"Fila {idx}: {mensaje}")
            registro["error"] = mensaje
            detalle.append(registro)
            continue

        # Con asignación el archivo lleva asignación, descripción y contenido (ej.
        # "TJX028 CREMA FACIAL 50 ml"); si no, EAN + norma.
        if item["asignacion"]:
            nombre_base = item["nombre_archivo"]
        else:
            ean = item["ean"] or f"FILA{idx}"
            nombre_base = f"{ean}_{item['norma']}"
        carpeta_norma = os.path.join(output_dir, _nombre_archivo_seguro(item["norma"]))

        ruta_base = _ruta_salida_unica(carpeta_norma, nombre_base, nombres_usados)
        try:
            if formato == FORMATO_PNG:
                ruta_png = guardar_plantilla_png(plantilla, ruta_base + ".png")
            else:
                ruta_pdf = guardar_plantilla_pdf(plantilla, ruta_base + ".pdf")
                ruta_docx = guardar_plantilla_docx(plantilla, ruta_base + ".docx")
        except Exception as e:
            mensaje = f"error guardando la etiqueta ({e})"
            errores.append(f"Fila {idx}: {mensaje}")
            registro["error"] = mensaje
            detalle.append(registro)
            continue

        if formato == FORMATO_PNG:
            registro["png_path"] = ruta_png
            archivos_generados.append(ruta_png)
            log(f"Fila {idx}: etiqueta guardada -> {os.path.basename(ruta_base)} (.png)")
        else:
            registro["pdf_path"] = ruta_pdf
            registro["docx_path"] = ruta_docx
            archivos_generados.append(ruta_pdf)
            archivos_word.append(ruta_docx)
            log(f"Fila {idx}: etiqueta guardada -> {os.path.basename(ruta_base)} (.pdf y .docx)")
        detalle.append(registro)

    if not archivos_generados:
        raise ValueError("No se generó ninguna etiqueta. Revisa el archivo Excel y la columna '" + COLUMNA_NORMA + "'.")

    log(f"Carpeta de salida: {output_dir}")

    return {
        "total_filas": len(registros),
        "generadas": len(archivos_generados),
        "errores": errores,
        "omitidas": omitidas,
        "json_path": json_path,
        "output_dir": output_dir,
        "archivos": archivos_generados,
        "archivos_word": archivos_word,
        "formato": formato,
        "detalle": detalle,
    }

def main():
    import sys

    if len(sys.argv) < 3:
        print("Uso: python armadoEtiqueta.py <excel> <carpeta_salida>")
        return

    resultado = generar_etiquetas_desde_excel(sys.argv[1], sys.argv[2], log_callback=print)
    print(resultado)

if __name__ == "__main__":
    main()
    