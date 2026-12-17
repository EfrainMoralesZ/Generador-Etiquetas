"""Reglas NOM-004-SE-2021 (insumo, forro e instrucciones de cuidado) para revisar una fila del Excel."""
from __future__ import annotations

import json
import os
import re
import unicodedata
from typing import Any

from catalogos import cargar_lista

NUMERO_NORMA = 4

# Catálogo editable de fibras: si no existe se crea con las fibras iniciales.
CATALOGO_FIBRAS_PATH = os.path.join("data", "fibras_nom004.json")
# Frases adicionales de cuidado (editables): se permiten en cualquier parte del
# texto y no cuentan como una de las partes obligatorias de las instrucciones.
CATALOGO_CUIDADO_PATH = os.path.join("data", "cuidado_nom004.json")

FIBRAS_NATURALES = [
    "Seda", "Tasar", "Muga", "Eri", "Anaphe", "Biso", "Lana", "Alpaca", "Angora", "Cashmere", "Camello", "Guanaco",
    "Llama", "Mohair", "Vicuña", "Yak", "Toro", "Castor", "Ciervo", "Cabra", "Caballo", "Conejo", "Liebre", "Nutria",
    "Foca", "Rata almizclera", "Reno", "Visón", "Marta", "Sable", "Comadreja", "Oso", "Armiño", "Zorro del ártico",
    "Algodón", "Akund", "Kapok", "Cáñamo", "Muo", "Yute", "Kenaf", "Lino", "Ramio", "Rosella", "Sunn", "Ureña",
    "Abutilón", "Punga", "Adelfa azuloso", "Ortiga", "Bambú", "Ricino", "Abacá", "Alfa", "Áloe", "Fique", "Henequén",
    "Maguey", "Lino de Nueva Zelanda", "Sisal", "Tampico", "Ixtle de palma", "Hoja de piña", "Pita", "Fibra de junco",
    "Coco", "Asbesto", "Amianto", "Goma",
]
FIBRAS_QUIMICAS = [
    "Cupro", "Lyocell", "Modal", "Viscosa", "Rayón", "Acetato", "Triacetato", "Alginato", "Acrílico", "Aramida",
    "Clorofibra", "Elastano", "Elastodieno", "Fluorofibra", "Modacrílica", "Poliamida", "Nylon", "Poliéster",
    "Polietileno", "Poliimida", "Polipropileno", "Vidrio", "Vinilo", "Carbón", "Metal", "Elastomultiéster",
    "Elasterell-p", "Polilactida", "PLA", "Elastolefin", "Lastol", "Spandex", "Lycra",
    "ABS", "PVC", "Poliuretano", "Resina", "Hierro",
]
# Fibras con calificativo (recicladas, orgánicas) y "otras fibras".
FIBRAS_COMPUESTAS = [
    "Poliéster reciclado", "Poliéster reciclado (PET)", "Nylon reciclado", "Poliamida reciclada",
    "Algodón orgánico", "Otras fibras",
]

COLUMNAS_INSUMO = ["INSUMOS", "INSUMO PRINCIPAL", "INSUMO PRICIPAL", "INSUMOS/INGREDIENTES"]
COLUMNAS_FORRO = ["FORRO"]
COLUMNAS_CUIDADO = ["CUIDADO", "INSTRUCCIONES DE CUIDADO"]

NO_APLICA = {"", "NO APLICA", "SI APLICA", "N/A", "NA", "NAN", "NONE", "VER ETIQUETA"}

# Leyendas que declaran que no hay composición: "SIN FORRO", "FORRO: SIN FORRO",
# "SIN RELLENO", "NO LLEVA FORRO", "NO TIENE"... Si la celda trae algún número
# no es una leyenda y se revisa como composición.
_LEYENDA_SIN_COMPOSICION = re.compile(
    r"(?:(?:insumos?|forro)\s*:?\s*)?((?:sin|no\s+(?:lleva|tiene|contiene|incluye|cuenta\s+con|aplica))\b[^\d%]*)", re.I
)


def leyenda_sin_composicion(valor: Any) -> str:
    """La leyenda (sin el prefijo "FORRO:" / "INSUMO:") si la celda declara que
    no hay composición; "" si no es una de esas leyendas."""
    match = _LEYENDA_SIN_COMPOSICION.fullmatch(str(valor or "").strip())
    return match.group(1).strip(" .") if match else ""


# Orden de generate_care_instructions_text(); patrones sobre texto en minúsculas y sin acentos.
PARTES_CUIDADO: dict[str, tuple[str, str]] = {
    "lavado": ("tipo de lavado", r"lava(do|r)\s+(a\s+mano|a\s+maquina|en\s+seco|profesional)|lavado\s+profesional|limpieza\s+en\s+seco"),
    "temperatura": ("temperatura de lavado", r"temperatura|agua\s+(fria|tibia|caliente)|\bg?ua\s+(fria|tibia|caliente)|\b(fria|tibia|caliente)\b|\d+\s*°?\s*c\b"),
    "ciclo": ("ciclo", r"\bciclo\b"),
    "uso_de": ("uso de jabón o detergente", r"\b(jabon|detergente)\b"),
    "blanqueo": ("blanqueo", r"blanqueador|\bcloro\b"),
    "secado_maquina": ("secado en máquina", r"secado\s+en\s+maquina|secadora|secado\s+profesional"),
    "secado_exprimido": ("exprimido", r"exprimi"),
    "secado_centrifugado": ("centrifugado", r"centrifug"),
    "secado_colgado": ("colgado (línea u horizontal)", r"secado\s+de\s+linea|secado\s+horizontal|\blinea\b|tender|colgad"),
    "secado_ubicacion": ("ubicación del secado (sol o sombra)", r"al\s+sol\b|a\s+la\s+sombra"),
    "planchar": ("planchado", r"planch"),
}
# El lavado en seco ("lavado en seco profesional", "lavado profesional en seco"...)
# basta por sí solo como instrucción de cuidado; "no lavar en seco" no cuenta.
LAVADO_EN_SECO = r"(?<!\bno )\b(lava(do|r)|limpieza)\s+(profesional\s+)?en\s+seco\b"
PARTES_SECADO = ["secado_maquina", "secado_exprimido", "secado_centrifugado", "secado_colgado", "secado_ubicacion"]

ADICIONALES = [
    "Lavar por separado", "Lavar con colores similares", "Lavar antes de utilizar", "Lavar por el revés",
    "No exprimir o no torcer", "Limpiar sólo con paño húmedo", "No agregar suavizante para telas",
    "Retirar inmediatamente", "Planchar solo por el revés", "No planchar los adornos", "Utilizar paño para planchado",
    "No utilizar blanqueadores ópticos", "Utilizar red de lavado", "No planchar con vapor", "Sólo vapor", "No remojar",
    "Se recomienda plancha de vapor", "Secar lejos del calor directo", "Dar forma nuevamente mientras está húmedo",
    "Dar forma nuevamente y secar en posición horizontal",
    "Planchar con un paño para evitar abrillantamiento o amarillamiento",
]


def cargar_catalogo(ruta: str = CATALOGO_FIBRAS_PATH) -> list[str]:
    """Fibras del catálogo editable (JSON). Si no existe, lo crea con las fibras iniciales."""
    if not os.path.exists(ruta):
        os.makedirs(os.path.dirname(ruta) or ".", exist_ok=True)
        with open(ruta, "w", encoding="utf-8") as f:
            json.dump({"naturales": FIBRAS_NATURALES, "quimicas": FIBRAS_QUIMICAS, "compuestas": FIBRAS_COMPUESTAS},
                      f, ensure_ascii=False, indent=4)
    with open(ruta, "r", encoding="utf-8") as f:
        catalogo = json.load(f)
    return [str(fibra).strip() for lista in catalogo.values() for fibra in lista if str(fibra).strip()]


def cargar_adicionales(ruta: str = CATALOGO_CUIDADO_PATH) -> list[str]:
    """Frases adicionales de cuidado del catálogo editable (se crea si no existe)."""
    return cargar_lista(ruta, "adicionales", ADICIONALES)


def normalizar(texto: str) -> str:
    """Minúsculas y sin acentos (ñ -> n)."""
    sin_acentos = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("ascii")
    return sin_acentos.lower()


def formato_porcentaje(valor: float) -> str:
    return f"{valor:.2f}".rstrip("0").rstrip(".")


class Nom004Validador:
    def __init__(self, fibras: list[str] | None = None, adicionales: list[str] | None = None) -> None:
        # En producción pásale los catálogos editables (cargar_catalogo / cargar_adicionales);
        # sin ellos usa las listas iniciales.
        self.fibras = fibras if fibras is not None else FIBRAS_NATURALES + FIBRAS_QUIMICAS + FIBRAS_COMPUESTAS
        self.adicionales = adicionales if adicionales is not None else ADICIONALES

    # ---------- fila completa ----------

    def revisar(self, fila: dict[str, Any], revisar_cuidado: bool = True) -> list[dict[str, Any]]:
        """Todas las reglas revisadas: [{columna, regla, ok, mensaje}].
        Con `revisar_cuidado=False` (bases de ULTA) el CUIDADO no se revisa y se
        imprime tal como viene declarado."""
        revision: list[dict[str, Any]] = []

        for columnas, que in ((COLUMNAS_INSUMO, "insumo"), (COLUMNAS_FORRO, "forro")):
            columna, valor = self._celda(fila, columnas)
            if leyenda_sin_composicion(valor):
                continue  # "SIN FORRO" y similares: no hay porcentajes que exigir
            if columna is not None and not self._no_aplica(valor):
                revision += [{"columna": columna, **r} for r in self.revisar_composicion(valor, que)]

        # El cuidado es opcional (como la talla): si la celda viene vacía no se
        # revisa y la etiqueta se imprime sin él; si trae texto, debe cumplir.
        columna, valor = self._celda(fila, COLUMNAS_CUIDADO)
        if revisar_cuidado and columna is not None and not self._no_aplica(valor):
            revision += [{"columna": columna, **r} for r in self.revisar_cuidado(valor)]

        return revision

    @staticmethod
    def observaciones(revision: list[dict[str, Any]]) -> list[dict[str, str]]:
        """Solo lo que no cumple; si una fila tiene alguna, el lote no se genera."""
        return [{"columna": r["columna"], "mensaje": r["mensaje"]} for r in revision if not r["ok"]]

    # ---------- insumo / forro ----------

    def revisar_composicion(self, texto: str, que: str) -> list[dict[str, Any]]:
        texto = re.sub(r"^(insumos?|forro)\s*:?\s*", "", texto.strip(), flags=re.I).strip()
        piezas = self._separar_conjunto(texto)
        if len(piezas) <= 1:
            return self._revisar_fibras(piezas[0][1] if piezas else texto, que)

        # Conjunto ("Gorro: 95% algodón 5% poliamida Banda: 95% algodón 5% elastano"):
        # cada pieza se revisa por separado y cada una debe sumar 100%. La primera
        # pieza puede venir sin nombre ("100% seda Ribete: 85% poliéster, 15% algodón"):
        # es la pieza principal.
        reglas: list[dict[str, Any]] = []
        for nombre, contenido in piezas:
            nombre = nombre or "pieza principal"
            que_pieza = f"{que} de {nombre}"
            if not contenido:
                reglas.append({"regla": f"Conjunto ({nombre})", "ok": False,
                               "mensaje": f"El {que_pieza} no trae composición."})
                continue
            reglas += [{**r, "regla": f"{r['regla']} ({nombre})"} for r in self._revisar_fibras(contenido, que_pieza)]
        return reglas

    def _separar_conjunto(self, texto: str) -> list[tuple[str, str]]:
        """Divide "Pieza: composición Pieza: composición" en [(pieza, composición)].
        Sin ":" devuelve [("", texto)]."""
        segmentos = texto.split(":")
        if len(segmentos) == 1:
            return [("", texto)]
        piezas: list[tuple[str, str]] = []
        contenido, nombre = self._separar_nombre(segmentos[0])
        if contenido:
            piezas.append(("", contenido))
        for i, segmento in enumerate(segmentos[1:], start=1):
            if i == len(segmentos) - 1:
                contenido, siguiente = segmento, ""
            else:
                contenido, siguiente = self._separar_nombre(segmento)
            piezas.append((nombre, contenido.strip(" ,;\n-/|").strip()))
            nombre = siguiente
        return piezas

    def _separar_nombre(self, segmento: str) -> tuple[str, str]:
        """Separa la composición del nombre de la siguiente pieza, que va al final del
        segmento (justo antes de ":"). Regresa (composición, nombre)."""
        segmento = segmento.strip()
        ultimo = None
        for ultimo in re.finditer(r"\d+(?:[.,]\d+)?\s*%", segmento):
            pass
        if ultimo is None:  # sin porcentajes: todo es el nombre
            return "", segmento.strip(" ,;\n-/|").strip()
        cola_inicio = ultimo.end()
        cola = segmento[cola_inicio:]
        # 1) Separador explícito después del último porcentaje: "... 5% poliamida, Banda"
        sep = None
        for sep in re.finditer(r"[,;\n/|]|\s-\s", cola):
            pass
        if sep is not None:
            return segmento[:cola_inicio + sep.start()].strip(), cola[sep.end():].strip()
        # 2) "... 5% poliamida Banda": la fibra (del catálogo) va pegada al porcentaje.
        cola_norm = normalizar(cola.lstrip())
        espacios = len(cola) - len(cola.lstrip())
        mejor = 0
        for fibra in self.fibras:
            f = normalizar(fibra)
            if f and cola_norm.startswith(f) and (len(cola_norm) == len(f) or cola_norm[len(f)].isspace()):
                mejor = max(mejor, len(f))
        if mejor:
            corte = cola_inicio + espacios + mejor
            return segmento[:corte].strip(), segmento[corte:].strip()
        palabras = cola.split()
        if not palabras:
            return segmento, ""
        # 3) "poliamida 5% Banda" (formato "fibra NN%"): todo lo que sigue al % es el nombre.
        if not re.match(r"\d", segmento):
            return segmento[:cola_inicio].strip(), cola.strip()
        # 4) "5% fibra-fuera-de-catálogo Banda": la primera palabra es la fibra, el resto el nombre.
        if len(palabras) == 1:
            return segmento, ""
        nombre = " ".join(palabras[1:])
        return segmento[: segmento.rfind(palabras[1], cola_inicio)].strip(), nombre

    def _revisar_fibras(self, texto: str, que: str) -> list[dict[str, Any]]:
        partes = [p.strip() for p in re.split(r"[,;\n]+", texto) if p.strip()]
        # Si no traen separadores ("40% poliéster 60% algodón" o "poliéster 40% algodón 60%"),
        # se separan por cada porcentaje.
        partes = [s.strip() for p in partes for s in self._separar_por_porcentaje(p) if s.strip()]
        Que = que[:1].upper() + que[1:]

        fibras: list[tuple[float, str]] = []
        mal_formadas: list[str] = []
        for parte in partes:
            m = re.match(r"^(\d+(?:[.,]\d+)?)\s*%\s*(.+)$", parte)
            if m:
                fibras.append((float(m.group(1).replace(",", ".")), m.group(2).strip()))
                continue
            m = re.match(r"^(.+?)\s+(\d+(?:[.,]\d+)?)\s*%$", parte)
            if m:
                fibras.append((float(m.group(2).replace(",", ".")), m.group(1).strip()))
                continue
            mal_formadas.append(f'"{parte}"')
        en_cero = [f for p, f in fibras if p <= 0]

        reglas: list[dict[str, Any]] = []
        if not mal_formadas and not en_cero:
            reglas.append({"regla": 'Formato "NN% fibra"', "ok": True, "mensaje": f"{Que}: cada parte trae porcentaje y fibra."})
        else:
            mensaje = ""
            if mal_formadas:
                mensaje += f"En el {que}, {', '.join(mal_formadas)} no tiene la forma \"NN% fibra\". "
            if en_cero:
                mensaje += f"En el {que}, el porcentaje de {', '.join(en_cero)} debe ser mayor a 0."
            reglas.append({"regla": 'Formato "NN% fibra"', "ok": False, "mensaje": mensaje.strip()})

        if not fibras:
            return reglas

        errores = [e for e in (self._revisar_fibra(f) for _, f in fibras) if e]
        reglas.append(
            {"regla": "Fibras del catálogo", "ok": True, "mensaje": f"{Que}: todas las fibras están en el catálogo y bien escritas."}
            if not errores else
            {"regla": "Fibras del catálogo", "ok": False, "mensaje": f"En el {que}, " + " ".join(errores)}
        )

        porcentajes = [p for p, _ in fibras]
        total = sum(porcentajes)
        suma = " + ".join(formato_porcentaje(p) for p in porcentajes)
        reglas.append(
            {"regla": "Suma 100%", "ok": True, "mensaje": f"{Que}: suma 100% ({suma})."}
            if abs(total - 100.0) <= 0.01 else
            {"regla": "Suma 100%", "ok": False, "mensaje": f"El {que} suma {formato_porcentaje(total)}% ({suma}); debe sumar 100%."}
        )

        ordenadas = sorted(fibras, key=lambda f: f[0], reverse=True)  # estable: los empates conservan su orden
        if [p for p, _ in ordenadas] == porcentajes:
            lista = ", ".join(f"{formato_porcentaje(p)}%" for p in porcentajes)
            reglas.append({"regla": "Orden de predominancia", "ok": True, "mensaje": f"{Que}: va de mayor a menor ({lista})."})
        else:
            debe = ", ".join(f"{formato_porcentaje(p)}% {f}" for p, f in ordenadas)
            reglas.append({"regla": "Orden de predominancia", "ok": False, "mensaje": f"El {que} no va de mayor a menor porcentaje; debe ir: {debe}."})

        return reglas

    @staticmethod
    def _separar_por_porcentaje(parte: str) -> list[str]:
        porcentaje = r"\d+(?:[.,]\d+)?\s*%"
        if re.match(porcentaje, parte):  # "NN% fibra NN% fibra"
            return re.split(rf"\s+(?:y\s+)?(?={porcentaje})", parte, flags=re.I)
        if re.search(rf"{porcentaje}$", parte):  # "fibra NN% fibra NN%"
            return re.split(r"(?<=%)\s+(?:y\s+)?", parte, flags=re.I)
        return [parte]

    def _revisar_fibra(self, fibra: str) -> str | None:
        for correcta in self.fibras:
            if correcta.lower() == fibra.lower():
                return None
        for correcta in self.fibras:
            if normalizar(correcta) == normalizar(fibra):
                return f'"{fibra}" está mal escrita; debe ser "{correcta.lower()}".'
        return f'la fibra "{fibra}" no está en el catálogo de fibras.'

    # ---------- instrucciones de cuidado ----------

    def revisar_cuidado(self, texto: str) -> list[dict[str, Any]]:
        if self._no_aplica(texto):
            return [{"regla": "Instrucciones completas", "ok": False, "mensaje": "Faltan las instrucciones de cuidado."}]

        normalizado = normalizar(texto)

        # Lavado en seco: no requiere las demás instrucciones (temperatura,
        # blanqueo, secado ni planchado); basta con declararlo.
        # Se revisa antes de quitar las frases adicionales, porque el catálogo puede
        # incluir "Lavado en seco profesional" y se borraría del texto.
        if re.search(LAVADO_EN_SECO, normalizado):
            return [{"regla": "Instrucciones completas", "ok": True,
                     "mensaje": "Cuidado: lavado en seco (no requiere las demás instrucciones)."}]

        for adicional in self.adicionales:
            frase = normalizar(adicional)
            if not frase:
                continue
            normalizado = normalizado.replace(frase, " " * len(frase))  # conserva posiciones

        posiciones: dict[str, int] = {}
        for clave, (_, patron) in PARTES_CUIDADO.items():
            m = re.search(patron, normalizado)
            if m:
                posiciones[clave] = m.start()

        nombre = lambda clave: PARTES_CUIDADO[clave][0]
        faltan: list[str] = []
        if "lavado" not in posiciones:
            faltan.append(nombre("lavado"))
        elif re.search(r"a\s+(mano|maquina)", normalizado) and "temperatura" not in posiciones:
            faltan.append(nombre("temperatura"))
        if "blanqueo" not in posiciones:
            faltan.append(nombre("blanqueo"))
        if not any(p in posiciones for p in PARTES_SECADO):
            faltan.append("secado")
        if "planchar" not in posiciones:
            faltan.append(nombre("planchar"))

        # Solo se exige que vengan todas; el orden en que vengan no se revisa.
        return [
            {"regla": "Instrucciones completas", "ok": True, "mensaje": "Cuidado: trae lavado, temperatura, blanqueo, secado y planchado."}
            if not faltan else
            {"regla": "Instrucciones completas", "ok": False, "mensaje": "Faltan en las instrucciones de cuidado: " + ", ".join(faltan) + "."}
        ]

    # ---------- utilidades ----------

    @staticmethod
    def _celda(fila: dict[str, Any], columnas: list[str]) -> tuple[str | None, str]:
        for columna in columnas:
            for clave, valor in fila.items():
                if str(clave).strip().upper() == columna:
                    return str(clave), "" if valor is None else str(valor).strip()
        return None, ""

    @staticmethod
    def _no_aplica(valor: str) -> bool:
        return valor.strip().upper() in NO_APLICA
