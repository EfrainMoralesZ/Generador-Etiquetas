# -- SISTEMA V&C - GENERADOR DE ETIQUETAS -- #
import os
import threading
from datetime import datetime

import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except Exception:
    DND_FILES = None
    TkinterDnD = None

from armadoEtiqueta import (
    FORMATO_PDF_WORD, FORMATO_PNG, es_nom189, generar_etiquetas_desde_excel,
    previsualizar_etiquetas_desde_excel,
)
import catalogos
import configuracion
import reglas_normas
from nom004 import normalizar

APP_VERSION = "4.0.0"

# ---------- ESTILO VISUAL V&C ---------- #
STYLE = {
    "primario": "#ECD925",
    "primario_hover": "#d9c520",
    "secundario": "#282828",
    "secundario_hover": "#3d3d3d",
    "exito": "#008D53",
    "exito_suave": "#E7F6EF",
    "advertencia": "#c0392b",
    "advertencia_suave": "#FDEBEA",
    "fondo": "#F8F9FA",
    "sidebar": "#FFFFFF",
    "surface": "#FFFFFF",
    "surface_alt": "#FFF9E3",
    "borde": "#E7E7E7",
    "texto_oscuro": "#282828",
    "texto_secundario": "#6B7280",
    "texto_claro": "#ffffff",
}

FONT_TITLE = ("Segoe UI", 20, "bold")
FONT_SUBTITLE = ("Segoe UI", 15, "bold")
FONT_LABEL = ("Segoe UI", 12)
FONT_SMALL = ("Segoe UI", 11)
FONT_TINY = ("Segoe UI", 10)
FONT_EMOJI = ("Segoe UI Emoji", 16)


ctk.set_appearance_mode("light")


def _formato_tamano(num_bytes):
    tamano = float(num_bytes)
    for unidad in ("B", "KB", "MB", "GB"):
        if tamano < 1024 or unidad == "GB":
            return f"{tamano:.0f} {unidad}" if unidad == "B" else f"{tamano:.1f} {unidad}"
        tamano /= 1024
    return f"{tamano:.1f} GB"


class GenerdorEtiquetas:

    PASOS = ["Archivo cargado", "Analizando datos", "Generando etiquetas", "Finalizado"]
    NOMBRE_FORMATO = {FORMATO_PDF_WORD: "PDF y Word", FORMATO_PNG: "PNG"}

    def __init__(self):
        self.excel_path = None
        self.resultado_analisis = None
        self._json_path_actual = None
        self._archivo_generado = False
        self.estado_pasos = ["pendiente"] * 4
        self.dnd_activo = False
        self._ventana_analisis = None
        # Filas NOM-189 que el ejecutivo técnico marcó "Libre de leyendas precautorias".
        self._filas_sin_leyendas = set()
        # Cada análisis lleva un id; solo se usa el resultado del más reciente.
        self._analisis_id = 0

        self._normas_config = {}
        self._norma_seleccionada = None
        self._creando_norma = False
        self._campos_editor = []
        self._campo_editando = None
        self._orientacion_editor = configuracion.ORIENTACION_DEFECTO
        self._tab_editor = "Campos"
        self._catalogo_editor = None
        self._valor_catalogo_editando = None
        self._filtro_catalogo = ""
        self._filtro_catalogo_after_id = None

        self.root = ctk.CTk()
        self.root.title("Generador de Etiquetas")
        self.root.geometry("1180x700")
        self.root.minsize(1020, 640)
        self.root.configure(fg_color=STYLE["fondo"])

        if TkinterDnD is not None:
            try:
                TkinterDnD.require(self.root)
                self.dnd_activo = True
            except Exception:
                self.dnd_activo = False

        self._construir_interfaz()
        self.root.mainloop()

    # ---------------------------------------------------------------- #
    # Estructura general: sidebar + páginas
    # ---------------------------------------------------------------- #
    def _construir_interfaz(self):
        self._construir_sidebar()

        self.contenedor_paginas = ctk.CTkFrame(self.root, fg_color=STYLE["fondo"], corner_radius=0)
        self.contenedor_paginas.pack(side="right", fill="both", expand=True)

        self.pagina_generador = self._crear_pagina_generador(self.contenedor_paginas)
        self.pagina_configuracion = self._crear_pagina_configuracion(self.contenedor_paginas)

        self._mostrar_pagina("generador")

    def _construir_sidebar(self):
        sidebar = ctk.CTkFrame(self.root, fg_color=STYLE["sidebar"], corner_radius=0, width=230)
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)

        ctk.CTkFrame(sidebar, fg_color=STYLE["borde"], width=1).place(relx=1.0, rely=0, relheight=1, anchor="ne")

        top = ctk.CTkFrame(sidebar, fg_color="transparent")
        top.pack(fill="x", padx=20, pady=(24, 20))
        ctk.CTkLabel(
            top, text="🏷️", font=FONT_EMOJI, fg_color=STYLE["primario"],
            corner_radius=8, width=38, height=38
        ).pack(side="left", padx=(0, 10))
        ctk.CTkLabel(
            top, text="Generador de\nEtiquetas", font=("Segoe UI", 14, "bold"),
            text_color=STYLE["texto_oscuro"], justify="left"
        ).pack(side="left")

        self.btn_nav = {}
        nav_items = [
            ("generador", "🏠", "Generador"),
            ("config", "⚙️", "Configuración"),
        ]
        for clave, icono, texto in nav_items:
            btn = ctk.CTkButton(
                sidebar, text=f"  {icono}   {texto}", anchor="w", font=FONT_LABEL,
                fg_color="transparent", hover_color=STYLE["surface_alt"],
                text_color=STYLE["texto_oscuro"], corner_radius=8, height=38,
                command=lambda c=clave: self._mostrar_pagina(c)
            )
            btn.pack(fill="x", padx=14, pady=3)
            self.btn_nav[clave] = btn

        ctk.CTkFrame(sidebar, fg_color="transparent").pack(fill="both", expand=True)

        ctk.CTkLabel(
            sidebar, text=f"Versión {APP_VERSION}", font=FONT_TINY,
            text_color=STYLE["texto_secundario"]
        ).pack(pady=(0, 16))

    def _mostrar_pagina(self, clave):
        paginas = {
            "generador": self.pagina_generador,
            "config": self.pagina_configuracion,
        }
        for pagina in paginas.values():
            pagina.pack_forget()
        paginas[clave].pack(fill="both", expand=True)

        for c, btn in self.btn_nav.items():
            btn.configure(fg_color=STYLE["surface_alt"] if c == clave else "transparent")

        if clave == "config":
            self._refrescar_pagina_configuracion()

    @staticmethod
    def _limpiar_frame(frame):
        for w in frame.winfo_children():
            w.destroy()

    # ---------------------------------------------------------------- #
    # Página: Generador
    # ---------------------------------------------------------------- #
    def _crear_pagina_generador(self, master):
        pagina = ctk.CTkFrame(master, fg_color=STYLE["fondo"], corner_radius=0)

        # header = ctk.CTkFrame(pagina, fg_color="transparent")
        # header.pack(fill="x", padx=30, pady=(26, 10))
        # ctk.CTkLabel(
        #     header, text="🏷️  Generador de Etiquetas", font=FONT_TITLE,
        #     text_color=STYLE["texto_oscuro"]
        # ).pack(anchor="w")
        # ctk.CTkLabel(
        #     header, text="Convierte tu archivo Excel en etiquetas PDF de manera rápida y sencilla.",
        #     font=FONT_LABEL, text_color=STYLE["texto_secundario"]
        # ).pack(anchor="w", pady=(4, 0))

        cuerpo = ctk.CTkFrame(pagina, fg_color="transparent")
        cuerpo.pack(fill="both", expand=True, padx=30, pady=(10, 24))
        cuerpo.grid_columnconfigure(0, weight=3)
        cuerpo.grid_columnconfigure(1, weight=2)
        cuerpo.grid_rowconfigure(0, weight=1)

        centro = ctk.CTkFrame(cuerpo, fg_color="transparent")
        centro.grid(row=0, column=0, sticky="nsew", padx=(0, 20))

        self.dropzone = ctk.CTkFrame(
            centro, fg_color=STYLE["surface_alt"], corner_radius=14,
            border_width=2, border_color=STYLE["primario"]
        )
        self.dropzone.pack(fill="x", pady=(0, 16))
        self._render_dropzone_vacio()
        self._registrar_drop_target()

        stepper_card = ctk.CTkFrame(
            centro, fg_color=STYLE["surface"], corner_radius=14,
            border_width=1, border_color=STYLE["borde"]
        )
        stepper_card.pack(fill="x", pady=(0, 16))
        self._construir_stepper(stepper_card)

        # Bases de ULTA: la columna CUIDADO no se valida; se imprime tal como viene.
        self.var_bases_ulta = ctk.BooleanVar(value=False)
        opciones = ctk.CTkFrame(centro, fg_color="transparent")
        opciones.pack(fill="x", pady=(0, 12))
        self.chk_bases_ulta = ctk.CTkCheckBox(
            opciones, text="Bases de ULTA", font=("Segoe UI", 12, "bold"),
            text_color=STYLE["texto_oscuro"], variable=self.var_bases_ulta,
            fg_color=STYLE["primario"], hover_color=STYLE["primario_hover"],
            checkmark_color=STYLE["texto_oscuro"], border_color=STYLE["texto_secundario"],
            command=self._cambio_bases_ulta
        )
        self.chk_bases_ulta.pack(side="left")
        ctk.CTkLabel(
            opciones, text="  No valida la columna CUIDADO; se imprime tal como viene declarada.",
            font=FONT_TINY, text_color=STYLE["texto_secundario"]
        ).pack(side="left")

        self.btn_generar = ctk.CTkButton(
            centro, text="🚀  Generar Etiquetas", font=FONT_SUBTITLE, height=54,
            fg_color=STYLE["primario"], hover_color=STYLE["primario_hover"],
            text_color=STYLE["texto_oscuro"], corner_radius=12,
            state="disabled", command=self._elegir_formato
        )
        self.btn_generar.pack(fill="x")
        ctk.CTkLabel(
            centro, text="Elige si quieres un PDF y un Word (.docx) por etiqueta, o solo la imagen PNG de cada etiqueta.",
            font=FONT_TINY, text_color=STYLE["texto_secundario"]
        ).pack(anchor="w", pady=(6, 0))
        self.btn_analisis = ctk.CTkButton(
            centro, text="📋  Ver análisis completo", font=FONT_LABEL, height=40,
            fg_color=STYLE["surface"], hover_color=STYLE["surface_alt"],
            text_color=STYLE["texto_oscuro"], border_width=1, border_color=STYLE["borde"],
            corner_radius=10, state="disabled", command=self._abrir_analisis
        )
        self.btn_analisis.pack(fill="x", pady=(12, 0))

        actividad_card = ctk.CTkFrame(
            cuerpo, fg_color=STYLE["surface"], corner_radius=14,
            border_width=1, border_color=STYLE["borde"]
        )
        actividad_card.grid(row=0, column=1, sticky="nsew")
        ctk.CTkLabel(
            actividad_card, text="🕐  Actividad reciente", font=FONT_SUBTITLE,
            text_color=STYLE["texto_oscuro"]
        ).pack(anchor="w", padx=16, pady=(16, 8))

        self.actividad_scroll = ctk.CTkScrollableFrame(actividad_card, fg_color="transparent")
        self.actividad_scroll.pack(fill="both", expand=True, padx=10, pady=(0, 6))

        self.banner_resultado = ctk.CTkFrame(actividad_card, fg_color="transparent")
        self.banner_resultado.pack(fill="x", padx=16, pady=(0, 16))

        return pagina

    def _registrar_drop_target(self):
        if not self.dnd_activo:
            return
        self.dropzone.drop_target_register(DND_FILES)
        self.dropzone.dnd_bind("<<Drop>>", self._on_drop)

    def _render_dropzone_vacio(self):
        self._limpiar_frame(self.dropzone)
        contenido = ctk.CTkFrame(self.dropzone, fg_color="transparent")
        contenido.pack(fill="x", padx=20, pady=28)

        ctk.CTkLabel(contenido, text="📄", font=("Segoe UI Emoji", 34)).pack()

        titulo = "Arrastra tu archivo Excel aquí" if self.dnd_activo else "Selecciona tu archivo Excel"
        ctk.CTkLabel(
            contenido, text=titulo, font=("Segoe UI", 14, "bold"),
            text_color=STYLE["texto_oscuro"]
        ).pack(pady=(8, 2))

        subtitulo = "o haz clic para seleccionarlo" if self.dnd_activo else "Formatos permitidos: .xlsx, .xls"
        ctk.CTkLabel(
            contenido, text=subtitulo, font=FONT_SMALL, text_color=STYLE["texto_secundario"]
        ).pack()

        ctk.CTkButton(
            contenido, text="📁  Seleccionar archivo", font=FONT_LABEL, height=36, width=210,
            fg_color=STYLE["primario"], hover_color=STYLE["primario_hover"],
            text_color=STYLE["texto_oscuro"], corner_radius=8,
            command=self.seleccionar_excel
        ).pack(pady=(14, 0))

    def _render_dropzone_archivo(self, ruta):
        self._limpiar_frame(self.dropzone)
        fila = ctk.CTkFrame(self.dropzone, fg_color="transparent")
        fila.pack(fill="x", padx=18, pady=18)

        ctk.CTkLabel(fila, text="📊", font=("Segoe UI Emoji", 26)).pack(side="left", padx=(0, 12))

        info = ctk.CTkFrame(fila, fg_color="transparent")
        info.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(
            info, text=os.path.basename(ruta), font=("Segoe UI", 13, "bold"),
            text_color=STYLE["texto_oscuro"], anchor="w"
        ).pack(fill="x")

        try:
            tamano = _formato_tamano(os.path.getsize(ruta))
        except OSError:
            tamano = "—"
        self.lbl_info_archivo = ctk.CTkLabel(
            info, text=tamano, font=FONT_TINY, text_color=STYLE["texto_secundario"], anchor="w"
        )
        self.lbl_info_archivo.pack(fill="x")

        ctk.CTkButton(
            fila, text="✕", width=32, height=32, font=FONT_LABEL,
            fg_color="transparent", hover_color=STYLE["advertencia_suave"],
            text_color=STYLE["texto_secundario"], corner_radius=8,
            command=self._quitar_archivo
        ).pack(side="right")

    def _construir_stepper(self, master):
        contenedor = ctk.CTkFrame(master, fg_color="transparent")
        contenedor.pack(fill="x", padx=18, pady=18)

        fila_pasos = ctk.CTkFrame(contenedor, fg_color="transparent")
        fila_pasos.pack(fill="x")

        self.paso_widgets = []
        for i, nombre in enumerate(self.PASOS):
            columna = ctk.CTkFrame(fila_pasos, fg_color="transparent", width=1, height=1)
            columna.grid(row=0, column=i * 2, sticky="n")
            fila_pasos.grid_columnconfigure(i * 2, weight=1)

            circulo = ctk.CTkLabel(
                columna, text=str(i + 1), width=32, height=32, corner_radius=16,
                fg_color=STYLE["borde"], text_color=STYLE["texto_secundario"],
                font=("Segoe UI", 13, "bold")
            )
            circulo.pack()
            titulo = ctk.CTkLabel(columna, text=nombre, font=FONT_SMALL, text_color=STYLE["texto_oscuro"])
            titulo.pack(pady=(6, 0))
            estado = ctk.CTkLabel(columna, text="Pendiente", font=FONT_TINY, text_color=STYLE["texto_secundario"])
            estado.pack()

            widgets = {"circulo": circulo, "titulo": titulo, "estado": estado}

            if i < len(self.PASOS) - 1:
                linea = ctk.CTkFrame(fila_pasos, fg_color=STYLE["borde"], width=1, height=2)
                linea.grid(row=0, column=i * 2 + 1, sticky="ew", pady=(15, 0))
                fila_pasos.grid_columnconfigure(i * 2 + 1, weight=2)
                widgets["linea_siguiente"] = linea

            self.paso_widgets.append(widgets)

        self.progress = ctk.CTkProgressBar(contenedor, fg_color=STYLE["borde"], progress_color=STYLE["primario"])
        self.progress.set(0)
        self.progress.pack(fill="x", pady=(18, 4))

        self.lbl_progreso = ctk.CTkLabel(contenedor, text="", font=FONT_TINY, text_color=STYLE["texto_secundario"])
        self.lbl_progreso.pack(anchor="e")

    def _actualizar_stepper(self):
        for i, widgets in enumerate(self.paso_widgets):
            estado = self.estado_pasos[i]
            if estado == "completado":
                widgets["circulo"].configure(text="✓", fg_color=STYLE["exito"], text_color=STYLE["texto_claro"])
                widgets["estado"].configure(text="Completado", text_color=STYLE["exito"])
            elif estado == "progreso":
                widgets["circulo"].configure(text=str(i + 1), fg_color=STYLE["primario"], text_color=STYLE["texto_oscuro"])
                widgets["estado"].configure(text="En progreso", text_color=STYLE["texto_oscuro"])
            else:
                widgets["circulo"].configure(text=str(i + 1), fg_color=STYLE["borde"], text_color=STYLE["texto_secundario"])
                widgets["estado"].configure(text="Pendiente", text_color=STYLE["texto_secundario"])

            if "linea_siguiente" in widgets:
                color = STYLE["exito"] if estado == "completado" else STYLE["borde"]
                widgets["linea_siguiente"].configure(fg_color=color)

    def _agregar_actividad(self, icono, titulo, subtitulo=""):
        fila = ctk.CTkFrame(self.actividad_scroll, fg_color="transparent")
        fila.pack(fill="x", pady=6)

        hora = datetime.now().strftime("%H:%M")
        ctk.CTkLabel(fila, text=icono, font=FONT_EMOJI, width=26).pack(side="left", anchor="n")

        info = ctk.CTkFrame(fila, fg_color="transparent")
        info.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(
            info, text=f"{hora}   {titulo}", font=("Segoe UI", 11, "bold"),
            text_color=STYLE["texto_oscuro"], anchor="w", justify="left", wraplength=210
        ).pack(fill="x")
        if subtitulo:
            ctk.CTkLabel(
                info, text=subtitulo, font=FONT_TINY, text_color=STYLE["texto_secundario"],
                anchor="w", justify="left", wraplength=210
            ).pack(fill="x")

        self.root.update_idletasks()
        try:
            self.actividad_scroll._parent_canvas.yview_moveto(1.0)
        except Exception:
            pass

    # ---------------------------------------------------------------- #
    # Flujo: carga -> análisis -> generación
    # ---------------------------------------------------------------- #
    def seleccionar_excel(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar archivo Excel",
            filetypes=[("Archivos Excel", "*.xlsx *.xls")]
        )
        if ruta:
            self._cargar_archivo(ruta)

    def _on_drop(self, event):
        rutas = self.root.tk.splitlist(event.data)
        for ruta in rutas:
            if ruta.lower().endswith((".xlsx", ".xls")):
                self._cargar_archivo(ruta)
                return
        messagebox.showwarning("Archivo no válido", "Arrastra un archivo Excel (.xlsx o .xls).")

    def _limpiar_json_abandonado(self):
        """Si el archivo cargado hasta ahora nunca llegó a generarse, borra
        el .json que se guardó en data/etiquetas al analizarlo (se guarda
        desde la subida para poder inspeccionarlo, pero no debe quedar
        huérfano si el usuario nunca le da a 'Generar Etiquetas')."""
        if self._json_path_actual and not self._archivo_generado:
            try:
                if os.path.exists(self._json_path_actual):
                    os.remove(self._json_path_actual)
            except OSError:
                pass
        self._json_path_actual = None
        self._archivo_generado = False

    def _cambio_bases_ulta(self):
        """Al marcar/desmarcar "Bases de ULTA" se vuelve a analizar el archivo
        cargado, porque cambia si se revisa o no la columna CUIDADO."""
        if self.excel_path:
            self._cargar_archivo(self.excel_path, conservar_sin_leyendas=True)

    def _cargar_archivo(self, ruta, conservar_sin_leyendas=False):
        self._limpiar_json_abandonado()

        self.excel_path = ruta
        self.resultado_analisis = None
        if not conservar_sin_leyendas:
            self._filas_sin_leyendas = set()
        self._render_dropzone_archivo(ruta)
        self.btn_generar.configure(state="disabled")
        self.btn_analisis.configure(state="disabled")
        self._cerrar_analisis()

        self.estado_pasos = ["completado", "progreso", "pendiente", "pendiente"]
        self._actualizar_stepper()
        self.progress.set(0)
        self.lbl_progreso.configure(text="")
        self._limpiar_frame(self.banner_resultado)
        self._limpiar_frame(self.actividad_scroll)

        self._agregar_actividad("📥", "Archivo cargado", os.path.basename(ruta))
        bases_ulta = self.var_bases_ulta.get()
        self._agregar_actividad(
            "🔍", "Analizando datos",
            "Validando información y aplicando reglas"
            + (" (bases de ULTA: sin validar CUIDADO)" if bases_ulta else "")
        )

        self._analisis_id += 1
        hilo = threading.Thread(
            target=self._analizar_en_hilo, args=(ruta, bases_ulta, self._analisis_id), daemon=True
        )
        hilo.start()

    def _quitar_archivo(self):
        self._limpiar_json_abandonado()
        self._analisis_id += 1  # descarta un análisis que siga en curso

        self.excel_path = None
        self.resultado_analisis = None
        self._filas_sin_leyendas = set()
        self.estado_pasos = ["pendiente"] * 4
        self._actualizar_stepper()
        self.progress.set(0)
        self.lbl_progreso.configure(text="")
        self.btn_generar.configure(state="disabled")
        self.btn_analisis.configure(state="disabled")
        self._cerrar_analisis()
        self._render_dropzone_vacio()
        self._registrar_drop_target()

    def _analizar_en_hilo(self, ruta, bases_ulta, analisis_id):
        # Si el usuario cambia la casilla de ULTA (o el archivo) mientras se
        # analiza, solo cuenta el análisis más reciente.
        def entregar(funcion, valor):
            if analisis_id == self._analisis_id:
                funcion(valor)
        try:
            resultado = previsualizar_etiquetas_desde_excel(ruta, bases_ulta=bases_ulta)
            resultado["bases_ulta"] = bases_ulta
            self.root.after(0, entregar, self._analisis_completado, resultado)
        except Exception as e:
            self.root.after(0, entregar, self._analisis_fallido, str(e))

    def _analisis_completado(self, resultado):
        self.resultado_analisis = resultado
        self._json_path_actual = resultado.get("json_path")
        self._archivo_generado = False
        self.estado_pasos[1] = "completado"
        self._actualizar_stepper()
        self.btn_analisis.configure(state="normal")

        if hasattr(self, "lbl_info_archivo"):
            self.lbl_info_archivo.configure(
                text=f"{resultado['listas']} de {resultado['total_filas']} filas listas"
                     + self._texto_omitidas(resultado)
            )

        filas_sin_codigo = resultado.get("filas_sin_codigo_formato") or []
        if filas_sin_codigo:
            self.btn_generar.configure(state="disabled")
            filas_txt = ", ".join(str(f) for f in filas_sin_codigo[:15])
            extra = "…" if len(filas_sin_codigo) > 15 else ""
            self._agregar_actividad(
                "❌", "Falta la columna 'CODIGO FORMATO'",
                f"Falta en {len(filas_sin_codigo)} fila(s): {filas_txt}{extra}"
            )
            messagebox.showerror(
                "Falta la columna 'CODIGO FORMATO'",
                f"Falta un valor en la columna 'CODIGO FORMATO' en {len(filas_sin_codigo)} "
                f"fila(s): {filas_txt}{extra}\n\n"
                "Esa columna es indispensable para saber qué norma y qué armado le corresponde "
                "a cada etiqueta, así que hay que completarla en todas las filas antes de poder "
                "generar el lote."
            )
        elif resultado.get("filas_con_observaciones"):
            self._mostrar_observaciones(resultado)
        elif resultado["listas"] > 0:
            self.btn_generar.configure(state="normal")
            self._agregar_actividad(
                "✅", "Datos analizados",
                f"{resultado['listas']} de {resultado['total_filas']} filas listas para generar etiqueta"
                + self._texto_omitidas(resultado)
            )
        else:
            self.btn_generar.configure(state="disabled")
            self._agregar_actividad(
                "⚠️", "Sin filas válidas",
                "Ninguna fila coincide con una norma configurada"
            )

    def _mostrar_observaciones(self, resultado):
        """Bloquea el lote y muestra por fila las reglas de la norma (✓ cumple,
        ! no cumple) para que el usuario corrija el Excel y lo vuelva a subir."""
        self.btn_generar.configure(state="disabled")
        filas_obs = resultado["filas_con_observaciones"]
        por_fila = {d["fila"]: d for d in resultado["detalle"]}

        self._agregar_actividad(
            "❌", "No cumple la norma",
            f"{len(filas_obs)} fila(s) con observaciones; corrige el Excel y vuelve a subirlo"
        )
        # Solo las primeras en el panel: con miles de filas crear un widget por
        # cada una congela la app. El detalle completo está en la ventana de análisis.
        for fila, _ in filas_obs[:self.MAX_OBSERVACIONES_ACTIVIDAD]:
            item = por_fila.get(fila, {})
            lineas = [
                f"{'✓' if r['ok'] else '!'} {r['columna']}: {r['mensaje']}"
                for r in item.get("revision", [])
            ]
            self._agregar_actividad("⚠️", f"Fila {fila} · EAN {item.get('ean') or '—'}", "\n".join(lineas))
        restantes = len(filas_obs) - self.MAX_OBSERVACIONES_ACTIVIDAD
        if restantes > 0:
            self._agregar_actividad(
                "📋", f"Y {restantes} fila(s) más con observaciones",
                "Revísalas en la ventana de análisis (filtro \"Con observaciones\")"
            )

        self._abrir_analisis(filtro="Con observaciones")

    # ---------------------------------------------------------------- #
    # Ventana de análisis completo (todas las filas del Excel)
    # ---------------------------------------------------------------- #
    FILTROS_ANALISIS = ("Todas", "Con observaciones", "Cumplen")
    # Filas por página en la ventana de análisis y filas con observaciones que
    # se listan en el panel de actividad; más allá de eso Tk se vuelve lento.
    FILAS_POR_PAGINA_ANALISIS = 200
    MAX_OBSERVACIONES_ACTIVIDAD = 20

    @staticmethod
    def _texto_omitidas(resultado):
        """Aclaración de las filas SIN NORMA, que no llevan etiqueta."""
        omitidas = resultado.get("omitidas")
        return f" · {omitidas} sin norma (no se generan)" if omitidas else ""

    @staticmethod
    def _estado_fila(item):
        if item.get("omitida"):
            return "omitida"
        if item.get("error"):
            return "error"
        if item.get("observaciones"):
            return "observaciones"
        return "ok"

    def _cerrar_analisis(self):
        if self._ventana_analisis is not None and self._ventana_analisis.winfo_exists():
            self._ventana_analisis.destroy()
        self._ventana_analisis = None

    def _abrir_analisis(self, filtro="Todas"):
        resultado = self.resultado_analisis
        if not resultado:
            return
        self._cerrar_analisis()

        detalle = resultado["detalle"]
        estados = [self._estado_fila(d) for d in detalle]
        n_obs, n_err = estados.count("observaciones"), estados.count("error")
        nombre_archivo = os.path.basename(self.excel_path or "")

        ventana = ctk.CTkToplevel(self.root)
        self._ventana_analisis = ventana
        ventana.title(f"Análisis · {nombre_archivo}")
        ventana.geometry("980x720")
        ventana.minsize(720, 480)
        ventana.configure(fg_color=STYLE["fondo"])
        ventana.transient(self.root)

        encabezado = ctk.CTkFrame(ventana, fg_color="transparent")
        encabezado.pack(fill="x", padx=20, pady=(18, 6))
        ctk.CTkLabel(
            encabezado, text=f"📋  Análisis · {nombre_archivo}",
            font=FONT_SUBTITLE, text_color=STYLE["texto_oscuro"]
        ).pack(anchor="w")
        ctk.CTkLabel(
            encabezado,
            text=f"{len(detalle)} filas · {estados.count('ok')} cumplen · {n_obs} con observaciones"
                 f" · {n_err} con error" + self._texto_omitidas(resultado),
            font=FONT_SMALL, text_color=STYLE["texto_secundario"]
        ).pack(anchor="w", pady=(2, 0))

        if n_obs or resultado.get("filas_sin_codigo_formato"):
            aviso = ctk.CTkFrame(ventana, fg_color=STYLE["advertencia_suave"], corner_radius=8)
            aviso.pack(fill="x", padx=20, pady=(6, 4))
            ctk.CTkLabel(
                aviso, text="No se generará ninguna etiqueta del lote hasta corregir el Excel y volver a subirlo.",
                font=FONT_SMALL, text_color=STYLE["advertencia"], anchor="w"
            ).pack(fill="x", padx=12, pady=8)

        controles = ctk.CTkFrame(ventana, fg_color="transparent")
        controles.pack(fill="x", padx=20, pady=(8, 8))
        busqueda = ctk.CTkEntry(
            controles, placeholder_text="🔎  Buscar por fila, EAN, descripción o texto",
            font=FONT_SMALL, height=34
        )
        busqueda.pack(side="left", fill="x", expand=True, padx=(0, 12))
        filtro_var = ctk.StringVar(value=filtro)
        ctk.CTkSegmentedButton(
            controles, values=list(self.FILTROS_ANALISIS), variable=filtro_var, font=FONT_SMALL,
            selected_color=STYLE["primario"], selected_hover_color=STYLE["primario_hover"],
            text_color=STYLE["texto_oscuro"], unselected_color=STYLE["surface"],
            command=lambda _valor: renderizar()
        ).pack(side="right")

        # Filtro por norma: un mismo Excel puede traer filas de varias normas.
        normas_fila = [d.get("norma") or d.get("codigo_formato") or "Sin norma" for d in detalle]
        TODAS_NORMAS = "Todas las normas"
        norma_var = ctk.StringVar(value=TODAS_NORMAS)
        normas_unicas = sorted(set(normas_fila))
        if len(normas_unicas) > 1:
            conteo_normas = {n: normas_fila.count(n) for n in normas_unicas}
            opciones_norma = {f"{n} ({conteo_normas[n]})": n for n in normas_unicas}
            ctk.CTkOptionMenu(
                controles, values=[TODAS_NORMAS, *opciones_norma], font=FONT_SMALL,
                dropdown_font=FONT_SMALL, height=34, fg_color=STYLE["surface"],
                button_color=STYLE["primario"], button_hover_color=STYLE["primario_hover"],
                text_color=STYLE["texto_oscuro"],
                command=lambda valor: (norma_var.set(opciones_norma.get(valor, TODAS_NORMAS)), renderizar())
            ).pack(side="right", padx=(0, 12))

        caja = ctk.CTkFrame(
            ventana, fg_color=STYLE["surface"], corner_radius=10, border_width=1, border_color=STYLE["borde"]
        )
        caja.pack(fill="both", expand=True, padx=20, pady=(0, 8))
        # Un Text (y no un widget por fila) para que cientos de filas abran al instante.
        texto = tk.Text(
            caja, wrap="word", font=("Segoe UI", 11), bg=STYLE["surface"], fg=STYLE["texto_oscuro"],
            relief="flat", borderwidth=0, highlightthickness=0, padx=14, pady=10, cursor="arrow"
        )
        barra = ctk.CTkScrollbar(caja, command=texto.yview)
        texto.configure(yscrollcommand=barra.set)
        barra.pack(side="right", fill="y", padx=(0, 4), pady=4)
        texto.pack(side="left", fill="both", expand=True, padx=(2, 0), pady=2)

        texto.tag_configure("titulo", font=("Segoe UI", 12, "bold"), spacing1=10)
        texto.tag_configure("norma", font=("Segoe UI", 10), foreground=STYLE["texto_secundario"])
        texto.tag_configure("ok", foreground=STYLE["exito"])
        texto.tag_configure("mal", foreground=STYLE["advertencia"])
        texto.tag_configure("sec", font=("Segoe UI", 10), foreground=STYLE["texto_secundario"])
        texto.tag_configure("campo", font=("Segoe UI", 10, "bold"), foreground=STYLE["texto_secundario"],
                            lmargin1=14, lmargin2=14)
        texto.tag_configure("valor", font=("Segoe UI", 10), lmargin1=28, lmargin2=28)
        texto.tag_configure("separador", foreground=STYLE["borde"])

        pie = ctk.CTkFrame(ventana, fg_color="transparent")
        pie.pack(fill="x", padx=20, pady=(0, 16))
        lbl_conteo = ctk.CTkLabel(pie, text="", font=FONT_TINY, text_color=STYLE["texto_secundario"])
        lbl_conteo.pack(side="left")
        ctk.CTkButton(
            pie, text="Cerrar", font=FONT_SMALL, height=34,
            fg_color=STYLE["surface"], hover_color=STYLE["surface_alt"],
            text_color=STYLE["texto_oscuro"], border_width=1, border_color=STYLE["borde"],
            corner_radius=6, command=ventana.destroy
        ).pack(side="right")

        # Paginación: escribir miles de filas de golpe en el Text congela la ventana.
        estilo_pagina = dict(
            font=FONT_SMALL, height=34, width=40, fg_color=STYLE["surface"], hover_color=STYLE["surface_alt"],
            text_color=STYLE["texto_oscuro"], border_width=1, border_color=STYLE["borde"], corner_radius=6,
        )
        paginacion = ctk.CTkFrame(pie, fg_color="transparent")
        paginacion.pack(side="right", padx=(0, 16))
        btn_anterior = ctk.CTkButton(paginacion, text="◀", command=lambda: cambiar_pagina(-1), **estilo_pagina)
        btn_anterior.pack(side="left")
        lbl_pagina = ctk.CTkLabel(paginacion, text="", font=FONT_SMALL, text_color=STYLE["texto_secundario"])
        lbl_pagina.pack(side="left", padx=10)
        btn_siguiente = ctk.CTkButton(paginacion, text="▶", command=lambda: cambiar_pagina(1), **estilo_pagina)
        btn_siguiente.pack(side="left")
        pagina = {"actual": 0}
        casillas = []  # checkboxes NOM-189 incrustados en el Text de la página actual

        # Texto en el que se busca cada fila (se arma una sola vez).
        buscables = [
            normalizar(" ".join([
                str(d["fila"]), d.get("ean") or "", d.get("marca") or "", d.get("descripcion") or "",
                d.get("norma") or "", d.get("error") or "",
                *(r["mensaje"] for r in d.get("revision", [])),
            ]))
            for d in detalle
        ]
        etiquetas_estado = {
            "ok": ("✓ Cumple", "ok"),
            "observaciones": ("! Con observaciones", "mal"),
            "error": ("✕ Error", "mal"),
            "omitida": ("— No se genera etiqueta", "sec"),
        }

        def renderizar(reiniciar_pagina=True):
            consulta = normalizar(busqueda.get().strip())
            filtro_actual = filtro_var.get()
            norma_actual = norma_var.get()
            coincidencias = []
            for d, estado, buscable, norma in zip(detalle, estados, buscables, normas_fila):
                if norma_actual != TODAS_NORMAS and norma != norma_actual:
                    continue
                if filtro_actual == "Con observaciones" and estado in ("ok", "omitida"):
                    continue
                if filtro_actual == "Cumplen" and estado != "ok":
                    continue
                if consulta and consulta not in buscable:
                    continue
                coincidencias.append((d, estado))

            por_pagina = self.FILAS_POR_PAGINA_ANALISIS
            total_paginas = max(1, -(-len(coincidencias) // por_pagina))
            if reiniciar_pagina:
                pagina["actual"] = 0
            pagina["actual"] = min(pagina["actual"], total_paginas - 1)
            inicio = pagina["actual"] * por_pagina
            visibles = coincidencias[inicio:inicio + por_pagina]

            texto.configure(state="normal")
            for casilla in casillas:
                casilla.destroy()
            casillas.clear()
            texto.delete("1.0", "end")
            for d, estado in visibles:
                etiqueta, tag = etiquetas_estado[estado]
                texto.insert("end", f"Fila {d['fila']} · EAN {d.get('ean') or '—'}   ", "titulo")
                texto.insert("end", etiqueta + "\n", ("titulo", tag))
                texto.insert("end", d.get("norma") or d.get("codigo_formato") or "Sin norma", "norma")
                if d.get("descripcion"):
                    texto.insert("end", f"  ·  {d['descripcion']}", "norma")
                texto.insert("end", "\n")
                sin_leyendas = d["fila"] in self._filas_sin_leyendas
                if es_nom189(d.get("norma")) and not d.get("error"):
                    # NOM-189: no hay catálogo de qué productos llevan leyendas,
                    # así que el ejecutivo técnico lo evalúa a mano.
                    casilla = ctk.CTkCheckBox(
                        texto, text="Libre de leyendas precautorias (la etiqueta se imprime sin LEYENDAS)",
                        font=FONT_SMALL, text_color=STYLE["texto_oscuro"], bg_color=STYLE["surface"],
                        fg_color=STYLE["primario"], hover_color=STYLE["primario_hover"],
                        checkmark_color=STYLE["texto_oscuro"], checkbox_width=18, checkbox_height=18,
                        command=lambda fila=d["fila"]: marcar_sin_leyendas(fila),
                    )
                    if sin_leyendas:
                        casilla.select()
                    casillas.append(casilla)
                    texto.window_create("end", window=casilla, padx=2, pady=4)
                    texto.insert("end", "\n")
                else:
                    sin_leyendas = False
                if d.get("error"):
                    texto.insert("end", f"✕ {d['error']}\n", "mal")
                for r in d.get("revision", []):
                    texto.insert(
                        "end", f"{'✓' if r['ok'] else '!'} {r['columna']}: {r['mensaje']}\n",
                        "ok" if r["ok"] else "mal"
                    )
                if d.get("campos_texto"):
                    texto.insert("end", "En la etiqueta:\n", "sec")
                    for campo, valor in d["campos_texto"]:
                        if sin_leyendas and campo.strip().upper() == "LEYENDAS":
                            continue
                        texto.insert("end", f"{campo}\n", "campo")
                        texto.insert("end", f"{valor}\n", "valor")
                texto.insert("end", "─" * 60 + "\n", "separador")
            if not coincidencias:
                texto.insert("end", "No hay filas que coincidan con la búsqueda o el filtro.", "sec")
            texto.configure(state="disabled")
            texto.yview_moveto(0)

            if len(coincidencias) > por_pagina:
                lbl_conteo.configure(
                    text=f"Mostrando {inicio + 1}–{inicio + len(visibles)} de {len(coincidencias)} filas "
                         f"({len(detalle)} en total)"
                )
            else:
                lbl_conteo.configure(text=f"Mostrando {len(coincidencias)} de {len(detalle)} filas")
            lbl_pagina.configure(text=f"Página {pagina['actual'] + 1} de {total_paginas}")
            btn_anterior.configure(state="normal" if pagina["actual"] > 0 else "disabled")
            btn_siguiente.configure(state="normal" if pagina["actual"] < total_paginas - 1 else "disabled")

        def cambiar_pagina(delta):
            pagina["actual"] = max(0, pagina["actual"] + delta)
            renderizar(reiniciar_pagina=False)

        def marcar_sin_leyendas(fila):
            self._filas_sin_leyendas ^= {fila}
            # Se redibuja la página para quitar/mostrar LEYENDAS en "En la
            # etiqueta", sin perder la posición del scroll.
            posicion = texto.yview()[0]
            renderizar(reiniciar_pagina=False)
            texto.yview_moveto(posicion)

        pendiente = {"id": None}

        def al_escribir(_evento=None):
            if pendiente["id"]:
                ventana.after_cancel(pendiente["id"])
            pendiente["id"] = ventana.after(250, renderizar)

        busqueda.bind("<KeyRelease>", al_escribir)
        renderizar()
        ventana.after(100, ventana.lift)

    def _analisis_fallido(self, mensaje):
        self.estado_pasos[1] = "pendiente"
        self._actualizar_stepper()
        self._agregar_actividad("❌", "Error al analizar", mensaje)
        messagebox.showerror("Error", mensaje)

    def _elegir_formato(self):
        """Ventana para elegir qué generar: PDF y Word, o solo PNG de las etiquetas."""
        if not self.excel_path or not self.resultado_analisis:
            return

        ventana = ctk.CTkToplevel(self.root)
        ventana.title("Generar etiquetas")
        ventana.resizable(False, False)
        ventana.configure(fg_color=STYLE["fondo"])
        ventana.transient(self.root)

        ctk.CTkLabel(
            ventana, text="¿Qué quieres generar?", font=FONT_SUBTITLE,
            text_color=STYLE["texto_oscuro"]
        ).pack(anchor="w", padx=24, pady=(20, 4))
        ctk.CTkLabel(
            ventana, text=f"{self.resultado_analisis['listas']} etiqueta(s) listas para generar.",
            font=FONT_SMALL, text_color=STYLE["texto_secundario"]
        ).pack(anchor="w", padx=24, pady=(0, 12))

        def elegir(formato):
            ventana.grab_release()
            ventana.destroy()
            self.generar(formato)

        opciones = [
            (FORMATO_PDF_WORD, "📄  PDF y Word",
             "Hoja membretada en PDF y en Word (.docx) por cada etiqueta."),
            (FORMATO_PNG, "🖼️  Solo PNG",
             "Únicamente la imagen de cada etiqueta (.png, 300 dpi), sin membrete."),
        ]
        for formato, titulo, descripcion in opciones:
            tarjeta = ctk.CTkFrame(
                ventana, fg_color=STYLE["surface"], corner_radius=12,
                border_width=1, border_color=STYLE["borde"]
            )
            tarjeta.pack(fill="x", padx=24, pady=6)
            ctk.CTkButton(
                tarjeta, text=titulo, font=FONT_SUBTITLE, height=44, anchor="w",
                fg_color=STYLE["primario"], hover_color=STYLE["primario_hover"],
                text_color=STYLE["texto_oscuro"], corner_radius=10,
                command=lambda f=formato: elegir(f)
            ).pack(fill="x", padx=12, pady=(12, 4))
            ctk.CTkLabel(
                tarjeta, text=descripcion, font=FONT_TINY, text_color=STYLE["texto_secundario"],
                anchor="w", justify="left"
            ).pack(fill="x", padx=14, pady=(0, 10))

        ctk.CTkButton(
            ventana, text="Cancelar", font=FONT_LABEL, height=36,
            fg_color=STYLE["surface"], hover_color=STYLE["surface_alt"],
            text_color=STYLE["texto_oscuro"], border_width=1, border_color=STYLE["borde"],
            corner_radius=10, command=ventana.destroy
        ).pack(fill="x", padx=24, pady=(10, 20))

        # Centrada sobre la ventana principal y modal.
        ventana.update_idletasks()
        ancho, alto = 420, ventana.winfo_reqheight()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - ancho) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - alto) // 2
        ventana.geometry(f"{ancho}x{alto}+{x}+{y}")
        ventana.after(10, ventana.grab_set)

    def generar(self, formato=FORMATO_PDF_WORD):
        if not self.excel_path or not self.resultado_analisis:
            return

        carpeta_padre = filedialog.askdirectory(title="Selecciona dónde crear la carpeta de etiquetas")
        if not carpeta_padre:
            return

        nombre_excel = os.path.splitext(os.path.basename(self.excel_path))[0]
        marca_tiempo = datetime.now().strftime("%Y%m%d_%H%M%S")
        carpeta_salida = os.path.join(carpeta_padre, f"Etiquetas_{nombre_excel}_{marca_tiempo}")

        self.btn_generar.configure(state="disabled")
        self.chk_bases_ulta.configure(state="disabled")
        self.estado_pasos[2] = "progreso"
        self._actualizar_stepper()
        self.progress.set(0)
        self.lbl_progreso.configure(text="0%")
        self._limpiar_frame(self.banner_resultado)

        total = (self.resultado_analisis["total_filas"] - self.resultado_analisis.get("omitidas", 0)) or 1
        self._contador_generadas = 0
        ultimo_pct = {"valor": -1}

        self._agregar_actividad(
            "🖨️", f"Generando {self.NOMBRE_FORMATO[formato]}", "Creando etiquetas… esto puede tardar unos segundos"
        )

        def on_log(mensaje):
            if mensaje.startswith("Fila "):
                self._contador_generadas += 1
                pct = min(self._contador_generadas / total, 1.0)
                # Solo cuando cambia el porcentaje entero: con miles de filas,
                # un after() por fila satura la cola de eventos de Tk.
                if int(pct * 100) != ultimo_pct["valor"]:
                    ultimo_pct["valor"] = int(pct * 100)
                    self.root.after(0, self._actualizar_progreso, pct)

        hilo = threading.Thread(
            target=self._generar_en_hilo,
            args=(self.excel_path, carpeta_salida, on_log, set(self._filas_sin_leyendas), formato,
                  self.resultado_analisis.get("bases_ulta", False)),
            daemon=True
        )
        hilo.start()

    def _actualizar_progreso(self, pct):
        self.progress.set(pct)
        self.lbl_progreso.configure(text=f"{int(pct * 100)}%")

    def _generar_en_hilo(self, excel_path, carpeta_salida, on_log, filas_sin_leyendas, formato, bases_ulta):
        try:
            resultado = generar_etiquetas_desde_excel(
                excel_path, carpeta_salida, log_callback=on_log, filas_sin_leyendas=filas_sin_leyendas,
                formato=formato, bases_ulta=bases_ulta,
            )
            self.root.after(0, self._generacion_completada, resultado)
        except Exception as e:
            self.root.after(0, self._generacion_fallida, str(e))

    def _generacion_completada(self, resultado):
        self._archivo_generado = True
        self.estado_pasos[2] = "completado"
        self.estado_pasos[3] = "completado"
        self._actualizar_stepper()
        self.progress.set(1.0)
        self.lbl_progreso.configure(text="100%")
        self.btn_generar.configure(state="normal")
        self.chk_bases_ulta.configure(state="normal")

        self._agregar_actividad(
            "📦", f"{self.NOMBRE_FORMATO.get(resultado.get('formato'), 'Archivos')} generados",
            f"{resultado['generadas']} de {resultado['total_filas']} etiquetas generadas"
            + self._texto_omitidas(resultado)
        )

        if resultado["errores"]:
            extra = "…" if len(resultado["errores"]) > 3 else ""
            self._agregar_actividad(
                "⚠️", f"{len(resultado['errores'])} fila(s) con problemas",
                "; ".join(resultado["errores"][:3]) + extra
            )

        self._mostrar_banner_resultado(True, resultado)

        try:
            os.startfile(resultado["output_dir"])
        except Exception:
            pass

    def _generacion_fallida(self, mensaje):
        self.estado_pasos[2] = "pendiente"
        self._actualizar_stepper()
        self.btn_generar.configure(state="normal")
        self.chk_bases_ulta.configure(state="normal")
        self._agregar_actividad("❌", "Error al generar", mensaje)
        self._mostrar_banner_resultado(False, {"mensaje": mensaje})
        messagebox.showerror("Error", mensaje)

    def _mostrar_banner_resultado(self, exito, resultado):
        self._limpiar_frame(self.banner_resultado)
        color_fondo = STYLE["exito_suave"] if exito else STYLE["advertencia_suave"]
        color_texto = STYLE["exito"] if exito else STYLE["advertencia"]

        card = ctk.CTkFrame(self.banner_resultado, fg_color=color_fondo, corner_radius=10)
        card.pack(fill="x")

        titulo = "✅ Proceso completado" if exito else "❌ Proceso con errores"
        subtitulo = (
            "Tu archivo de etiquetas ha sido generado exitosamente."
            if exito else resultado.get("mensaje", "")
        )
        ctk.CTkLabel(
            card, text=titulo, font=("Segoe UI", 12, "bold"), text_color=color_texto, anchor="w"
        ).pack(fill="x", padx=12, pady=(10, 0))
        ctk.CTkLabel(
            card, text=subtitulo, font=FONT_TINY, text_color=color_texto, anchor="w",
            justify="left", wraplength=230
        ).pack(fill="x", padx=12, pady=(2, 10))

    # ---------------------------------------------------------------- #
    # Página: Configuración de normas
    # ---------------------------------------------------------------- #
    def _crear_pagina_configuracion(self, master):
        pagina = ctk.CTkFrame(master, fg_color=STYLE["fondo"], corner_radius=0)

        header = ctk.CTkFrame(pagina, fg_color="transparent")
        header.pack(fill="x", padx=30, pady=(26, 10))
        ctk.CTkLabel(
            header, text="⚙️  Configuración de normas", font=FONT_TITLE, text_color=STYLE["texto_oscuro"]
        ).pack(anchor="w")
        ctk.CTkLabel(
            header, text="Administra los campos, las reglas y los catálogos de cada norma.",
            font=FONT_LABEL, text_color=STYLE["texto_secundario"]
        ).pack(anchor="w", pady=(4, 0))

        cuerpo = ctk.CTkFrame(pagina, fg_color="transparent")
        cuerpo.pack(fill="both", expand=True, padx=30, pady=(10, 24))
        # "uniform" fija la proporción 2:3 sin importar lo que pida cada lado; sin
        # él la pestaña Catálogos (con muchos botones) ensancha el editor y
        # encoge la lista de normas.
        cuerpo.grid_columnconfigure(0, weight=2, uniform="configuracion")
        cuerpo.grid_columnconfigure(1, weight=3, uniform="configuracion")
        cuerpo.grid_rowconfigure(0, weight=1)

        lista_card = ctk.CTkFrame(
            cuerpo, fg_color=STYLE["surface"], corner_radius=14,
            border_width=1, border_color=STYLE["borde"]
        )
        lista_card.grid(row=0, column=0, sticky="nsew", padx=(0, 20))

        lista_header = ctk.CTkFrame(lista_card, fg_color="transparent")
        lista_header.pack(fill="x", padx=16, pady=(16, 8))
        ctk.CTkLabel(
            lista_header, text="Normas configuradas", font=FONT_SUBTITLE, text_color=STYLE["texto_oscuro"]
        ).pack(side="left")
        ctk.CTkButton(
            lista_header, text="+ Nueva", font=FONT_TINY, height=28, width=80,
            fg_color=STYLE["primario"], hover_color=STYLE["primario_hover"],
            text_color=STYLE["texto_oscuro"], corner_radius=6,
            command=self._iniciar_nueva_norma
        ).pack(side="right")

        self.lista_normas_frame = ctk.CTkScrollableFrame(lista_card, fg_color="transparent")
        self.lista_normas_frame.pack(fill="both", expand=True, padx=10, pady=(0, 12))

        self.editor_norma_card = ctk.CTkFrame(
            cuerpo, fg_color=STYLE["surface"], corner_radius=14,
            border_width=1, border_color=STYLE["borde"]
        )
        self.editor_norma_card.grid(row=0, column=1, sticky="nsew")

        return pagina

    def _refrescar_pagina_configuracion(self):
        self._normas_config = configuracion.cargar_config()
        self._norma_seleccionada = None
        self._creando_norma = False
        self._campos_editor = []
        self._campo_editando = None
        self._orientacion_editor = configuracion.ORIENTACION_DEFECTO
        self._refrescar_lista_normas()
        self._refrescar_editor_norma()

    def _refrescar_lista_normas(self):
        self._limpiar_frame(self.lista_normas_frame)
        normas = configuracion.listar_normas(self._normas_config)

        if not normas:
            ctk.CTkLabel(
                self.lista_normas_frame, text="No hay normas configuradas todavía.",
                font=FONT_SMALL, text_color=STYLE["texto_secundario"],
                wraplength=200, justify="left"
            ).pack(pady=20, padx=10)
            return

        for nombre in normas:
            campos = configuracion.obtener_campos(self._normas_config, nombre)
            resumen = [f"{len(campos)} campo(s)"]
            num_reglas = reglas_normas.cuenta_reglas(nombre)
            if num_reglas:
                resumen.append(f"{num_reglas} regla(s)")
            num_catalogos = len(reglas_normas.catalogos_de(nombre))
            if num_catalogos:
                resumen.append(f"{num_catalogos} catálogo(s)")
            seleccionada = nombre == self._norma_seleccionada
            ctk.CTkButton(
                self.lista_normas_frame, text=f"{nombre}\n{' · '.join(resumen)}",
                anchor="w", font=FONT_SMALL, height=48, corner_radius=8,
                fg_color=STYLE["surface_alt"] if seleccionada else "transparent",
                hover_color=STYLE["surface_alt"], text_color=STYLE["texto_oscuro"],
                command=lambda n=nombre: self._seleccionar_norma(n)
            ).pack(fill="x", pady=3)

    def _seleccionar_norma(self, nombre):
        self._norma_seleccionada = nombre
        self._creando_norma = False
        self._campos_editor = configuracion.obtener_campos(self._normas_config, nombre)
        self._campo_editando = None
        self._orientacion_editor = configuracion.obtener_orientacion(self._normas_config, nombre)
        self._catalogo_editor = None
        self._valor_catalogo_editando = None
        self._filtro_catalogo = ""
        self._refrescar_lista_normas()
        self._refrescar_editor_norma()

    def _iniciar_nueva_norma(self):
        self._norma_seleccionada = None
        self._creando_norma = True
        self._campos_editor = []
        self._campo_editando = None
        self._orientacion_editor = configuracion.ORIENTACION_DEFECTO
        self._refrescar_lista_normas()
        self._refrescar_editor_norma()

    def _refrescar_editor_norma(self):
        self._limpiar_frame(self.editor_norma_card)

        if not self._creando_norma and not self._norma_seleccionada:
            ctk.CTkLabel(
                self.editor_norma_card,
                text="Selecciona una norma de la lista para editar sus campos,\n"
                     "o crea una nueva con \"+ Nueva\".",
                font=FONT_LABEL, text_color=STYLE["texto_secundario"], justify="left"
            ).pack(padx=20, pady=40)
            return

        contenido = ctk.CTkFrame(self.editor_norma_card, fg_color="transparent")
        contenido.pack(fill="both", expand=True, padx=20, pady=20)

        ctk.CTkLabel(
            contenido, text="Nombre de la norma", font=FONT_SMALL, text_color=STYLE["texto_secundario"]
        ).pack(anchor="w")
        if self._creando_norma:
            self.entrada_nombre_norma = ctk.CTkEntry(
                contenido, placeholder_text="Ej. NOM-004-SE-2021", font=FONT_LABEL, height=36
            )
            self.entrada_nombre_norma.pack(fill="x", pady=(4, 16))
        else:
            ctk.CTkLabel(
                contenido, text=self._norma_seleccionada, font=("Segoe UI", 15, "bold"),
                text_color=STYLE["texto_oscuro"], anchor="w"
            ).pack(fill="x", pady=(4, 16))

        # Botones anclados abajo (side="bottom") para que sigan visibles
        # aunque el contenido de en medio crezca; ese es el que scrollea.
        botones = ctk.CTkFrame(contenido, fg_color="transparent")
        botones.pack(side="bottom", fill="x")
        ctk.CTkButton(
            botones, text="💾  Guardar cambios", font=FONT_SUBTITLE, height=42,
            fg_color=STYLE["primario"], hover_color=STYLE["primario_hover"],
            text_color=STYLE["texto_oscuro"], corner_radius=10,
            command=self._guardar_norma_editor
        ).pack(side="left")

        if self._creando_norma:
            ctk.CTkButton(
                botones, text="Cancelar", font=FONT_SMALL, height=42, width=110,
                fg_color=STYLE["surface"], hover_color=STYLE["surface_alt"],
                text_color=STYLE["texto_oscuro"], border_width=1, border_color=STYLE["borde"],
                corner_radius=8, command=self._refrescar_pagina_configuracion
            ).pack(side="left", padx=(10, 0))
        else:
            ctk.CTkButton(
                botones, text="🗑  Eliminar norma", font=FONT_SMALL, height=42,
                fg_color=STYLE["surface"], hover_color=STYLE["advertencia_suave"],
                text_color=STYLE["advertencia"], border_width=1, border_color=STYLE["borde"],
                corner_radius=8, command=self._eliminar_norma_editor
            ).pack(side="right")

        # Una norma nueva solo tiene campos; sus reglas y catálogos dependen de
        # su número, así que se ven una vez guardada.
        if self._creando_norma:
            panel_campos = contenido
        else:
            pestanas = ["Campos", "Reglas"]
            if reglas_normas.catalogos_de(self._norma_seleccionada):
                pestanas.append("Catálogos")
            if self._tab_editor not in pestanas:
                self._tab_editor = "Campos"
            self.tabs_editor = ctk.CTkTabview(
                contenido, fg_color=STYLE["surface"], border_width=0, anchor="nw",
                segmented_button_fg_color=STYLE["fondo"],
                segmented_button_selected_color=STYLE["primario"],
                segmented_button_selected_hover_color=STYLE["primario_hover"],
                segmented_button_unselected_color=STYLE["fondo"],
                segmented_button_unselected_hover_color=STYLE["surface_alt"],
                text_color=STYLE["texto_oscuro"], command=self._cambiar_pestana_editor
            )
            self.tabs_editor.pack(fill="both", expand=True, pady=(0, 16))
            for pestana in pestanas:
                self.tabs_editor.add(pestana)
            self.tabs_editor.set(self._tab_editor)
            panel_campos = self.tabs_editor.tab("Campos")

        ctk.CTkLabel(
            panel_campos, text="Orientación de impresión", font=FONT_SMALL,
            text_color=STYLE["texto_secundario"]
        ).pack(anchor="w")
        self.segmented_orientacion = ctk.CTkSegmentedButton(
            panel_campos, values=["Vertical", "Horizontal"],
            font=FONT_LABEL, height=34,
            fg_color=STYLE["fondo"], selected_color=STYLE["primario"],
            selected_hover_color=STYLE["primario_hover"], unselected_color=STYLE["fondo"],
            unselected_hover_color=STYLE["surface_alt"], text_color=STYLE["texto_oscuro"],
            command=self._cambiar_orientacion_editor
        )
        self.segmented_orientacion.set(
            "Horizontal" if self._orientacion_editor == "horizontal" else "Vertical"
        )
        self.segmented_orientacion.pack(fill="x", pady=(4, 16))

        agregar_fila = ctk.CTkFrame(panel_campos, fg_color="transparent")
        agregar_fila.pack(side="bottom", fill="x", pady=(0, 20 if self._creando_norma else 4))
        self.entrada_nuevo_campo = ctk.CTkEntry(
            agregar_fila, placeholder_text="Nombre del campo (ej. TALLA)", font=FONT_LABEL, height=34
        )
        self.entrada_nuevo_campo.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.entrada_nuevo_campo.bind("<Return>", lambda e: self._agregar_campo_editor())
        ctk.CTkButton(
            agregar_fila, text="+ Agregar campo", font=FONT_SMALL, height=34, width=140,
            fg_color=STYLE["secundario"], hover_color=STYLE["secundario_hover"],
            text_color=STYLE["texto_claro"], corner_radius=6,
            command=self._agregar_campo_editor
        ).pack(side="right")

        ctk.CTkLabel(
            panel_campos, text="Campos que lleva esta etiqueta", font=FONT_SMALL,
            text_color=STYLE["texto_secundario"]
        ).pack(anchor="w")

        self.lista_campos_frame = ctk.CTkScrollableFrame(panel_campos, fg_color="transparent")
        self.lista_campos_frame.pack(fill="both", expand=True, pady=(6, 10))
        self._renderizar_campos_editor()

        if not self._creando_norma:
            self._cambiar_pestana_editor()

    def _cambiar_pestana_editor(self):
        """Las pestañas Reglas y Catálogos se arman al abrirlas: así las
        reglas reflejan los campos actuales y la lista de un catálogo largo
        no se dibuja cada vez que se selecciona la norma."""
        self._tab_editor = self.tabs_editor.get()
        if self._tab_editor == "Reglas":
            self._renderizar_reglas_editor()
        elif self._tab_editor == "Catálogos":
            self._renderizar_catalogos_editor()

    @staticmethod
    def _ajustar_al_ancho(contenedor, etiquetas, margen=40):
        """Ajusta el wraplength de `etiquetas` al ancho de `contenedor` (en
        CTk el texto no se reacomoda solo al cambiar el tamaño)."""
        ultimo = {"ancho": None}

        def ajustar(evento):
            if evento.width == ultimo["ancho"]:
                return
            ultimo["ancho"] = evento.width
            escala = ctk.ScalingTracker.get_widget_scaling(contenedor)
            for etiqueta in etiquetas:
                if etiqueta.winfo_exists():
                    etiqueta.configure(wraplength=max(160, int(evento.width / escala) - margen))

        contenedor.bind("<Configure>", ajustar, add="+")

    def _renderizar_reglas_editor(self):
        panel = self.tabs_editor.tab("Reglas")
        self._limpiar_frame(panel)
        lista = ctk.CTkScrollableFrame(panel, fg_color="transparent")
        lista.pack(fill="both", expand=True)
        textos = []

        def seccion(titulo, subtitulo):
            ctk.CTkLabel(
                lista, text=titulo, font=("Segoe UI", 13, "bold"), text_color=STYLE["texto_oscuro"], anchor="w"
            ).pack(fill="x", pady=(10, 0))
            sub = ctk.CTkLabel(
                lista, text=subtitulo, font=FONT_TINY, text_color=STYLE["texto_secundario"],
                anchor="w", justify="left", wraplength=480
            )
            sub.pack(fill="x", pady=(0, 6))
            textos.append(sub)

        def tarjeta(titulo, descripcion):
            card = ctk.CTkFrame(lista, fg_color=STYLE["fondo"], corner_radius=8)
            card.pack(fill="x", pady=3)
            ctk.CTkLabel(
                card, text=titulo, font=("Segoe UI", 11, "bold"), text_color=STYLE["texto_oscuro"],
                anchor="w", justify="left"
            ).pack(fill="x", padx=12, pady=(8, 0))
            texto = ctk.CTkLabel(
                card, text=descripcion, font=FONT_TINY, text_color=STYLE["texto_secundario"],
                anchor="w", justify="left", wraplength=480
            )
            texto.pack(fill="x", padx=12, pady=(2, 8))
            textos.append(texto)

        validaciones = reglas_normas.validaciones_de(self._norma_seleccionada)
        formatos = reglas_normas.formatos_de(self._norma_seleccionada, self._campos_editor)

        if validaciones:
            seccion(
                "Validaciones",
                "Se revisan al analizar el Excel. Si alguna fila no cumple, no se genera ninguna "
                "etiqueta del lote hasta corregirlo."
            )
            for titulo, descripcion in validaciones:
                tarjeta(titulo, descripcion)
        if formatos:
            seccion("Formato al imprimir", "Cómo se escribe cada campo de esta norma en la etiqueta.")
            for campo, descripcion in formatos:
                tarjeta(campo, descripcion)
        if not validaciones and not formatos:
            sin_reglas = ctk.CTkLabel(
                lista, text="Esta norma no tiene reglas especiales: sus campos se imprimen tal como "
                            "vienen en el Excel.",
                font=FONT_SMALL, text_color=STYLE["texto_secundario"], anchor="w", justify="left",
                wraplength=480
            )
            sin_reglas.pack(fill="x", pady=10)
            textos.append(sin_reglas)

        self._ajustar_al_ancho(lista, textos)

    def _catalogo_actual(self):
        lista = reglas_normas.catalogos_de(self._norma_seleccionada)
        return next((c for c in lista if c["id"] == self._catalogo_editor), lista[0])

    def _renderizar_catalogos_editor(self):
        panel = self.tabs_editor.tab("Catálogos")
        self._limpiar_frame(panel)
        lista = reglas_normas.catalogos_de(self._norma_seleccionada)
        catalogo = self._catalogo_actual()
        self._catalogo_editor = catalogo["id"]

        if len(lista) > 1:
            selector = ctk.CTkSegmentedButton(
                panel, values=[c["titulo"] for c in lista], font=FONT_SMALL, height=32,
                fg_color=STYLE["fondo"], selected_color=STYLE["primario"],
                selected_hover_color=STYLE["primario_hover"], unselected_color=STYLE["fondo"],
                unselected_hover_color=STYLE["surface_alt"], text_color=STYLE["texto_oscuro"],
                command=self._seleccionar_catalogo_editor
            )
            selector.set(catalogo["titulo"])
            selector.pack(fill="x", pady=(0, 8))
        else:
            ctk.CTkLabel(
                panel, text=catalogo["titulo"], font=("Segoe UI", 13, "bold"),
                text_color=STYLE["texto_oscuro"], anchor="w"
            ).pack(fill="x")

        # Alto fijo (dos renglones) para que la lista no cambie de tamaño
        # según lo larga que sea la descripción de cada catálogo.
        cabecera = ctk.CTkFrame(panel, fg_color="transparent", height=36)
        cabecera.pack(fill="x")
        cabecera.pack_propagate(False)
        descripcion = ctk.CTkLabel(
            cabecera, text=catalogo["descripcion"], font=FONT_TINY, text_color=STYLE["texto_secundario"],
            anchor="nw", justify="left", wraplength=480
        )
        descripcion.pack(fill="x", anchor="n")
        self._ajustar_al_ancho(cabecera, [descripcion], margen=10)

        buscar_fila = ctk.CTkFrame(panel, fg_color="transparent")
        buscar_fila.pack(fill="x", pady=(10, 0))
        self.entrada_buscar_catalogo = ctk.CTkEntry(
            buscar_fila, placeholder_text="🔎  Buscar en el catálogo", font=FONT_SMALL, height=32
        )
        if self._filtro_catalogo:
            self.entrada_buscar_catalogo.insert(0, self._filtro_catalogo)
        self.entrada_buscar_catalogo.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.entrada_buscar_catalogo.bind("<KeyRelease>", lambda e: self._filtrar_catalogo_editor())
        self.btn_quitar_valor = ctk.CTkButton(
            buscar_fila, text="✕  Quitar", font=FONT_SMALL, height=32, width=90,
            fg_color=STYLE["surface"], hover_color=STYLE["advertencia_suave"],
            text_color=STYLE["advertencia"], border_width=1, border_color=STYLE["borde"],
            corner_radius=6, state="disabled", command=self._quitar_valor_catalogo
        )
        self.btn_quitar_valor.pack(side="right")
        self.btn_editar_valor = ctk.CTkButton(
            buscar_fila, text="✎  Editar", font=FONT_SMALL, height=32, width=90,
            fg_color=STYLE["surface"], hover_color=STYLE["surface_alt"],
            text_color=STYLE["texto_oscuro"], border_width=1, border_color=STYLE["borde"],
            corner_radius=6, state="disabled", command=self._editar_valor_catalogo
        )
        self.btn_editar_valor.pack(side="right", padx=(0, 6))

        # Abajo: agregar un elemento nuevo, o guardar el que se está editando.
        agregar_fila = ctk.CTkFrame(panel, fg_color="transparent")
        agregar_fila.pack(side="bottom", fill="x", pady=(0, 4))
        self.entrada_valor_catalogo = ctk.CTkEntry(
            agregar_fila, placeholder_text="Nuevo elemento del catálogo", font=FONT_LABEL, height=34
        )
        self.entrada_valor_catalogo.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.entrada_valor_catalogo.bind("<Return>", lambda e: self._confirmar_valor_catalogo())
        self.entrada_valor_catalogo.bind("<Escape>", lambda e: self._cancelar_edicion_catalogo())
        self.btn_cancelar_valor = ctk.CTkButton(
            agregar_fila, text="Cancelar", font=FONT_SMALL, height=34, width=90,
            fg_color=STYLE["surface"], hover_color=STYLE["surface_alt"],
            text_color=STYLE["texto_oscuro"], border_width=1, border_color=STYLE["borde"],
            corner_radius=6, command=self._cancelar_edicion_catalogo
        )
        self.btn_confirmar_valor = ctk.CTkButton(
            agregar_fila, text="+ Agregar", font=FONT_SMALL, height=34, width=120,
            fg_color=STYLE["secundario"], hover_color=STYLE["secundario_hover"],
            text_color=STYLE["texto_claro"], corner_radius=6,
            command=self._confirmar_valor_catalogo
        )
        self.btn_confirmar_valor.pack(side="right")

        self.contador_catalogo = ctk.CTkLabel(
            panel, text="", font=FONT_TINY, text_color=STYLE["texto_secundario"], anchor="w"
        )
        self.contador_catalogo.pack(side="bottom", fill="x", pady=(0, 6))

        # Listbox nativo en lugar de una fila de widgets CTk por elemento: con
        # catálogos de ~70 elementos los widgets CTk tardaban segundos en dibujarse.
        caja = ctk.CTkFrame(panel, fg_color=STYLE["fondo"], corner_radius=8)
        caja.pack(fill="both", expand=True, pady=(6, 4))
        self.lista_catalogo = tk.Listbox(
            caja, font=("Segoe UI", 11), bd=0, highlightthickness=0, activestyle="none",
            bg=STYLE["fondo"], fg=STYLE["texto_oscuro"], selectbackground=STYLE["primario"],
            selectforeground=STYLE["texto_oscuro"], exportselection=False
        )
        barra = ctk.CTkScrollbar(caja, command=self.lista_catalogo.yview)
        self.lista_catalogo.configure(yscrollcommand=barra.set)
        barra.pack(side="right", fill="y", padx=(0, 4), pady=6)
        self.lista_catalogo.pack(side="left", fill="both", expand=True, padx=(12, 0), pady=8)
        self.lista_catalogo.bind("<<ListboxSelect>>", lambda e: self._actualizar_acciones_catalogo())
        self.lista_catalogo.bind("<Double-Button-1>", lambda e: self._editar_valor_catalogo())
        self.lista_catalogo.bind("<Delete>", lambda e: self._quitar_valor_catalogo())

        self._valor_catalogo_editando = None
        self._renderizar_valores_catalogo()

    def _seleccionar_catalogo_editor(self, titulo):
        lista = reglas_normas.catalogos_de(self._norma_seleccionada)
        self._catalogo_editor = next(c["id"] for c in lista if c["titulo"] == titulo)
        self._filtro_catalogo = ""
        self._renderizar_catalogos_editor()

    def _filtrar_catalogo_editor(self):
        # Se espera a que el usuario deje de escribir para no redibujar la
        # lista en cada tecla.
        if self._filtro_catalogo_after_id:
            self.root.after_cancel(self._filtro_catalogo_after_id)

        def aplicar():
            self._filtro_catalogo_after_id = None
            if not self.entrada_buscar_catalogo.winfo_exists():
                return
            self._filtro_catalogo = self.entrada_buscar_catalogo.get().strip()
            self._renderizar_valores_catalogo()

        self._filtro_catalogo_after_id = self.root.after(200, aplicar)

    def _renderizar_valores_catalogo(self, seleccionar=None):
        catalogo = self._catalogo_actual()
        try:
            valores = catalogos.cargar_lista(catalogo["ruta"], catalogo["clave"], catalogo["inicial"])
        except (OSError, ValueError) as e:
            messagebox.showerror("No se pudo leer el catálogo", str(e))
            return

        filtro = normalizar(self._filtro_catalogo)
        self._valores_visibles = [v for v in valores if filtro in normalizar(v)]
        self.lista_catalogo.delete(0, "end")
        for valor in self._valores_visibles:
            self.lista_catalogo.insert("end", valor)
        if seleccionar in self._valores_visibles:
            indice = self._valores_visibles.index(seleccionar)
            self.lista_catalogo.selection_set(indice)
            self.lista_catalogo.see(indice)

        if filtro:
            conteo = f"{len(self._valores_visibles)} de {len(valores)} elemento(s)"
        else:
            conteo = f"{len(valores)} elemento(s)"
        self.contador_catalogo.configure(text=f"{conteo} · doble clic para editar")
        self._actualizar_acciones_catalogo()

    def _valor_catalogo_seleccionado(self):
        seleccion = self.lista_catalogo.curselection()
        return self._valores_visibles[seleccion[0]] if seleccion else None

    def _actualizar_acciones_catalogo(self):
        estado = "normal" if self._valor_catalogo_seleccionado() else "disabled"
        self.btn_editar_valor.configure(state=estado)
        self.btn_quitar_valor.configure(state=estado)

    def _editar_valor_catalogo(self):
        """Pasa el elemento seleccionado al cuadro de abajo para cambiarlo.
        Enter o ✓ guardan; Esc o Cancelar dejan el elemento como estaba."""
        valor = self._valor_catalogo_seleccionado()
        if not valor:
            return
        self._valor_catalogo_editando = valor
        self.entrada_valor_catalogo.delete(0, "end")
        self.entrada_valor_catalogo.insert(0, valor)
        self.entrada_valor_catalogo.focus_set()
        self.entrada_valor_catalogo.select_range(0, "end")
        self.btn_confirmar_valor.configure(
            text="✓  Guardar", fg_color=STYLE["primario"], hover_color=STYLE["primario_hover"],
            text_color=STYLE["texto_oscuro"]
        )
        self.btn_cancelar_valor.pack(side="right", padx=(0, 6), before=self.btn_confirmar_valor)

    def _cancelar_edicion_catalogo(self):
        self._valor_catalogo_editando = None
        self.entrada_valor_catalogo.delete(0, "end")
        self.btn_confirmar_valor.configure(
            text="+ Agregar", fg_color=STYLE["secundario"], hover_color=STYLE["secundario_hover"],
            text_color=STYLE["texto_claro"]
        )
        self.btn_cancelar_valor.pack_forget()

    # Los catálogos se guardan al momento, igual que los campos de una norma
    # existente; el generador los relee en cada análisis.
    def _confirmar_valor_catalogo(self):
        valor = self.entrada_valor_catalogo.get().strip()
        anterior = self._valor_catalogo_editando
        if not valor or valor == anterior:
            if anterior:
                self._cancelar_edicion_catalogo()
            return
        catalogo = self._catalogo_actual()
        try:
            if anterior:
                catalogos.renombrar_valor(
                    catalogo["ruta"], catalogo["clave"], catalogo["inicial"], anterior, valor
                )
            else:
                catalogos.agregar_valor(catalogo["ruta"], catalogo["clave"], catalogo["inicial"], valor)
        except (KeyError, ValueError, OSError) as e:
            messagebox.showwarning("No se pudo guardar", str(e))
            return
        self._cancelar_edicion_catalogo()
        # Si la búsqueda ocultaría el elemento, se limpia para que quede a la vista.
        if normalizar(self._filtro_catalogo) not in normalizar(valor):
            self._filtro_catalogo = ""
            self.entrada_buscar_catalogo.delete(0, "end")
        self._renderizar_valores_catalogo(seleccionar=valor)

    def _quitar_valor_catalogo(self):
        valor = self._valor_catalogo_seleccionado()
        if not valor:
            return
        if not messagebox.askyesno(
            "Quitar del catálogo",
            f"¿Quitar '{valor}' del catálogo?\n\nLas reglas de la norma dejan de usarlo desde el "
            "siguiente análisis del Excel."
        ):
            return
        catalogo = self._catalogo_actual()
        try:
            catalogos.eliminar_valor(catalogo["ruta"], catalogo["clave"], catalogo["inicial"], valor)
        except (ValueError, OSError) as e:
            messagebox.showerror("No se pudo quitar", str(e))
            return
        if self._valor_catalogo_editando == valor:
            self._cancelar_edicion_catalogo()
        self._renderizar_valores_catalogo()

    def _renderizar_campos_editor(self):
        self._limpiar_frame(self.lista_campos_frame)
        if not self._campos_editor:
            ctk.CTkLabel(
                self.lista_campos_frame, text="Esta norma todavía no tiene campos.",
                font=FONT_TINY, text_color=STYLE["texto_secundario"]
            ).pack(anchor="w", pady=4)
            return

        # El orden de la lista es el orden en que se imprime en la etiqueta.
        ultimo = len(self._campos_editor) - 1
        for i, campo in enumerate(self._campos_editor):
            fila = ctk.CTkFrame(self.lista_campos_frame, fg_color=STYLE["fondo"], corner_radius=6)
            fila.pack(fill="x", pady=2)
            ctk.CTkLabel(
                fila, text=f"{i + 1}.", width=24, font=FONT_TINY,
                text_color=STYLE["texto_secundario"], anchor="e"
            ).pack(side="left", padx=(8, 0), pady=6)
            if campo == self._campo_editando:
                self._renderizar_edicion_campo(fila, campo)
                continue

            etiqueta = ctk.CTkLabel(
                fila, text=campo, font=FONT_SMALL, text_color=STYLE["texto_oscuro"], anchor="w"
            )
            etiqueta.pack(side="left", padx=8, pady=6)
            etiqueta.bind("<Double-Button-1>", lambda e, c=campo: self._editar_campo_editor(c))
            ctk.CTkButton(
                fila, text="✕", width=26, height=26, font=FONT_TINY,
                fg_color="transparent", hover_color=STYLE["advertencia_suave"],
                text_color=STYLE["texto_secundario"], corner_radius=6,
                command=lambda c=campo: self._quitar_campo_editor(c)
            ).pack(side="right", padx=(2, 6), pady=4)
            ctk.CTkButton(
                fila, text="✎", width=26, height=26, font=FONT_TINY,
                fg_color="transparent", hover_color=STYLE["surface_alt"],
                text_color=STYLE["texto_secundario"], corner_radius=6,
                command=lambda c=campo: self._editar_campo_editor(c)
            ).pack(side="right", padx=2, pady=4)
            for texto, desplazamiento, habilitado in (("▼", 1, i < ultimo), ("▲", -1, i > 0)):
                ctk.CTkButton(
                    fila, text=texto, width=26, height=26, font=FONT_TINY,
                    fg_color="transparent", hover_color=STYLE["surface_alt"],
                    text_color=STYLE["texto_secundario"], corner_radius=6,
                    state="normal" if habilitado else "disabled",
                    command=lambda c=campo, d=desplazamiento: self._mover_campo_editor(c, d)
                ).pack(side="right", padx=2, pady=4)

    def _renderizar_edicion_campo(self, fila, campo):
        """Fila en modo edición: cuadro de texto con el nombre actual.
        Enter o ✓ guardan; Esc o ✕ cancelan."""
        entrada = ctk.CTkEntry(fila, font=FONT_SMALL, height=28)
        entrada.insert(0, campo)
        entrada.pack(side="left", fill="x", expand=True, padx=8, pady=4)
        entrada.bind("<Return>", lambda e: self._renombrar_campo_editor(campo, entrada.get()))
        entrada.bind("<Escape>", lambda e: self._editar_campo_editor(None))
        ctk.CTkButton(
            fila, text="✕", width=26, height=26, font=FONT_TINY,
            fg_color="transparent", hover_color=STYLE["surface_alt"],
            text_color=STYLE["texto_secundario"], corner_radius=6,
            command=lambda: self._editar_campo_editor(None)
        ).pack(side="right", padx=(2, 6), pady=4)
        ctk.CTkButton(
            fila, text="✓", width=26, height=26, font=FONT_TINY,
            fg_color=STYLE["primario"], hover_color=STYLE["primario_hover"],
            text_color=STYLE["texto_oscuro"], corner_radius=6,
            command=lambda: self._renombrar_campo_editor(campo, entrada.get())
        ).pack(side="right", padx=2, pady=4)
        entrada.after(10, lambda: (entrada.focus_set(), entrada.select_range(0, "end")))

    def _editar_campo_editor(self, campo):
        """Pone un campo en modo edición (o sale de él con `campo=None`)."""
        self._campo_editando = campo
        self._renderizar_campos_editor()

    def _renombrar_campo_editor(self, anterior, nuevo):
        nuevo = (nuevo or "").strip().upper()
        if not nuevo:
            messagebox.showwarning("Campo vacío", "El nombre del campo no puede estar vacío.")
            return
        if nuevo == anterior:
            self._editar_campo_editor(None)
            return
        if nuevo in self._campos_editor:
            messagebox.showwarning("Campo repetido", f"El campo '{nuevo}' ya está en la lista.")
            return

        # Igual que agregar/quitar: en una norma existente se guarda al momento.
        if not self._creando_norma:
            try:
                self._normas_config = configuracion.renombrar_campo_y_guardar(
                    self._norma_seleccionada, anterior, nuevo
                )
            except (KeyError, ValueError, OSError) as e:
                messagebox.showerror("No se pudo renombrar el campo", str(e))
                return
            self._campos_editor = configuracion.obtener_campos(
                self._normas_config, self._norma_seleccionada
            )
        elif anterior in self._campos_editor:
            self._campos_editor[self._campos_editor.index(anterior)] = nuevo
        self._editar_campo_editor(None)

    def _agregar_campo_editor(self):
        campo = self.entrada_nuevo_campo.get().strip().upper()
        if not campo:
            return
        if campo in self._campos_editor:
            messagebox.showwarning("Campo repetido", f"El campo '{campo}' ya está en la lista.")
            return

        # Una norma nueva todavía no existe en el JSON: sus campos se escriben
        # al pulsar "Guardar cambios". Una existente se guarda al momento.
        if not self._creando_norma:
            try:
                self._normas_config = configuracion.agregar_campo_y_guardar(
                    self._norma_seleccionada, campo
                )
            except (KeyError, ValueError, OSError) as e:
                messagebox.showerror("No se pudo agregar el campo", str(e))
                return
            self._campos_editor = configuracion.obtener_campos(
                self._normas_config, self._norma_seleccionada
            )
            self._refrescar_lista_normas()
        else:
            self._campos_editor.append(campo)

        self.entrada_nuevo_campo.delete(0, "end")
        self._renderizar_campos_editor()

    def _quitar_campo_editor(self, campo):
        if not self._creando_norma:
            try:
                self._normas_config = configuracion.eliminar_campo_y_guardar(
                    self._norma_seleccionada, campo
                )
            except (KeyError, ValueError, OSError) as e:
                messagebox.showerror("No se pudo quitar el campo", str(e))
                return
            self._campos_editor = configuracion.obtener_campos(
                self._normas_config, self._norma_seleccionada
            )
            self._refrescar_lista_normas()
        elif campo in self._campos_editor:
            self._campos_editor.remove(campo)
        self._renderizar_campos_editor()

    def _mover_campo_editor(self, campo, desplazamiento):
        if not self._creando_norma:
            try:
                self._normas_config = configuracion.mover_campo_y_guardar(
                    self._norma_seleccionada, campo, desplazamiento
                )
            except (KeyError, OSError) as e:
                messagebox.showerror("No se pudo mover el campo", str(e))
                return
            self._campos_editor = configuracion.obtener_campos(
                self._normas_config, self._norma_seleccionada
            )
        elif campo in self._campos_editor:
            origen = self._campos_editor.index(campo)
            destino = max(0, min(len(self._campos_editor) - 1, origen + desplazamiento))
            self._campos_editor.insert(destino, self._campos_editor.pop(origen))
        self._renderizar_campos_editor()

    def _cambiar_orientacion_editor(self, valor):
        self._orientacion_editor = "horizontal" if valor == "Horizontal" else "vertical"

    def _guardar_norma_editor(self):
        if self._creando_norma:
            nombre = self.entrada_nombre_norma.get().strip()
            error = configuracion.validar_nombre_norma(nombre, self._normas_config)
            if error:
                messagebox.showerror("Nombre inválido", error)
                return
            if not self._campos_editor:
                messagebox.showwarning("Sin campos", "Agrega al menos un campo antes de guardar.")
                return
            configuracion.agregar_norma(
                self._normas_config, nombre, self._campos_editor, self._orientacion_editor
            )
            norma_guardada = nombre
        else:
            if not self._campos_editor:
                messagebox.showwarning("Sin campos", "Una norma debe tener al menos un campo.")
                return
            configuracion.actualizar_campos_norma(
                self._normas_config, self._norma_seleccionada, self._campos_editor
            )
            configuracion.actualizar_orientacion_norma(
                self._normas_config, self._norma_seleccionada, self._orientacion_editor
            )
            norma_guardada = self._norma_seleccionada

        configuracion.guardar_config(self._normas_config)
        messagebox.showinfo("Guardado", f"La norma '{norma_guardada}' se guardó correctamente.")

        self._norma_seleccionada = norma_guardada
        self._creando_norma = False
        self._refrescar_lista_normas()
        self._refrescar_editor_norma()

    def _eliminar_norma_editor(self):
        if not self._norma_seleccionada:
            return
        if not messagebox.askyesno(
            "Eliminar norma",
            f"¿Eliminar la norma '{self._norma_seleccionada}'?\n\n"
            "Las etiquetas ya generadas con esta norma no se ven afectadas, pero ya no "
            "podrás generar nuevas etiquetas con ella hasta que la vuelvas a crear."
        ):
            return
        configuracion.eliminar_norma(self._normas_config, self._norma_seleccionada)
        configuracion.guardar_config(self._normas_config)
        self._refrescar_pagina_configuracion()


if __name__ == "__main__":
    GenerdorEtiquetas()
