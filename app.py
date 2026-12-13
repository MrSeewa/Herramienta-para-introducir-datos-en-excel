from __future__ import annotations

import json
import os
import sys
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import List, Optional

import customtkinter as ctk

from excel_manager import (
    MESES,
    VENDEDORES_HABITUALES,
    Cobranza,
    calcular_saldo,
    calcular_vencimiento,
    cargar_cobranzas_excel,
    detectar_periodo_desde_nombre,
    esta_vencida,
    guardar_cobranzas_excel,
    obtener_ruta_mensual,
    parsear_monto_opcional,
)


def obtener_directorio_app() -> Path:
    """Devuelve la carpeta junto al .exe (empaquetado) o junto a app.py (desarrollo)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


APP_DIR = obtener_directorio_app()
CONFIG_PATH = APP_DIR / "config.json"

PLAZOS_HABITUALES = ["30", "45", "60", "90", "Contado", "15", "120"]


def parsear_monto_con_signo(texto: str, nombre_campo: str, permitir_vacio: bool = False) -> float:
    limpio = texto.strip()
    if not limpio:
        if permitir_vacio:
            return 0.0
        raise ValueError(f"Ingresa un valor válido en {nombre_campo}.")
    valor = parsear_monto_opcional(limpio)
    if valor is None:
        raise ValueError(f"{nombre_campo} solo debe contener números (puede llevar signo '-').")
    return valor


def formatear_pesos(valor: float) -> str:
    entero = int(round(valor))
    if entero < 0:
        return f"-$ {abs(entero):,}"
    return f"$ {entero:,}"


class RegistroCobranzasApp(ctk.CTk):
    def __init__(self) -> None:
        super().__init__()

        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.title("Registro de Cobranzas - ALFAPRODUCTS")
        self.geometry("1260x780")
        self.minsize(1000, 680)

        ahora = datetime.now()
        self.carpeta_salida = self._cargar_carpeta_config()
        self.archivo_personalizado: Optional[Path] = None
        self.cobranzas: List[Cobranza] = []
        self.indice_edicion: Optional[int] = None
        self.cambios_sin_guardar = False

        self.mes_actual_nombre = MESES[ahora.month - 1]
        self.anio_actual_str = str(ahora.year)

        self.var_mes = ctk.StringVar(value=self.mes_actual_nombre)
        self.var_anio = ctk.StringVar(value=self.anio_actual_str)
        self.var_saldo_preview = ctk.StringVar(value="$ 0")
        self.var_busqueda = ctk.StringVar(value="")
        self.var_solo_pendientes = ctk.BooleanVar(value=False)

        self._construir_ui()
        self._cargar_periodo_actual()

        self.protocol("WM_DELETE_WINDOW", self._al_cerrar)

    # ------------------------------------------------------------------
    # Construcción de la interfaz
    # ------------------------------------------------------------------
    def _construir_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        # 1. Barra superior: título + periodo + acciones de archivo
        frame_top = ctk.CTkFrame(self, corner_radius=10)
        frame_top.grid(row=0, column=0, padx=16, pady=(14, 6), sticky="ew")
        frame_top.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            frame_top,
            text="Registro de Cobranzas",
            font=ctk.CTkFont(size=22, weight="bold"),
        ).grid(row=0, column=0, padx=16, pady=12, sticky="w")

        frame_periodo = ctk.CTkFrame(frame_top, fg_color="transparent")
        frame_periodo.grid(row=0, column=2, padx=12, pady=10, sticky="e")

        ctk.CTkLabel(frame_periodo, text="Mes:", font=ctk.CTkFont(size=13, weight="bold")).pack(
            side="left", padx=(0, 6)
        )
        self.combo_mes = ctk.CTkOptionMenu(
            frame_periodo,
            values=MESES,
            variable=self.var_mes,
            width=125,
            command=self._al_cambiar_periodo,
        )
        self.combo_mes.pack(side="left", padx=(0, 10))

        anio_base = datetime.now().year
        anios = [str(a) for a in range(anio_base - 2, anio_base + 4)]
        ctk.CTkLabel(frame_periodo, text="Año:", font=ctk.CTkFont(size=13, weight="bold")).pack(
            side="left", padx=(0, 6)
        )
        self.combo_anio = ctk.CTkOptionMenu(
            frame_periodo,
            values=anios,
            variable=self.var_anio,
            width=85,
            command=self._al_cambiar_periodo,
        )
        self.combo_anio.pack(side="left", padx=(0, 12))

        ctk.CTkButton(
            frame_periodo,
            text="Cargar Excel...",
            width=115,
            fg_color="#0F766E",
            hover_color="#115E59",
            command=self._cargar_excel_manual,
        ).pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            frame_periodo,
            text="Recargar",
            width=85,
            fg_color="#4B5563",
            hover_color="#374151",
            command=self._recargar_excel_actual,
        ).pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            frame_periodo,
            text="Carpeta destino...",
            width=125,
            fg_color="#4B5563",
            hover_color="#374151",
            command=self._seleccionar_carpeta,
        ).pack(side="left")

        # 2. Formulario de carga (3 filas x 4 columnas)
        frame_form = ctk.CTkFrame(self, corner_radius=10)
        frame_form.grid(row=1, column=0, padx=16, pady=6, sticky="ew")
        for col in range(4):
            frame_form.grid_columnconfigure(col, weight=1)

        def crear_label(fila: int, col: int, texto: str, color: str = "#1F2937") -> None:
            pad_l = 14 if col == 0 else 6
            pad_r = 14 if col == 3 else 6
            ctk.CTkLabel(
                frame_form,
                text=texto,
                font=ctk.CTkFont(size=11, weight="bold"),
                text_color=color,
            ).grid(row=fila, column=col, padx=(pad_l, pad_r), pady=(8, 2), sticky="w")

        def crear_entry(fila: int, col: int, placeholder: str) -> ctk.CTkEntry:
            pad_l = 14 if col == 0 else 6
            pad_r = 14 if col == 3 else 6
            entry = ctk.CTkEntry(frame_form, placeholder_text=placeholder, height=32)
            entry.grid(row=fila, column=col, padx=(pad_l, pad_r), pady=(0, 4), sticky="ew")
            return entry

        # Fila 1: Datos de factura
        crear_label(0, 0, "N° FACTURA")
        self.entry_nro_factura = crear_entry(1, 0, "Ej. 2327 o N/C 116")

        crear_label(0, 1, "FECHA")
        self.entry_fecha = crear_entry(1, 1, "DD-MM-AAAA (o NULA)")

        crear_label(0, 2, "CLIENTE")
        self.entry_cliente = crear_entry(1, 2, "Nombre / Razón social")

        crear_label(0, 3, "VENDEDOR")
        self.combo_vendedor = ctk.CTkComboBox(
            frame_form,
            values=VENDEDORES_HABITUALES,
            height=32,
        )
        self.combo_vendedor.set("")
        self.combo_vendedor.grid(row=1, column=3, padx=(6, 14), pady=(0, 4), sticky="ew")

        # Fila 2: Monto, plazos y despacho
        crear_label(2, 0, "MONTO $")
        self.entry_monto = crear_entry(3, 0, "Ej. 228034 (o negativo N/C)")

        crear_label(2, 1, "PLAZO PAGO (DÍAS)")
        self.combo_plazo = ctk.CTkComboBox(
            frame_form,
            values=PLAZOS_HABITUALES,
            height=32,
            command=lambda _v: self._sugerir_vencimiento(),
        )
        self.combo_plazo.set("")
        self.combo_plazo.grid(row=3, column=1, padx=6, pady=(0, 4), sticky="ew")

        crear_label(2, 2, "VENCIMIENTO")
        self.entry_vencimiento = crear_entry(3, 2, "Auto o DD-MM-AAAA")

        crear_label(2, 3, "DESPACHO Y/O RECEPCIÓN")
        self.entry_despacho = crear_entry(3, 3, "Transporte, guía, RUT...")

        # Fila 3: Pago, canje/NC y saldo calculado
        crear_label(4, 0, "PAGADO EL (FECHA)")
        self.entry_fecha_pago = crear_entry(5, 0, "DD-MM-AAAA (opcional)")

        crear_label(4, 1, "MONTO PAGADO (EN NEGATIVO)")
        self.entry_monto_pagado = crear_entry(5, 1, "Ej. -210000")

        crear_label(4, 2, "CANJE O N C (EN NEGATIVO)")
        self.entry_canje_nc = crear_entry(5, 2, "Ej. -48516 o texto")

        crear_label(4, 3, "SALDO (MONTO + PAGADO + CANJE)", color="#1F4E78")
        self.entry_saldo = ctk.CTkEntry(
            frame_form,
            textvariable=self.var_saldo_preview,
            height=32,
            state="disabled",
            fg_color="#E8EEF7",
            text_color="#1F4E78",
            font=ctk.CTkFont(size=13, weight="bold"),
        )
        self.entry_saldo.grid(row=5, column=3, padx=(6, 14), pady=(0, 4), sticky="ew")

        # Auto-cálculos en vivo
        self.entry_fecha.bind("<FocusOut>", lambda _e: self._sugerir_vencimiento())
        self.combo_plazo.bind("<FocusOut>", lambda _e: self._sugerir_vencimiento())
        self.combo_plazo.bind("<KeyRelease>", lambda _e: self._sugerir_vencimiento())

        for campo_num in (self.entry_monto, self.entry_monto_pagado, self.entry_canje_nc):
            campo_num.bind("<KeyRelease>", lambda _e: self._actualizar_preview_saldo())

        # Navegación rápida con Enter
        orden_campos = [
            self.entry_nro_factura,
            self.entry_fecha,
            self.entry_cliente,
            self.combo_vendedor,
            self.entry_monto,
            self.combo_plazo,
            self.entry_vencimiento,
            self.entry_despacho,
            self.entry_fecha_pago,
            self.entry_monto_pagado,
            self.entry_canje_nc,
        ]
        for i, campo in enumerate(orden_campos[:-1]):
            siguiente = orden_campos[i + 1]
            campo.bind("<Return>", lambda _e, nxt=siguiente: nxt.focus_set())
        orden_campos[-1].bind("<Return>", lambda _e: self._agregar_o_actualizar_cobranza())

        # Botones del formulario
        frame_form_btns = ctk.CTkFrame(frame_form, fg_color="transparent")
        frame_form_btns.grid(row=6, column=0, columnspan=4, padx=14, pady=(8, 12), sticky="ew")

        self.btn_agregar = ctk.CTkButton(
            frame_form_btns,
            text="+ Agregar cobranza",
            width=165,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self._agregar_o_actualizar_cobranza,
        )
        self.btn_agregar.pack(side="left")

        self.btn_cancelar_edicion = ctk.CTkButton(
            frame_form_btns,
            text="Cancelar edición",
            width=130,
            fg_color="#6B7280",
            hover_color="#4B5563",
            command=self._cancelar_edicion,
        )

        ctk.CTkButton(
            frame_form_btns,
            text="Fecha de hoy",
            width=110,
            fg_color="transparent",
            border_width=1,
            text_color="#1F4E78",
            hover_color="#E5E7EB",
            command=self._poner_fecha_hoy,
        ).pack(side="left", padx=(10, 0))

        ctk.CTkButton(
            frame_form_btns,
            text="Limpiar campos",
            width=120,
            fg_color="transparent",
            border_width=1,
            text_color="#374151",
            hover_color="#E5E7EB",
            command=self._limpiar_formulario,
        ).pack(side="left", padx=(8, 0))

        # 3. Panel de tabla: barra de búsqueda + Treeview + totales
        frame_tabla = ctk.CTkFrame(self, corner_radius=10)
        frame_tabla.grid(row=2, column=0, padx=16, pady=6, sticky="nsew")
        frame_tabla.grid_columnconfigure(0, weight=1)
        frame_tabla.grid_rowconfigure(1, weight=1)

        # Barra de búsqueda y filtro rápido
        frame_filtro = ctk.CTkFrame(frame_tabla, fg_color="transparent")
        frame_filtro.grid(row=0, column=0, columnspan=2, padx=12, pady=(10, 4), sticky="ew")
        frame_filtro.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            frame_filtro,
            text="Buscar:",
            font=ctk.CTkFont(size=12, weight="bold"),
        ).grid(row=0, column=0, padx=(0, 8), sticky="w")

        self.entry_busqueda = ctk.CTkEntry(
            frame_filtro,
            textvariable=self.var_busqueda,
            placeholder_text="Filtrar por N° Factura, Cliente, Vendedor o Despacho...",
            height=30,
        )
        self.entry_busqueda.grid(row=0, column=1, padx=(0, 12), sticky="ew")
        self.entry_busqueda.bind("<KeyRelease>", lambda _e: self._refrescar_tabla())

        self.chk_pendientes = ctk.CTkCheckBox(
            frame_filtro,
            text="Solo con saldo pendiente",
            variable=self.var_solo_pendientes,
            command=self._refrescar_tabla,
            font=ctk.CTkFont(size=12),
        )
        self.chk_pendientes.grid(row=0, column=2, sticky="e")

        # Estilo de tabla
        estilo = ttk.Style()
        estilo.theme_use("clam")
        estilo.configure(
            "Cobranzas.Treeview",
            font=("Segoe UI", 9),
            rowheight=27,
            background="#FFFFFF",
            fieldbackground="#FFFFFF",
            foreground="#111827",
        )
        estilo.configure(
            "Cobranzas.Treeview.Heading",
            font=("Segoe UI", 9, "bold"),
            background="#1F4E78",
            foreground="#FFFFFF",
            relief="flat",
        )
        estilo.map(
            "Cobranzas.Treeview",
            background=[("selected", "#DBEAFE")],
            foreground=[("selected", "#1E3A8A")],
        )
        estilo.map("Cobranzas.Treeview.Heading", background=[("active", "#2F5597")])

        columnas_id = (
            "num",
            "nro_factura",
            "fecha",
            "cliente",
            "monto",
            "plazo_pago",
            "vencimiento",
            "fecha_pago",
            "monto_pagado",
            "canje_nc",
            "saldo",
            "despacho_recepcion",
            "vendedor",
        )
        encabezados = {
            "num": ("#", 42, "center"),
            "nro_factura": ("N° Factura", 92, "center"),
            "fecha": ("Fecha", 88, "center"),
            "cliente": ("Cliente", 190, "w"),
            "monto": ("Monto $", 105, "e"),
            "plazo_pago": ("Plazo Pago", 85, "center"),
            "vencimiento": ("Vencimiento", 92, "center"),
            "fecha_pago": ("Pagado el", 92, "center"),
            "monto_pagado": ("Monto pagado", 105, "e"),
            "canje_nc": ("Canje o N C", 100, "e"),
            "saldo": ("Saldo", 105, "e"),
            "despacho_recepcion": ("Despacho y/o recepción", 185, "w"),
            "vendedor": ("Vendedor", 125, "w"),
        }

        self.tabla = ttk.Treeview(
            frame_tabla,
            columns=columnas_id,
            show="headings",
            style="Cobranzas.Treeview",
            selectmode="browse",
        )
        for col_id, (texto, ancho, alineacion) in encabezados.items():
            self.tabla.heading(col_id, text=texto)
            self.tabla.column(
                col_id,
                width=ancho,
                minwidth=max(40, ancho - 25),
                anchor=alineacion,
                stretch=False,
            )

        # Resaltado visual para facturas vencidas (igual que el amarillo de su Excel)
        self.tabla.tag_configure("vencida", background="#FEF9C3")

        self.tabla.grid(row=1, column=0, padx=(12, 0), pady=(4, 0), sticky="nsew")
        self.tabla.bind("<Double-1>", lambda _e: self._iniciar_edicion())

        scroll_y = ttk.Scrollbar(frame_tabla, orient="vertical", command=self.tabla.yview)
        scroll_x = ttk.Scrollbar(frame_tabla, orient="horizontal", command=self.tabla.xview)
        self.tabla.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        scroll_y.grid(row=1, column=1, padx=(0, 12), pady=(4, 0), sticky="ns")
        scroll_x.grid(row=2, column=0, padx=(12, 0), pady=(0, 8), sticky="ew")

        # Acciones sobre filas + Totales en vivo
        frame_resumen = ctk.CTkFrame(frame_tabla, fg_color="transparent")
        frame_resumen.grid(row=3, column=0, columnspan=2, padx=12, pady=(2, 12), sticky="ew")
        frame_resumen.grid_columnconfigure(2, weight=1)

        ctk.CTkButton(
            frame_resumen,
            text="Editar seleccionado",
            width=140,
            fg_color="#2563EB",
            hover_color="#1D4ED8",
            command=self._iniciar_edicion,
        ).grid(row=0, column=0, padx=(0, 8), sticky="w")

        ctk.CTkButton(
            frame_resumen,
            text="Eliminar seleccionado",
            width=150,
            fg_color="#DC2626",
            hover_color="#B91C1C",
            command=self._eliminar_seleccionado,
        ).grid(row=0, column=1, sticky="w")

        self.lbl_totales_detalle = ctk.CTkLabel(
            frame_resumen,
            text="0 registros  |  Vencidos: $ 0",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#B45309",
        )
        self.lbl_totales_detalle.grid(row=0, column=2, padx=14, sticky="e")

        self.lbl_total_saldo = ctk.CTkLabel(
            frame_resumen,
            text="POR COBRAR: $ 0",
            font=ctk.CTkFont(size=16, weight="bold"),
            text_color="#1F4E78",
        )
        self.lbl_total_saldo.grid(row=0, column=3, sticky="e")

        # 4. Barra inferior: estado + abrir + guardar en Excel
        frame_bottom = ctk.CTkFrame(self, corner_radius=10)
        frame_bottom.grid(row=3, column=0, padx=16, pady=(6, 14), sticky="ew")
        frame_bottom.grid_columnconfigure(0, weight=1)

        self.lbl_estado = ctk.CTkLabel(
            frame_bottom,
            text="",
            font=ctk.CTkFont(size=12),
            text_color="#374151",
            anchor="w",
        )
        self.lbl_estado.grid(row=0, column=0, padx=14, pady=12, sticky="ew")

        self.btn_abrir_excel = ctk.CTkButton(
            frame_bottom,
            text="Abrir Excel",
            width=120,
            fg_color="#4B5563",
            hover_color="#374151",
            command=self._abrir_excel,
        )
        self.btn_abrir_excel.grid(row=0, column=1, padx=(8, 8), pady=10)

        self.btn_guardar = ctk.CTkButton(
            frame_bottom,
            text="Guardar en Excel",
            width=170,
            height=38,
            fg_color="#15803D",
            hover_color="#166534",
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self._guardar_excel,
        )
        self.btn_guardar.grid(row=0, column=2, padx=(0, 14), pady=10)

    # ------------------------------------------------------------------
    # Ayudas automáticas del formulario
    # ------------------------------------------------------------------
    def _poner_fecha_hoy(self) -> None:
        hoy = datetime.now().strftime("%d-%m-%Y")
        self.entry_fecha.delete(0, "end")
        self.entry_fecha.insert(0, hoy)
        self._sugerir_vencimiento()

    def _sugerir_vencimiento(self) -> None:
        sugerido = calcular_vencimiento(
            self.entry_fecha.get(), self.combo_plazo.get()
        )
        if sugerido:
            self.entry_vencimiento.delete(0, "end")
            self.entry_vencimiento.insert(0, sugerido)

    def _actualizar_preview_saldo(self) -> None:
        monto = parsear_monto_opcional(self.entry_monto.get()) or 0.0
        pagado = parsear_monto_opcional(self.entry_monto_pagado.get()) or 0.0
        saldo = calcular_saldo(monto, pagado, self.entry_canje_nc.get())
        self.var_saldo_preview.set(formatear_pesos(saldo))

    # ------------------------------------------------------------------
    # Configuración persistente
    # ------------------------------------------------------------------
    def _cargar_carpeta_config(self) -> Path:
        por_defecto = APP_DIR / "reportes"
        if not CONFIG_PATH.exists():
            return por_defecto
        try:
            datos = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
            carpeta = datos.get("carpeta_salida")
            if carpeta and Path(carpeta).exists():
                return Path(carpeta)
        except Exception:
            pass
        return por_defecto

    def _guardar_carpeta_config(self) -> None:
        try:
            CONFIG_PATH.write_text(
                json.dumps(
                    {"carpeta_salida": str(self.carpeta_salida)},
                    indent=2,
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Lógica de periodo y archivos
    # ------------------------------------------------------------------
    def _obtener_periodo(self) -> tuple[int, int]:
        mes_num = MESES.index(self.var_mes.get()) + 1
        anio = int(self.var_anio.get())
        return anio, mes_num

    def _ruta_archivo_actual(self) -> Path:
        if self.archivo_personalizado is not None:
            return self.archivo_personalizado
        anio, mes_num = self._obtener_periodo()
        return obtener_ruta_mensual(self.carpeta_salida, anio, mes_num)

    def _confirmar_cambios_pendientes(self, mensaje: str) -> bool:
        if not self.cambios_sin_guardar:
            return True
        respuesta = messagebox.askyesnocancel("Cambios sin guardar", mensaje)
        if respuesta is None:
            return False
        if respuesta is True:
            return self._guardar_excel(mostrar_aviso=False)
        return True

    def _al_cambiar_periodo(self, _valor: str) -> None:
        if not self._confirmar_cambios_pendientes(
            "Tienes cambios sin guardar en el archivo actual.\n¿Deseas guardarlos antes de cambiar de mes?"
        ):
            self.var_mes.set(self.mes_actual_nombre)
            self.var_anio.set(self.anio_actual_str)
            return

        self.archivo_personalizado = None
        self.mes_actual_nombre = self.var_mes.get()
        self.anio_actual_str = self.var_anio.get()
        self._cargar_periodo_actual()

    def _cargar_periodo_actual(self) -> None:
        self._cancelar_edicion()
        ruta = self._ruta_archivo_actual()
        try:
            self.cobranzas = cargar_cobranzas_excel(ruta)
        except Exception as exc:
            messagebox.showerror("Error al leer Excel", f"No se pudo leer el archivo:\n{exc}")
            self.cobranzas = []

        self.cambios_sin_guardar = False
        self._refrescar_tabla()
        if ruta.exists():
            self._actualizar_estado(f"Cargado desde Excel: {ruta} ({len(self.cobranzas)} registros)")
        else:
            self._actualizar_estado(f"Nuevo archivo mensual: {ruta} (aún no guardado)")

    def _recargar_excel_actual(self) -> None:
        if not self._confirmar_cambios_pendientes(
            "Tienes cambios sin guardar.\n¿Deseas guardarlos antes de recargar el Excel?"
        ):
            return
        self._cargar_periodo_actual()

    def _cargar_excel_manual(self) -> None:
        if not self._confirmar_cambios_pendientes(
            "Tienes cambios sin guardar.\n¿Deseas guardarlos antes de abrir otro archivo Excel?"
        ):
            return

        ruta_str = filedialog.askopenfilename(
            title="Selecciona un archivo Excel de cobranzas",
            initialdir=str(self.carpeta_salida if self.carpeta_salida.exists() else Path.home()),
            filetypes=[("Archivos de Excel", "*.xlsx"), ("Todos los archivos", "*.*")],
        )
        if not ruta_str:
            return

        ruta = Path(ruta_str)
        self.carpeta_salida = ruta.parent
        self._guardar_carpeta_config()

        periodo = detectar_periodo_desde_nombre(ruta)
        if periodo is not None:
            anio, mes_num = periodo
            anio_str = str(anio)
            mes_nombre = MESES[mes_num - 1]
            valores_anio = list(self.combo_anio.cget("values"))
            if anio_str not in valores_anio:
                valores_anio.append(anio_str)
                valores_anio.sort()
                self.combo_anio.configure(values=valores_anio)
            self.var_anio.set(anio_str)
            self.var_mes.set(mes_nombre)
            self.anio_actual_str = anio_str
            self.mes_actual_nombre = mes_nombre
            self.archivo_personalizado = None
        else:
            self.archivo_personalizado = ruta

        self._cargar_periodo_actual()

    def _seleccionar_carpeta(self) -> None:
        if not self._confirmar_cambios_pendientes(
            "Tienes cambios sin guardar.\n¿Deseas guardarlos antes de cambiar la carpeta destino?"
        ):
            return

        carpeta = filedialog.askdirectory(
            title="Selecciona la carpeta donde guardar los archivos Excel",
            initialdir=str(self.carpeta_salida if self.carpeta_salida.exists() else Path.home()),
        )
        if not carpeta:
            return
        self.carpeta_salida = Path(carpeta)
        self.archivo_personalizado = None
        self._guardar_carpeta_config()
        self._cargar_periodo_actual()

    # ------------------------------------------------------------------
    # CRUD de cobranzas en memoria
    # ------------------------------------------------------------------
    def _agregar_o_actualizar_cobranza(self) -> None:
        nro_factura = self.entry_nro_factura.get().strip()
        fecha = self.entry_fecha.get().strip()
        cliente = self.entry_cliente.get().strip()
        vendedor = self.combo_vendedor.get().strip()
        plazo_pago = self.combo_plazo.get().strip()
        vencimiento = self.entry_vencimiento.get().strip()
        despacho = self.entry_despacho.get().strip()
        fecha_pago = self.entry_fecha_pago.get().strip()
        canje_nc = self.entry_canje_nc.get().strip()

        if not nro_factura:
            messagebox.showwarning("Campo requerido", "Por favor ingresa el N° de Factura.")
            self.entry_nro_factura.focus_set()
            return
        if not cliente and fecha.upper() != "NULA":
            messagebox.showwarning("Campo requerido", "Por favor ingresa el Cliente.")
            self.entry_cliente.focus_set()
            return

        es_nula = fecha.upper() == "NULA" or cliente.upper() == "NULA"
        try:
            monto = parsear_monto_con_signo(
                self.entry_monto.get(), "Monto $", permitir_vacio=es_nula
            )
        except ValueError as exc:
            messagebox.showwarning("Monto inválido", str(exc))
            self.entry_monto.focus_set()
            return

        try:
            monto_pagado = parsear_monto_con_signo(
                self.entry_monto_pagado.get(), "Monto pagado", permitir_vacio=True
            )
        except ValueError as exc:
            messagebox.showwarning("Monto pagado inválido", str(exc))
            self.entry_monto_pagado.focus_set()
            return

        if not vencimiento and fecha and plazo_pago:
            vencimiento = calcular_vencimiento(fecha, plazo_pago) or ""

        saldo = calcular_saldo(monto, monto_pagado, canje_nc)

        nueva = Cobranza(
            nro_factura=nro_factura,
            fecha=fecha,
            cliente=cliente,
            monto=monto,
            plazo_pago=plazo_pago,
            vencimiento=vencimiento,
            fecha_pago=fecha_pago,
            monto_pagado=monto_pagado,
            canje_nc=canje_nc,
            saldo=saldo,
            despacho_recepcion=despacho,
            vendedor=vendedor,
        )

        if self.indice_edicion is not None:
            self.cobranzas[self.indice_edicion] = nueva
            self._cancelar_edicion()
        else:
            self.cobranzas.append(nueva)
            self._limpiar_formulario()

        self.cambios_sin_guardar = True
        self._refrescar_tabla()
        self._actualizar_estado(
            f"Cambios sin guardar — Archivo destino: {self._ruta_archivo_actual().name}"
        )
        self.entry_nro_factura.focus_set()

    def _iniciar_edicion(self) -> None:
        seleccion = self.tabla.selection()
        if not seleccion:
            messagebox.showinfo("Seleccionar fila", "Selecciona una cobranza de la tabla para editar.")
            return

        idx = int(seleccion[0])
        item = self.cobranzas[idx]
        self.indice_edicion = idx

        self._limpiar_formulario()
        self.entry_nro_factura.insert(0, item.nro_factura)
        self.entry_fecha.insert(0, item.fecha)
        self.entry_cliente.insert(0, item.cliente)
        self.combo_vendedor.set(item.vendedor)
        self.entry_monto.insert(0, str(int(round(item.monto))) if item.monto else "")
        self.combo_plazo.set(item.plazo_pago)
        self.entry_vencimiento.insert(0, item.vencimiento)
        self.entry_despacho.insert(0, item.despacho_recepcion)
        self.entry_fecha_pago.insert(0, item.fecha_pago)
        self.entry_monto_pagado.insert(
            0, str(int(round(item.monto_pagado))) if item.monto_pagado else ""
        )
        self.entry_canje_nc.insert(0, item.canje_nc)
        self._actualizar_preview_saldo()

        self.btn_agregar.configure(
            text="Actualizar cobranza",
            fg_color="#D97706",
            hover_color="#B45309",
        )
        self.btn_cancelar_edicion.pack(side="left", padx=(8, 0))
        self.entry_nro_factura.focus_set()

    def _cancelar_edicion(self) -> None:
        self.indice_edicion = None
        self.btn_agregar.configure(
            text="+ Agregar cobranza",
            fg_color=ctk.ThemeManager.theme["CTkButton"]["fg_color"],
            hover_color=ctk.ThemeManager.theme["CTkButton"]["hover_color"],
        )
        self.btn_cancelar_edicion.pack_forget()
        self._limpiar_formulario()

    def _eliminar_seleccionado(self) -> None:
        seleccion = self.tabla.selection()
        if not seleccion:
            messagebox.showinfo("Seleccionar fila", "Selecciona una cobranza de la tabla para eliminar.")
            return

        idx = int(seleccion[0])
        item = self.cobranzas[idx]
        confirmar = messagebox.askyesno(
            "Eliminar cobranza",
            f"¿Eliminar la factura N° '{item.nro_factura}' de '{item.cliente}' ({formatear_pesos(item.monto)})?",
        )
        if not confirmar:
            return

        if self.indice_edicion == idx:
            self._cancelar_edicion()
        self.cobranzas.pop(idx)
        self.cambios_sin_guardar = True
        self._refrescar_tabla()
        self._actualizar_estado(
            f"Cambios sin guardar — Archivo destino: {self._ruta_archivo_actual().name}"
        )

    def _limpiar_formulario(self) -> None:
        for ent in (
            self.entry_nro_factura,
            self.entry_fecha,
            self.entry_cliente,
            self.entry_monto,
            self.entry_vencimiento,
            self.entry_despacho,
            self.entry_fecha_pago,
            self.entry_monto_pagado,
            self.entry_canje_nc,
        ):
            ent.delete(0, "end")
        self.combo_vendedor.set("")
        self.combo_plazo.set("")
        self.var_saldo_preview.set("$ 0")

    def _refrescar_tabla(self) -> None:
        for item_id in self.tabla.get_children():
            self.tabla.delete(item_id)

        filtro = self.var_busqueda.get().strip().lower()
        solo_pendientes = self.var_solo_pendientes.get()

        total_por_cobrar = 0.0
        total_vencidos = 0.0
        visibles = 0

        for idx, item in enumerate(self.cobranzas):
            total_por_cobrar += item.saldo
            vencida = esta_vencida(item)
            if vencida:
                total_vencidos += item.saldo

            if solo_pendientes and item.saldo <= 0:
                continue

            if filtro:
                texto_buscable = (
                    f"{item.nro_factura} {item.cliente} {item.vendedor} {item.despacho_recepcion}"
                ).lower()
                if filtro not in texto_buscable:
                    continue

            canje_num = parsear_monto_opcional(item.canje_nc)
            canje_mostrar = formatear_pesos(canje_num) if canje_num is not None else item.canje_nc
            pagado_mostrar = formatear_pesos(item.monto_pagado) if item.monto_pagado != 0 else ""

            tags = ("vencida",) if vencida else ()
            self.tabla.insert(
                "",
                "end",
                iid=str(idx),
                values=(
                    idx + 1,
                    item.nro_factura,
                    item.fecha,
                    item.cliente,
                    formatear_pesos(item.monto),
                    item.plazo_pago,
                    item.vencimiento,
                    item.fecha_pago,
                    pagado_mostrar,
                    canje_mostrar,
                    formatear_pesos(item.saldo),
                    item.despacho_recepcion,
                    item.vendedor,
                ),
                tags=tags,
            )
            visibles += 1

        total_reg = len(self.cobranzas)
        if visibles == total_reg:
            texto_reg = "1 registro" if total_reg == 1 else f"{total_reg} registros"
        else:
            texto_reg = f"Mostrando {visibles} de {total_reg}"

        self.lbl_totales_detalle.configure(
            text=f"{texto_reg}  |  Vencidos: {formatear_pesos(total_vencidos)}"
        )
        self.lbl_total_saldo.configure(text=f"POR COBRAR: {formatear_pesos(total_por_cobrar)}")

    # ------------------------------------------------------------------
    # Guardar / Abrir Excel
    # ------------------------------------------------------------------
    def _guardar_excel(self, mostrar_aviso: bool = True) -> bool:
        anio, mes_num = self._obtener_periodo()
        ruta = self._ruta_archivo_actual()
        try:
            guardar_cobranzas_excel(ruta, self.cobranzas, anio, mes_num)
        except PermissionError as exc:
            messagebox.showerror("Archivo abierto", str(exc))
            return False
        except Exception as exc:
            messagebox.showerror("Error al guardar", f"Ocurrió un error al guardar el Excel:\n{exc}")
            return False

        self.cambios_sin_guardar = False
        self._actualizar_estado(f"Guardado correctamente en: {ruta}")
        if mostrar_aviso:
            messagebox.showinfo(
                "Guardado",
                f"Las cobranzas se guardaron en:\n{ruta}",
            )
        return True

    def _abrir_excel(self) -> None:
        ruta = self._ruta_archivo_actual()
        if not ruta.exists():
            messagebox.showinfo(
                "Archivo aún no creado",
                "Primero haz clic en 'Guardar en Excel' para generar el archivo de este mes.",
            )
            return
        try:
            os.startfile(str(ruta))
        except Exception as exc:
            messagebox.showerror("Error", f"No se pudo abrir el archivo:\n{exc}")

    def _actualizar_estado(self, texto: str) -> None:
        self.lbl_estado.configure(text=texto)

    def _al_cerrar(self) -> None:
        if self.cambios_sin_guardar:
            respuesta = messagebox.askyesnocancel(
                "Salir",
                "Tienes cambios sin guardar.\n¿Deseas guardarlos en Excel antes de salir?",
            )
            if respuesta is None:
                return
            if respuesta is True and not self._guardar_excel(mostrar_aviso=False):
                return
        self.destroy()


if __name__ == "__main__":
    app = RegistroCobranzasApp()
    app.mainloop()
