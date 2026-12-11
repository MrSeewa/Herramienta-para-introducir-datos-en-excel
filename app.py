from __future__ import annotations

import json
import os
import re
import sys
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import List, Optional

import customtkinter as ctk

from excel_manager import (
    MESES,
    Pago,
    cargar_pagos_excel,
    detectar_periodo_desde_nombre,
    guardar_pagos_excel,
    obtener_ruta_mensual,
)


def obtener_directorio_app() -> Path:
    """Devuelve la carpeta junto al .exe (empaquetado) o junto a app.py (desarrollo)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


APP_DIR = obtener_directorio_app()
CONFIG_PATH = APP_DIR / "config.json"


def parsear_monto(texto: str) -> float:
    """Convierte distintos formatos de monto ($ 1.250,50 / 1250.50 / 1250,50) a float."""
    limpio = texto.strip().replace("$", "").replace(" ", "")
    if not limpio:
        raise ValueError("Ingresa un monto.")

    if not re.match(r"^-?[\d.,]+$", limpio):
        raise ValueError("El monto solo debe contener números.")

    # Detectar si usa coma o punto como separador decimal
    if "," in limpio and "." in limpio:
        if limpio.rfind(",") > limpio.rfind("."):
            # Formato tipo 1.250,50
            limpio = limpio.replace(".", "").replace(",", ".")
        else:
            # Formato tipo 1,250.50
            limpio = limpio.replace(",", "")
    elif "," in limpio:
        partes = limpio.split(",")
        if len(partes) == 2 and len(partes[1]) <= 2:
            limpio = limpio.replace(",", ".")
        else:
            limpio = limpio.replace(",", "")

    valor = float(limpio)
    if valor < 0:
        raise ValueError("El monto no puede ser negativo.")
    return round(valor, 2)


def formatear_moneda(valor: float) -> str:
    return f"$ {valor:,.2f}"


class RegistroPagosApp(ctk.CTk):
    def __init__(self) -> None:
        super().__init__()

        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.title("Registro de Pagos Mensual")
        self.geometry("980x680")
        self.minsize(860, 600)

        ahora = datetime.now()
        self.carpeta_salida = self._cargar_carpeta_config()
        self.archivo_personalizado: Optional[Path] = None
        self.pagos: List[Pago] = []
        self.indice_edicion: Optional[int] = None
        self.cambios_sin_guardar = False

        self.mes_actual_nombre = MESES[ahora.month - 1]
        self.anio_actual_str = str(ahora.year)

        self.var_mes = ctk.StringVar(value=self.mes_actual_nombre)
        self.var_anio = ctk.StringVar(value=self.anio_actual_str)

        self._construir_ui()
        self._cargar_periodo_actual(confirmar_cambios=False)

        self.protocol("WM_DELETE_WINDOW", self._al_cerrar)

    # ------------------------------------------------------------------
    # Construcción de la interfaz
    # ------------------------------------------------------------------
    def _construir_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        # 1. Barra superior: título + periodo + carpeta
        frame_top = ctk.CTkFrame(self, corner_radius=10)
        frame_top.grid(row=0, column=0, padx=16, pady=(16, 8), sticky="ew")
        frame_top.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            frame_top,
            text="Registro de Pagos",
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
            width=130,
            command=self._al_cambiar_periodo,
        )
        self.combo_mes.pack(side="left", padx=(0, 12))

        anio_base = datetime.now().year
        anios = [str(a) for a in range(anio_base - 2, anio_base + 4)]
        ctk.CTkLabel(frame_periodo, text="Año:", font=ctk.CTkFont(size=13, weight="bold")).pack(
            side="left", padx=(0, 6)
        )
        self.combo_anio = ctk.CTkOptionMenu(
            frame_periodo,
            values=anios,
            variable=self.var_anio,
            width=90,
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

        # 2. Formulario de carga
        frame_form = ctk.CTkFrame(self, corner_radius=10)
        frame_form.grid(row=1, column=0, padx=16, pady=8, sticky="ew")
        for col in range(4):
            frame_form.grid_columnconfigure(col, weight=1 if col != 3 else 0)

        ctk.CTkLabel(frame_form, text="CONCEPTO", font=ctk.CTkFont(size=12, weight="bold")).grid(
            row=0, column=0, padx=(14, 6), pady=(12, 2), sticky="w"
        )
        ctk.CTkLabel(frame_form, text="DESTINO", font=ctk.CTkFont(size=12, weight="bold")).grid(
            row=0, column=1, padx=6, pady=(12, 2), sticky="w"
        )
        ctk.CTkLabel(frame_form, text="DETALLES", font=ctk.CTkFont(size=12, weight="bold")).grid(
            row=0, column=2, padx=6, pady=(12, 2), sticky="w"
        )
        ctk.CTkLabel(frame_form, text="MONTO", font=ctk.CTkFont(size=12, weight="bold")).grid(
            row=0, column=3, padx=(6, 14), pady=(12, 2), sticky="w"
        )

        self.entry_concepto = ctk.CTkEntry(frame_form, placeholder_text="Ej. Pago de luz")
        self.entry_concepto.grid(row=1, column=0, padx=(14, 6), pady=(0, 10), sticky="ew")

        self.entry_destino = ctk.CTkEntry(frame_form, placeholder_text="Ej. Proveedor / Empresa")
        self.entry_destino.grid(row=1, column=1, padx=6, pady=(0, 10), sticky="ew")

        self.entry_detalles = ctk.CTkEntry(frame_form, placeholder_text="Ej. Factura N° 00123")
        self.entry_detalles.grid(row=1, column=2, padx=6, pady=(0, 10), sticky="ew")

        self.entry_monto = ctk.CTkEntry(frame_form, width=140, placeholder_text="0.00")
        self.entry_monto.grid(row=1, column=3, padx=(6, 14), pady=(0, 10), sticky="ew")

        # Navegación rápida con Enter
        self.entry_concepto.bind("<Return>", lambda _e: self.entry_destino.focus_set())
        self.entry_destino.bind("<Return>", lambda _e: self.entry_detalles.focus_set())
        self.entry_detalles.bind("<Return>", lambda _e: self.entry_monto.focus_set())
        self.entry_monto.bind("<Return>", lambda _e: self._agregar_o_actualizar_pago())

        frame_form_btns = ctk.CTkFrame(frame_form, fg_color="transparent")
        frame_form_btns.grid(row=2, column=0, columnspan=4, padx=14, pady=(0, 12), sticky="ew")

        self.btn_agregar = ctk.CTkButton(
            frame_form_btns,
            text="+ Agregar pago",
            width=150,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self._agregar_o_actualizar_pago,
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
        # Se muestra solo al editar

        ctk.CTkButton(
            frame_form_btns,
            text="Limpiar campos",
            width=120,
            fg_color="transparent",
            border_width=1,
            text_color="#374151",
            hover_color="#E5E7EB",
            command=self._limpiar_formulario,
        ).pack(side="left", padx=(10, 0))

        # 3. Tabla de pagos del mes
        frame_tabla = ctk.CTkFrame(self, corner_radius=10)
        frame_tabla.grid(row=2, column=0, padx=16, pady=8, sticky="nsew")
        frame_tabla.grid_columnconfigure(0, weight=1)
        frame_tabla.grid_rowconfigure(0, weight=1)

        estilo = ttk.Style()
        estilo.theme_use("clam")
        estilo.configure(
            "Pagos.Treeview",
            font=("Segoe UI", 10),
            rowheight=28,
            background="#FFFFFF",
            fieldbackground="#FFFFFF",
            foreground="#111827",
        )
        estilo.configure(
            "Pagos.Treeview.Heading",
            font=("Segoe UI", 10, "bold"),
            background="#1F4E78",
            foreground="#FFFFFF",
            relief="flat",
        )
        estilo.map("Pagos.Treeview", background=[("selected", "#DBEAFE")], foreground=[("selected", "#1E3A8A")])
        estilo.map("Pagos.Treeview.Heading", background=[("active", "#2F5597")])

        columnas = ("num", "concepto", "destino", "detalles", "monto")
        self.tabla = ttk.Treeview(
            frame_tabla,
            columns=columnas,
            show="headings",
            style="Pagos.Treeview",
            selectmode="browse",
        )
        self.tabla.heading("num", text="#")
        self.tabla.heading("concepto", text="CONCEPTO")
        self.tabla.heading("destino", text="DESTINO")
        self.tabla.heading("detalles", text="DETALLES")
        self.tabla.heading("monto", text="MONTO")

        self.tabla.column("num", width=45, minwidth=40, anchor="center", stretch=False)
        self.tabla.column("concepto", width=200, minwidth=120, anchor="w")
        self.tabla.column("destino", width=200, minwidth=120, anchor="w")
        self.tabla.column("detalles", width=320, minwidth=160, anchor="w")
        self.tabla.column("monto", width=130, minwidth=100, anchor="e", stretch=False)

        self.tabla.grid(row=0, column=0, padx=(12, 0), pady=12, sticky="nsew")
        self.tabla.bind("<Double-1>", lambda _e: self._iniciar_edicion())

        scroll_y = ttk.Scrollbar(frame_tabla, orient="vertical", command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=scroll_y.set)
        scroll_y.grid(row=0, column=1, padx=(0, 12), pady=12, sticky="ns")

        # Acciones sobre filas + Total
        frame_resumen = ctk.CTkFrame(frame_tabla, fg_color="transparent")
        frame_resumen.grid(row=1, column=0, columnspan=2, padx=12, pady=(0, 12), sticky="ew")
        frame_resumen.grid_columnconfigure(2, weight=1)

        ctk.CTkButton(
            frame_resumen,
            text="Editar seleccionado",
            width=145,
            fg_color="#2563EB",
            hover_color="#1D4ED8",
            command=self._iniciar_edicion,
        ).grid(row=0, column=0, padx=(0, 8), sticky="w")

        ctk.CTkButton(
            frame_resumen,
            text="Eliminar seleccionado",
            width=155,
            fg_color="#DC2626",
            hover_color="#B91C1C",
            command=self._eliminar_seleccionado,
        ).grid(row=0, column=1, sticky="w")

        self.lbl_contador = ctk.CTkLabel(
            frame_resumen,
            text="0 registros",
            font=ctk.CTkFont(size=13),
            text_color="#4B5563",
        )
        self.lbl_contador.grid(row=0, column=2, padx=16, sticky="e")

        self.lbl_total = ctk.CTkLabel(
            frame_resumen,
            text="TOTAL: $ 0.00",
            font=ctk.CTkFont(size=18, weight="bold"),
            text_color="#1F4E78",
        )
        self.lbl_total.grid(row=0, column=3, sticky="e")

        # 4. Barra inferior: estado + abrir + guardar en Excel
        frame_bottom = ctk.CTkFrame(self, corner_radius=10)
        frame_bottom.grid(row=3, column=0, padx=16, pady=(8, 16), sticky="ew")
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
                json.dumps({"carpeta_salida": str(self.carpeta_salida)}, indent=2, ensure_ascii=False),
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
        """Devuelve True si se puede continuar (guardando o descartando), False si cancela."""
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
        self._cargar_periodo_actual(confirmar_cambios=False)

    def _cargar_periodo_actual(self, confirmar_cambios: bool = False) -> None:
        self._cancelar_edicion()
        ruta = self._ruta_archivo_actual()
        try:
            self.pagos = cargar_pagos_excel(ruta)
        except Exception as exc:
            messagebox.showerror("Error al leer Excel", f"No se pudo leer el archivo:\n{exc}")
            self.pagos = []

        self.cambios_sin_guardar = False
        self._refrescar_tabla()
        if ruta.exists():
            self._actualizar_estado(f"Cargado desde Excel: {ruta} ({len(self.pagos)} registros)")
        else:
            self._actualizar_estado(f"Nuevo archivo mensual: {ruta} (aún no guardado)")

    def _recargar_excel_actual(self) -> None:
        if not self._confirmar_cambios_pendientes(
            "Tienes cambios sin guardar.\n¿Deseas guardarlos antes de recargar el Excel?"
        ):
            return
        self._cargar_periodo_actual(confirmar_cambios=False)

    def _cargar_excel_manual(self) -> None:
        if not self._confirmar_cambios_pendientes(
            "Tienes cambios sin guardar.\n¿Deseas guardarlos antes de abrir otro archivo Excel?"
        ):
            return

        ruta_str = filedialog.askopenfilename(
            title="Selecciona un archivo Excel de pagos",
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

        self._cargar_periodo_actual(confirmar_cambios=False)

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
        self._cargar_periodo_actual(confirmar_cambios=False)

    # ------------------------------------------------------------------
    # CRUD de pagos en memoria
    # ------------------------------------------------------------------
    def _agregar_o_actualizar_pago(self) -> None:
        concepto = self.entry_concepto.get().strip()
        destino = self.entry_destino.get().strip()
        detalles = self.entry_detalles.get().strip()
        monto_texto = self.entry_monto.get().strip()

        if not concepto:
            messagebox.showwarning("Campo requerido", "Por favor ingresa el CONCEPTO.")
            self.entry_concepto.focus_set()
            return
        if not destino:
            messagebox.showwarning("Campo requerido", "Por favor ingresa el DESTINO.")
            self.entry_destino.focus_set()
            return

        try:
            monto = parsear_monto(monto_texto)
        except ValueError as exc:
            messagebox.showwarning("Monto inválido", str(exc))
            self.entry_monto.focus_set()
            return

        nuevo_pago = Pago(
            concepto=concepto,
            destino=destino,
            detalles=detalles,
            monto=monto,
        )

        if self.indice_edicion is not None:
            self.pagos[self.indice_edicion] = nuevo_pago
            self._cancelar_edicion()
        else:
            self.pagos.append(nuevo_pago)
            self._limpiar_formulario()

        self.cambios_sin_guardar = True
        self._refrescar_tabla()
        self._actualizar_estado(
            f"Cambios sin guardar — Archivo destino: {self._ruta_archivo_actual().name}"
        )
        self.entry_concepto.focus_set()

    def _iniciar_edicion(self) -> None:
        seleccion = self.tabla.selection()
        if not seleccion:
            messagebox.showinfo("Seleccionar fila", "Selecciona un pago de la tabla para editar.")
            return

        idx = int(seleccion[0])
        pago = self.pagos[idx]
        self.indice_edicion = idx

        self._limpiar_formulario()
        self.entry_concepto.insert(0, pago.concepto)
        self.entry_destino.insert(0, pago.destino)
        self.entry_detalles.insert(0, pago.detalles)
        self.entry_monto.insert(0, f"{pago.monto:.2f}")

        self.btn_agregar.configure(text="Actualizar pago", fg_color="#D97706", hover_color="#B45309")
        self.btn_cancelar_edicion.pack(side="left", padx=(8, 0))
        self.entry_concepto.focus_set()

    def _cancelar_edicion(self) -> None:
        self.indice_edicion = None
        self.btn_agregar.configure(
            text="+ Agregar pago",
            fg_color=ctk.ThemeManager.theme["CTkButton"]["fg_color"],
            hover_color=ctk.ThemeManager.theme["CTkButton"]["hover_color"],
        )
        self.btn_cancelar_edicion.pack_forget()
        self._limpiar_formulario()

    def _eliminar_seleccionado(self) -> None:
        seleccion = self.tabla.selection()
        if not seleccion:
            messagebox.showinfo("Seleccionar fila", "Selecciona un pago de la tabla para eliminar.")
            return

        idx = int(seleccion[0])
        pago = self.pagos[idx]
        confirmar = messagebox.askyesno(
            "Eliminar pago",
            f"¿Eliminar el pago '{pago.concepto}' ({formatear_moneda(pago.monto)})?",
        )
        if not confirmar:
            return

        if self.indice_edicion == idx:
            self._cancelar_edicion()
        self.pagos.pop(idx)
        self.cambios_sin_guardar = True
        self._refrescar_tabla()
        self._actualizar_estado(
            f"Cambios sin guardar — Archivo destino: {self._ruta_archivo_actual().name}"
        )

    def _limpiar_formulario(self) -> None:
        self.entry_concepto.delete(0, "end")
        self.entry_destino.delete(0, "end")
        self.entry_detalles.delete(0, "end")
        self.entry_monto.delete(0, "end")

    def _refrescar_tabla(self) -> None:
        for item in self.tabla.get_children():
            self.tabla.delete(item)

        total = 0.0
        for idx, pago in enumerate(self.pagos):
            total += pago.monto
            self.tabla.insert(
                "",
                "end",
                iid=str(idx),
                values=(
                    idx + 1,
                    pago.concepto,
                    pago.destino,
                    pago.detalles,
                    formatear_moneda(pago.monto),
                ),
            )

        cantidad = len(self.pagos)
        texto_reg = "1 registro" if cantidad == 1 else f"{cantidad} registros"
        self.lbl_contador.configure(text=texto_reg)
        self.lbl_total.configure(text=f"TOTAL: {formatear_moneda(total)}")

    # ------------------------------------------------------------------
    # Guardar / Abrir Excel
    # ------------------------------------------------------------------
    def _guardar_excel(self, mostrar_aviso: bool = True) -> bool:
        anio, mes_num = self._obtener_periodo()
        ruta = self._ruta_archivo_actual()
        try:
            guardar_pagos_excel(ruta, self.pagos, anio, mes_num)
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
                f"Los pagos se guardaron en:\n{ruta}",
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
    app = RegistroPagosApp()
    app.mainloop()
