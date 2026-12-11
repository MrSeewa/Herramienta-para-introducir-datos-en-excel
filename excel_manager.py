from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import re
from typing import List, Optional, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


MESES = [
    "Enero",
    "Febrero",
    "Marzo",
    "Abril",
    "Mayo",
    "Junio",
    "Julio",
    "Agosto",
    "Septiembre",
    "Octubre",
    "Noviembre",
    "Diciembre",
]

COLUMNAS = ["CONCEPTO", "DESTINO", "DETALLES", "MONTO"]
FILA_ENCABEZADOS = 3
FILA_INICIO_DATOS = 4


@dataclass
class Pago:
    concepto: str
    destino: str
    detalles: str
    monto: float


def obtener_ruta_mensual(carpeta_salida: Path, anio: int, mes_num: int) -> Path:
    """Genera el nombre de archivo mensual ordenado cronológicamente."""
    nombre_mes = MESES[mes_num - 1]
    nombre_archivo = f"Pagos_{anio}-{mes_num:02d}_{nombre_mes}.xlsx"
    return carpeta_salida / nombre_archivo


def detectar_periodo_desde_nombre(ruta_archivo: Path) -> Optional[Tuple[int, int]]:
    """Extrae (anio, mes_num) si el archivo sigue el formato Pagos_YYYY-MM_*.xlsx."""
    match = re.search(r"Pagos_(\d{4})-(\d{2})", ruta_archivo.name, re.IGNORECASE)
    if not match:
        return None
    anio = int(match.group(1))
    mes_num = int(match.group(2))
    if 1 <= mes_num <= 12:
        return anio, mes_num
    return None


def _buscar_encabezados(ws) -> Tuple[int, dict[str, int]]:
    """Busca la fila de encabezados CONCEPTO/DESTINO/DETALLES/MONTO en las primeras 15 filas."""
    objetivo = {"CONCEPTO", "DESTINO", "DETALLES", "MONTO"}
    for fila in range(1, min(ws.max_row, 15) + 1):
        mapa: dict[str, int] = {}
        for col in range(1, min(ws.max_column, 15) + 1):
            val = ws.cell(row=fila, column=col).value
            if isinstance(val, str):
                clave = val.strip().upper()
                if clave in objetivo:
                    mapa[clave] = col
        if len(mapa) == len(objetivo):
            return fila + 1, mapa

    # Fallback al formato estándar de la app
    return FILA_INICIO_DATOS, {
        "CONCEPTO": 1,
        "DESTINO": 2,
        "DETALLES": 3,
        "MONTO": 4,
    }


def cargar_pagos_excel(ruta_archivo: Path) -> List[Pago]:
    """Lee los pagos existentes de un archivo Excel para mostrarlos y continuar editándolos."""
    if not ruta_archivo.exists():
        return []

    wb = load_workbook(ruta_archivo, data_only=True)
    ws = wb.active

    fila_inicio, cols = _buscar_encabezados(ws)
    col_c = cols["CONCEPTO"]
    col_d = cols["DESTINO"]
    col_det = cols["DETALLES"]
    col_m = cols["MONTO"]

    pagos: List[Pago] = []
    for fila in range(fila_inicio, ws.max_row + 1):
        concepto = ws.cell(row=fila, column=col_c).value
        destino = ws.cell(row=fila, column=col_d).value
        detalles = ws.cell(row=fila, column=col_det).value
        monto = ws.cell(row=fila, column=col_m).value

        # Detener al llegar a la fila TOTAL
        if (
            concepto is None
            and destino is None
            and isinstance(detalles, str)
            and detalles.strip().upper() == "TOTAL"
        ):
            break

        if isinstance(concepto, str) and concepto.strip().upper() == "TOTAL":
            break

        if concepto is None and destino is None and detalles is None and monto is None:
            break

        try:
            if isinstance(monto, str):
                limpio = monto.strip().replace("$", "").replace(" ", "").replace(",", "")
                monto_val = float(limpio) if limpio else 0.0
            else:
                monto_val = float(monto) if monto is not None else 0.0
        except (TypeError, ValueError):
            monto_val = 0.0

        pagos.append(
            Pago(
                concepto="" if concepto is None else str(concepto),
                destino="" if destino is None else str(destino),
                detalles="" if detalles is None else str(detalles),
                monto=monto_val,
            )
        )

    wb.close()
    return pagos


def guardar_pagos_excel(
    ruta_archivo: Path,
    pagos: List[Pago],
    anio: int,
    mes_num: int,
) -> Path:
    """Guarda la lista de pagos en un archivo Excel formateado con fórmula TOTAL."""
    ruta_archivo.parent.mkdir(parents=True, exist_ok=True)
    nombre_mes = MESES[mes_num - 1]

    wb = Workbook()
    ws = wb.active
    ws.title = f"{nombre_mes} {anio}"

    # Estilos
    fill_titulo = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_header = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    fill_zebra = PatternFill(start_color="F4F7FB", end_color="F4F7FB", fill_type="solid")
    fill_total = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

    font_titulo = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_datos = Font(name="Calibri", size=11, color="1F1F1F")
    font_total = Font(name="Calibri", size=11, bold=True, color="1F4E78")

    borde_suave = Side(border_style="thin", color="D0D7DE")
    borde_oscuro = Side(border_style="thin", color="1F4E78")
    borde_doble = Side(border_style="double", color="1F4E78")

    border_celda = Border(
        left=borde_suave, right=borde_suave, top=borde_suave, bottom=borde_suave
    )
    border_total = Border(
        top=borde_oscuro, bottom=borde_doble, left=borde_suave, right=borde_suave
    )

    # Título
    ws.merge_cells("A1:D1")
    celda_titulo = ws["A1"]
    celda_titulo.value = f"REGISTRO DE PAGOS - {nombre_mes.upper()} {anio}"
    celda_titulo.font = font_titulo
    celda_titulo.fill = fill_titulo
    celda_titulo.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 10

    # Encabezados
    ws.row_dimensions[FILA_ENCABEZADOS].height = 24
    for col_idx, titulo in enumerate(COLUMNAS, start=1):
        celda = ws.cell(row=FILA_ENCABEZADOS, column=col_idx, value=titulo)
        celda.font = font_header
        celda.fill = fill_header
        celda.alignment = Alignment(horizontal="center", vertical="center")
        celda.border = border_celda

    # Filas de datos
    for idx, pago in enumerate(pagos):
        fila = FILA_INICIO_DATOS + idx
        ws.row_dimensions[fila].height = 21
        valores = [pago.concepto, pago.destino, pago.detalles, pago.monto]

        for col_idx, valor in enumerate(valores, start=1):
            celda = ws.cell(row=fila, column=col_idx, value=valor)
            celda.font = font_datos
            celda.border = border_celda
            if idx % 2 == 1:
                celda.fill = fill_zebra

            if col_idx == 4:
                celda.number_format = "$#,##0.00"
                celda.alignment = Alignment(horizontal="right", vertical="center")
            else:
                celda.alignment = Alignment(
                    horizontal="left", vertical="center", wrap_text=True
                )

    # Fila de TOTAL
    fila_total = FILA_INICIO_DATOS + len(pagos)
    ws.row_dimensions[fila_total].height = 25

    for col_idx in range(1, 5):
        celda = ws.cell(row=fila_total, column=col_idx)
        celda.fill = fill_total
        celda.border = border_total
        celda.font = font_total

    celda_etiqueta_total = ws.cell(row=fila_total, column=3, value="TOTAL")
    celda_etiqueta_total.alignment = Alignment(horizontal="right", vertical="center")

    celda_suma = ws.cell(row=fila_total, column=4)
    if pagos:
        ultima_fila_datos = FILA_INICIO_DATOS + len(pagos) - 1
        celda_suma.value = f"=SUM(D{FILA_INICIO_DATOS}:D{ultima_fila_datos})"
    else:
        celda_suma.value = 0
    celda_suma.number_format = "$#,##0.00"
    celda_suma.alignment = Alignment(horizontal="right", vertical="center")

    # Anchos de columna y congelar encabezados
    anchos = {"A": 26, "B": 26, "C": 44, "D": 18}
    for col_letra, ancho in anchos.items():
        ws.column_dimensions[col_letra].width = ancho

    ws.freeze_panes = f"A{FILA_INICIO_DATOS}"

    try:
        wb.save(ruta_archivo)
    except PermissionError as exc:
        raise PermissionError(
            f"No se pudo guardar '{ruta_archivo.name}'. "
            "Asegúrate de que el archivo no esté abierto en Excel."
        ) from exc

    return ruta_archivo
