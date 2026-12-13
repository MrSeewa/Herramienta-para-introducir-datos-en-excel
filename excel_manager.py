from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
import re
import unicodedata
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

# Encabezados exactos de la hoja "Lista general" (columnas B a M)
COLUMNAS_LISTA_GENERAL = [
    "N° Factura",
    "Fecha",
    "Cliente",
    "Monto $",
    "Plazo Pago",
    "Vencimiento",
    "Pagado el",
    "Monto pagado",
    "Canje o N C",
    "Saldo",
    "Despacho y/o recepción",
    "Vendedor",
]

VENDEDORES_HABITUALES = [
    "Oficina",
    "Diego Vargas",
    "Hardy Villarroel",
    "Pedro González",
    "Antonio Hidalgo",
    "David Gómez",
]

FILA_ENCABEZADOS = 7
FILA_INICIO_DATOS = 8


@dataclass
class Cobranza:
    nro_factura: str
    fecha: str
    cliente: str
    monto: float
    plazo_pago: str
    vencimiento: str
    fecha_pago: str
    monto_pagado: float
    canje_nc: str  # Puede ser monto numérico (ej. -48516) o texto (ej. "Canje total")
    saldo: float
    despacho_recepcion: str
    vendedor: str


def _normalizar_texto(texto: str) -> str:
    """Quita tildes, símbolos y espacios extra para comparar nombres de columnas."""
    sin_tildes = "".join(
        c for c in unicodedata.normalize("NFD", texto) if unicodedata.category(c) != "Mn"
    )
    return re.sub(r"[^a-z0-9]+", " ", sin_tildes.lower()).strip()


def parsear_monto_opcional(texto: str | float | int | None) -> Optional[float]:
    """Convierte texto/número a float (soporta negativos y formato chileno con puntos de miles)."""
    if texto is None:
        return None
    if isinstance(texto, (int, float)):
        return round(float(texto), 0)

    limpio = str(texto).strip().replace("$", "").replace(" ", "")
    if not limpio or limpio == "-":
        return None
    if not re.match(r"^-?[\d.,]+$", limpio):
        return None

    # En Chile los miles suelen ir con punto (ej. 228.034 o -1.500.000)
    if "," in limpio and "." in limpio:
        if limpio.rfind(",") > limpio.rfind("."):
            limpio = limpio.replace(".", "").replace(",", ".")
        else:
            limpio = limpio.replace(",", "")
    elif "." in limpio:
        partes = limpio.split(".")
        # Si todas las partes después de la primera tienen 3 dígitos, son separadores de miles
        if all(len(p) == 3 for p in partes[1:]):
            limpio = limpio.replace(".", "")
    elif "," in limpio:
        partes = limpio.split(",")
        if all(len(p) == 3 for p in partes[1:]):
            limpio = limpio.replace(",", "")
        elif len(partes) == 2 and len(partes[1]) <= 2:
            limpio = limpio.replace(",", ".")
        else:
            limpio = limpio.replace(",", "")

    try:
        return round(float(limpio), 0)
    except ValueError:
        return None


def parsear_fecha(fecha_str: str | datetime | date | None) -> Optional[date]:
    """Convierte texto de fecha o datetime a date."""
    if fecha_str is None:
        return None
    if isinstance(fecha_str, datetime):
        return fecha_str.date()
    if isinstance(fecha_str, date):
        return fecha_str

    texto = str(fecha_str).strip()
    if not texto:
        return None

    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%m-%y", "%d/%m/%y"):
        try:
            return datetime.strptime(texto, fmt).date()
        except ValueError:
            continue
    return None


def parsear_plazo_dias(plazo_str: str) -> Optional[int]:
    """Si el plazo es un número puro de días (ej. '30' o '30 días'), devuelve el entero."""
    texto = plazo_str.strip()
    if not texto:
        return None
    match = re.fullmatch(r"(\d+)(?:\s*d[ií]as?)?", texto, re.IGNORECASE)
    if match:
        return int(match.group(1))
    return None


def calcular_saldo(monto: float, monto_pagado: float, canje_nc: str) -> float:
    """Usa la misma regla de la planilla real: Saldo = Monto + Monto Pagado + Canje/NC."""
    canje_num = parsear_monto_opcional(canje_nc) or 0.0
    return round(monto + monto_pagado + canje_num, 0)


def calcular_vencimiento(fecha_str: str, plazo_str: str) -> Optional[str]:
    """Calcula vencimiento cuando hay fecha válida y plazo en días (o 'Contado')."""
    fecha_dt = parsear_fecha(fecha_str)
    if fecha_dt is None:
        return None

    plazo_limpio = plazo_str.strip()
    if not plazo_limpio:
        return None

    if plazo_limpio.lower() == "contado":
        return fecha_dt.strftime("%d-%m-%Y")

    dias = parsear_plazo_dias(plazo_limpio)
    if dias is None:
        return None

    venc = fecha_dt + timedelta(days=dias)
    return venc.strftime("%d-%m-%Y")


def esta_vencida(item: Cobranza, fecha_corte: Optional[date] = None) -> bool:
    """Devuelve True si la factura tiene saldo positivo y su fecha de vencimiento ya pasó."""
    if item.saldo <= 0:
        return False
    venc_dt = parsear_fecha(item.vencimiento)
    if venc_dt is None:
        return False
    corte = fecha_corte or date.today()
    return venc_dt < corte


def _formatear_celda_texto(valor) -> str:
    if valor is None:
        return ""
    if isinstance(valor, datetime):
        return valor.strftime("%d-%m-%Y")
    if isinstance(valor, date):
        return valor.strftime("%d-%m-%Y")
    return str(valor).strip()


def obtener_ruta_mensual(carpeta_salida: Path, anio: int, mes_num: int) -> Path:
    """Genera el nombre de archivo mensual ordenado cronológicamente."""
    nombre_mes = MESES[mes_num - 1]
    nombre_archivo = f"Cobranzas_{anio}-{mes_num:02d}_{nombre_mes}.xlsx"
    return carpeta_salida / nombre_archivo


def detectar_periodo_desde_nombre(ruta_archivo: Path) -> Optional[Tuple[int, int]]:
    """Extrae (anio, mes_num) si el archivo sigue el formato Cobranzas_YYYY-MM_*.xlsx."""
    match = re.search(r"(?:Cobranzas|Pagos)_(\d{4})-(\d{2})", ruta_archivo.name, re.IGNORECASE)
    if not match:
        return None
    anio = int(match.group(1))
    mes_num = int(match.group(2))
    if 1 <= mes_num <= 12:
        return anio, mes_num
    return None


# Alias normalizados para leer tanto la plantilla real de ALFAPRODUCTS como archivos mensuales
_ALIAS_COLUMNAS = {
    "nro_factura": {
        "n factura",
        "nro factura",
        "no factura",
        "numero factura",
        "factura",
        "n fact",
        "n de factura",
    },
    "fecha": {"fecha", "fecha factura", "fecha emision"},
    "cliente": {"cliente", "razon social", "nombre cliente"},
    "monto": {"monto", "monto total", "importe", "total factura"},
    "plazo_pago": {"plazo pago", "plazo de pago", "plazo", "condicion pago"},
    "vencimiento": {"vencimiento", "fecha vencimiento", "fecha de vencimiento"},
    "fecha_pago": {"pagado el", "fecha del pago", "fecha de pago", "fecha pago"},
    "monto_pagado": {"monto pagado", "pagado", "abono"},
    "canje_nc": {"canje o n c", "canje o nc", "canje nc", "canje", "nc", "nota de credito"},
    "saldo": {"saldo", "saldo pendiente"},
    "despacho_recepcion": {
        "despacho y o recepcion",
        "depacho y o recepcion",
        "despacho recepcion",
        "despacho",
        "recepcion",
    },
    "vendedor": {"vendedor", "ejecutivo", "comercial"},
}


def _seleccionar_hoja(wb):
    """Prioriza la hoja 'Lista general' si existe; si no, usa la hoja activa."""
    for nombre in wb.sheetnames:
        if _normalizar_texto(nombre) == "lista general":
            return wb[nombre]
    return wb.active


def _buscar_encabezados(ws) -> Tuple[int, dict[str, int]]:
    """Busca la fila de encabezados de cobranzas en las primeras 15 filas."""
    for fila in range(1, min(ws.max_row, 15) + 1):
        mapa: dict[str, int] = {}
        for col in range(1, min(ws.max_column, 25) + 1):
            val = ws.cell(row=fila, column=col).value
            if isinstance(val, str):
                norm = _normalizar_texto(val)
                for campo, aliases in _ALIAS_COLUMNAS.items():
                    if campo not in mapa and norm in aliases:
                        mapa[campo] = col
                        break
        if len(mapa) >= 4:
            return fila + 1, mapa

    # Fallback al formato de Lista general (columnas B..M, fila 8)
    return FILA_INICIO_DATOS, {
        "nro_factura": 2,
        "fecha": 3,
        "cliente": 4,
        "monto": 5,
        "plazo_pago": 6,
        "vencimiento": 7,
        "fecha_pago": 8,
        "monto_pagado": 9,
        "canje_nc": 10,
        "saldo": 11,
        "despacho_recepcion": 12,
        "vendedor": 13,
    }


def cargar_cobranzas_excel(ruta_archivo: Path) -> List[Cobranza]:
    """Lee las cobranzas existentes desde 'Lista general' (o la hoja activa)."""
    if not ruta_archivo.exists():
        return []

    wb = load_workbook(ruta_archivo, data_only=True)
    ws = _seleccionar_hoja(wb)

    fila_inicio, cols = _buscar_encabezados(ws)

    def leer(fila: int, campo: str):
        col = cols.get(campo)
        if not col:
            return None
        return ws.cell(row=fila, column=col).value

    cobranzas: List[Cobranza] = []
    filas_vacias_seguidas = 0

    for fila in range(fila_inicio, ws.max_row + 1):
        valores_raw = [leer(fila, c) for c in _ALIAS_COLUMNAS.keys()]

        if any(
            isinstance(v, str) and v.strip().upper() in {"TOTAL", "TOTALES"}
            for v in valores_raw[:4]
        ):
            break

        if all(v is None or (isinstance(v, str) and not v.strip()) for v in valores_raw):
            filas_vacias_seguidas += 1
            if filas_vacias_seguidas >= 3:
                break
            continue
        filas_vacias_seguidas = 0

        nro_factura = _formatear_celda_texto(leer(fila, "nro_factura"))
        fecha = _formatear_celda_texto(leer(fila, "fecha"))
        cliente = _formatear_celda_texto(leer(fila, "cliente"))
        monto = parsear_monto_opcional(leer(fila, "monto")) or 0.0
        plazo_pago = _formatear_celda_texto(leer(fila, "plazo_pago"))
        vencimiento = _formatear_celda_texto(leer(fila, "vencimiento"))
        fecha_pago = _formatear_celda_texto(leer(fila, "fecha_pago"))
        monto_pagado = parsear_monto_opcional(leer(fila, "monto_pagado")) or 0.0

        canje_raw = leer(fila, "canje_nc")
        if isinstance(canje_raw, (int, float)):
            canje_nc = "" if canje_raw == 0 else str(int(round(canje_raw)))
        else:
            canje_nc = _formatear_celda_texto(canje_raw)

        saldo_leido = parsear_monto_opcional(leer(fila, "saldo"))
        saldo = (
            saldo_leido
            if saldo_leido is not None
            else calcular_saldo(monto, monto_pagado, canje_nc)
        )

        despacho_recepcion = _formatear_celda_texto(leer(fila, "despacho_recepcion"))
        vendedor = _formatear_celda_texto(leer(fila, "vendedor"))

        cobranzas.append(
            Cobranza(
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
                despacho_recepcion=despacho_recepcion,
                vendedor=vendedor,
            )
        )

    wb.close()
    return cobranzas


def guardar_cobranzas_excel(
    ruta_archivo: Path,
    cobranzas: List[Cobranza],
    anio: int,
    mes_num: int,
) -> Path:
    """Genera un archivo mensual replicando el formato de 'Lista general' de ALFAPRODUCTS."""
    ruta_archivo.parent.mkdir(parents=True, exist_ok=True)
    nombre_mes = MESES[mes_num - 1]
    fecha_hoy = date.today()

    wb = Workbook()
    ws = wb.active
    ws.title = "Lista general"

    # Estilos
    fill_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    fill_vencido = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    fill_resumen = PatternFill(start_color="EEF2F7", end_color="EEF2F7", fill_type="solid")

    font_titulo = Font(name="Calibri", size=14, bold=True, color="1F4E78")
    font_resumen_lbl = Font(name="Calibri", size=11, bold=True, color="1F1F1F")
    font_resumen_val = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_datos = Font(name="Calibri", size=10, color="1F1F1F")
    font_correlativo = Font(name="Calibri", size=9, color="6B7280")

    borde_suave = Side(border_style="thin", color="D0D7DE")
    borde_oscuro = Side(border_style="thin", color="1F4E78")
    border_celda = Border(
        left=borde_suave, right=borde_suave, top=borde_suave, bottom=borde_suave
    )
    border_resumen = Border(
        left=borde_suave, right=borde_suave, top=borde_suave, bottom=borde_oscuro
    )

    formato_pesos = '"$" #,##0;-"$" #,##0;"$" 0'
    formato_fecha = "DD-MM-YYYY"

    ultima_fila = FILA_INICIO_DATOS + max(len(cobranzas), 1) - 1

    # --- Cabecera superior (Filas 2 a 6, réplica de Lista general) ---
    ws["C2"] = f"COBRANZA DE FACTURAS ALFAPRODUCTS - {nombre_mes.upper()} {anio}"
    ws["C2"].font = font_titulo

    ws["G2"] = "Total Cuentas por cobrar:"
    ws["G2"].font = font_resumen_lbl
    ws["I2"] = f"=SUM(K{FILA_INICIO_DATOS}:K{ultima_fila})" if cobranzas else 0
    ws["I2"].font = font_resumen_val
    ws["I2"].number_format = formato_pesos
    ws["I2"].fill = fill_resumen
    ws["I2"].border = border_celda

    ws["G3"] = "Cheques por cobrar:"
    ws["G3"].font = font_resumen_lbl
    ws["I3"] = 0
    ws["I3"].font = font_resumen_val
    ws["I3"].number_format = formato_pesos
    ws["I3"].fill = fill_resumen
    ws["I3"].border = border_celda

    ws["G4"] = "Neto por cobrar:"
    ws["G4"].font = font_resumen_lbl
    ws["I4"] = "=I2-I3"
    ws["I4"].font = font_resumen_val
    ws["I4"].number_format = formato_pesos
    ws["I4"].fill = fill_resumen
    ws["I4"].border = border_resumen

    ws["G5"] = "Vencidos:"
    ws["G5"].font = font_resumen_lbl
    ws["G5"].fill = fill_vencido
    ws["I5"] = (
        f'=SUMIFS(K{FILA_INICIO_DATOS}:K{ultima_fila},'
        f'G{FILA_INICIO_DATOS}:G{ultima_fila},"<"&J5,'
        f'K{FILA_INICIO_DATOS}:K{ultima_fila},">0")'
        if cobranzas
        else 0
    )
    ws["I5"].font = font_resumen_val
    ws["I5"].number_format = formato_pesos
    ws["I5"].fill = fill_vencido
    ws["I5"].border = border_celda

    ws["J5"] = fecha_hoy
    ws["J5"].number_format = formato_fecha
    ws["J5"].font = font_resumen_lbl
    ws["J5"].alignment = Alignment(horizontal="center", vertical="center")

    ws["F6"] = "Días"
    ws["F6"].font = Font(name="Calibri", size=9, italic=True, color="4B5563")
    ws["F6"].alignment = Alignment(horizontal="center")

    # --- Fila 7: Encabezados en B7:M7 ---
    ws.row_dimensions[FILA_ENCABEZADOS].height = 26
    for offset, titulo in enumerate(COLUMNAS_LISTA_GENERAL):
        col_idx = offset + 2  # Columna B = 2
        celda = ws.cell(row=FILA_ENCABEZADOS, column=col_idx, value=titulo)
        celda.font = font_header
        celda.fill = fill_header
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        celda.border = border_celda

    # --- Filas de datos (desde fila 8) ---
    for idx, item in enumerate(cobranzas):
        fila = FILA_INICIO_DATOS + idx
        ws.row_dimensions[fila].height = 21

        # Columna A: correlativo
        celda_corr = ws.cell(row=fila, column=1, value=idx + 1)
        celda_corr.font = font_correlativo
        celda_corr.alignment = Alignment(horizontal="center", vertical="center")

        # Columna B: N° Factura (número si es entero puro, o texto ej. "N/C 101")
        val_factura = int(item.nro_factura) if item.nro_factura.isdigit() else item.nro_factura

        # Columna C: Fecha (objeto date si es válida, o texto ej. "NULA")
        fecha_dt = parsear_fecha(item.fecha)
        val_fecha = fecha_dt if fecha_dt is not None else item.fecha

        # Columna F: Plazo Pago (entero si son días puros, o texto ej. "Contado")
        plazo_dias = parsear_plazo_dias(item.plazo_pago)
        val_plazo = plazo_dias if plazo_dias is not None else item.plazo_pago

        # Columna G: Vencimiento (fórmula =+C{f}+F{f} si Fecha y Plazo son válidos)
        venc_dt = parsear_fecha(item.vencimiento)
        if fecha_dt is not None and plazo_dias is not None:
            val_vencimiento = f"=+C{fila}+F{fila}"
        elif venc_dt is not None:
            val_vencimiento = venc_dt
        else:
            val_vencimiento = item.vencimiento

        # Columna H: Pagado el
        fecha_pago_dt = parsear_fecha(item.fecha_pago)
        val_fecha_pago = fecha_pago_dt if fecha_pago_dt is not None else item.fecha_pago

        # Columna I: Monto pagado (vacío si es 0 y sin fecha de pago, o numérico)
        val_pagado = item.monto_pagado if (item.monto_pagado != 0 or item.fecha_pago) else None

        # Columna J: Canje o N C (numérico si aplica, o texto ej. "Canje total")
        canje_num = parsear_monto_opcional(item.canje_nc)
        val_canje = canje_num if canje_num is not None else (item.canje_nc or None)

        # Columna K: Saldo (fórmula real compatible con texto en J)
        formula_saldo = f"=+E{fila}+I{fila}+N(J{fila})"

        valores_fila = [
            val_factura,              # B (2)
            val_fecha,                # C (3)
            item.cliente,             # D (4)
            item.monto,               # E (5)
            val_plazo,                # F (6)
            val_vencimiento,          # G (7)
            val_fecha_pago,           # H (8)
            val_pagado,               # I (9)
            val_canje,                # J (10)
            formula_saldo,            # K (11)
            item.despacho_recepcion,  # L (12)
            item.vendedor,            # M (13)
        ]

        es_vencida = esta_vencida(item, fecha_hoy)

        for offset, valor in enumerate(valores_fila):
            col_idx = offset + 2
            celda = ws.cell(row=fila, column=col_idx, value=valor)
            celda.font = font_datos
            celda.border = border_celda

            if es_vencida and col_idx <= 11:
                celda.fill = fill_vencido
            elif idx % 2 == 1:
                celda.fill = fill_zebra

            if col_idx in (5, 9, 11) or (col_idx == 10 and canje_num is not None):
                celda.number_format = formato_pesos
                celda.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx in (3, 7, 8):
                celda.number_format = formato_fecha
                celda.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx in (2, 6):
                celda.alignment = Alignment(horizontal="center", vertical="center")
            else:
                celda.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # Anchos de columna
    anchos = {
        "A": 6,   # Correlativo
        "B": 13,  # N° Factura
        "C": 13,  # Fecha
        "D": 30,  # Cliente
        "E": 15,  # Monto $
        "F": 12,  # Plazo Pago
        "G": 14,  # Vencimiento
        "H": 14,  # Pagado el
        "I": 15,  # Monto pagado
        "J": 15,  # Canje o N C
        "K": 15,  # Saldo
        "L": 34,  # Despacho y/o recepción
        "M": 18,  # Vendedor
    }
    for col_letra, ancho in anchos.items():
        ws.column_dimensions[col_letra].width = ancho

    ws.freeze_panes = f"B{FILA_INICIO_DATOS}"
    ws.auto_filter.ref = f"B{FILA_ENCABEZADOS}:M{max(ultima_fila, FILA_ENCABEZADOS)}"

    try:
        wb.save(ruta_archivo)
    except PermissionError as exc:
        raise PermissionError(
            f"No se pudo guardar '{ruta_archivo.name}'. "
            "Asegúrate de que el archivo no esté abierto en Excel."
        ) from exc

    return ruta_archivo
