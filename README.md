# Registro de Cobranzas Mensual para Excel

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)
![CustomTkinter](https://img.shields.io/badge/UI-CustomTkinter-1F4E78)
![openpyxl](https://img.shields.io/badge/Excel-openpyxl-217346?logo=microsoftexcel&logoColor=white)
![Plataforma](https://img.shields.io/badge/Plataforma-Windows-0078D6?logo=windows&logoColor=white)

Aplicación de escritorio sencilla y amigable pensada para facilitar la carga diaria de cobranzas y generar automáticamente planillas mensuales de Excel (`.xlsx`) con formato limpio, fórmulas de saldo y cálculo automático de totales.

---

## Características principales

- **Formulario completo de 12 columnas:** `N° Factura`, `Fecha`, `Cliente`, `Monto`, `Plazo Pago`, `Vencimiento`, `Fecha del Pago`, `Monto Pagado`, `Canje o NC`, `Saldo`, `Despacho y/o Recepción` y `Vendedor`.
- **Cálculos automáticos y signos reales:**
  - **Pesos sin decimales** (`$ 228,034`) y soporte de valores negativos manuales en *Monto $* (Notas de Crédito), *Monto pagado* y *Canje o N C*, igual que en la planilla original.
  - **Saldo:** se calcula automáticamente (`Monto + Monto pagado + Canje o N C`) y se guarda con fórmula real en Excel (`=+E8+I8+N(J8)`), soportando incluso texto en *Canje o N C*.
  - **Vencimiento:** al ingresar `Fecha` y `Plazo Pago` (en días o `Contado`), sugiere automáticamente la fecha de vencimiento y en Excel guarda la fórmula `=+C8+F8`.
  - **Vencidos resaltados en amarillo:** las facturas con saldo pendiente cuya fecha de vencimiento ya pasó se resaltan automáticamente en amarillo tanto en la app como en Excel.
- **Buscador y filtro rápido:** filtra al instante por `N° Factura`, `Cliente`, `Vendedor` o `Despacho`, o activa **"Solo con saldo pendiente"**.
- **Un archivo Excel por mes:** organiza los reportes con el formato `Cobranzas_YYYY-MM_Mes.xlsx` (ej. `Cobranzas_2026-12_Diciembre.xlsx`) para mantenerlos ordenados cronológicamente.
- **Carga automática de datos previos:** al abrir la app o cambiar de mes/año, carga en la tabla todas las cobranzas ya guardadas en el Excel de ese periodo para seguir agregando o editando sin perder información.
- **Edición y eliminación rápida:** doble clic sobre cualquier fila (o con los botones de acción) para corregir o eliminar registros, actualizando el resumen de **Monto**, **Pagado** y **Saldo Total** al instante.
- **Carpeta destino persistente:** recuerda automáticamente la última carpeta elegida mediante `config.json` (ignorado por Git).
- **Cargar Excel manual y recarga:** permite abrir cualquier archivo `.xlsx` existente para ver su contenido en la tabla o recargarlo si fue editado en Excel.

---

## Estructura del proyecto

```text
.
├── app.py                  # Interfaz de escritorio (CustomTkinter + tabla con scroll)
├── excel_manager.py        # Lectura y generación de planillas de cobranzas (.xlsx)
├── Iniciar_Cobranzas.bat   # Acceso directo para abrir la app sin ventana de consola
├── requirements.txt        # Dependencias de Python
├── .gitignore              # Excluye entorno virtual, compilados, config y .xlsx privados
└── README.md               # Documentación del proyecto
```

---

## Requisitos

- **Windows** 10 / 11
- **Python 3.10 o superior** (con `pip` y `tkinter` incluidos en el instalador oficial de Python)

---

## Instalación paso a paso

1. **Clona el repositorio:**
   ```powershell
   git clone https://github.com/MrSeewa/Herramienta-para-introducir-datos-en-excel.git
   cd Herramienta-para-introducir-datos-en-excel
   ```

2. **Crea y activa un entorno virtual:**
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

3. **Instala las dependencias:**
   ```powershell
   pip install -r requirements.txt
   ```

---

## Cómo usar la aplicación

### Opción rápida (Windows)
Haz **doble clic** en `Iniciar_Cobranzas.bat`. La aplicación se abrirá directamente sin mostrar la ventana negra de consola.

### Desde la terminal
```powershell
.\.venv\Scripts\python.exe app.py
```

### Flujo de trabajo diario
1. Selecciona el **Mes** y **Año** en la barra superior (por defecto el mes actual).
2. *(Opcional)* Haz clic en **Carpeta destino...** para elegir dónde guardar los archivos Excel (la app recordará tu elección).
3. Completa los campos de la cobranza (puedes avanzar con `Enter` o usar el botón **Fecha de hoy**) y pulsa **+ Agregar cobranza**.
4. Revisa las filas cargadas y los totales en la parte inferior. Haz **doble clic** en una fila para editarla o usa **Eliminar seleccionado**.
5. Haz clic en **Guardar en Excel** y, si lo deseas, en **Abrir Excel** para ver la planilla directamente.

---

## Formato del Excel generado (`Lista general`)

Cada archivo mensual replica la estructura de `Lista general` (ALFAPRODUCTS):

| Sección | Contenido |
| :--- | :--- |
| **Filas 2–5** | Título del mes y resumen superior: **Total Cuentas por cobrar** (`=SUM(K8:Kn)`), **Cheques por cobrar**, **Neto por cobrar** (`=I2-I3`) y **Vencidos** (`=SUMIFS(...)` contra fecha de corte en `J5`) |
| **Fila 7** | Encabezados en `B7:M7` con autofiltro y panel inmovilizado |
| **Filas 8..N** | Correlativo en `A` y registros en `B:M`, con fórmulas `=+C{fila}+F{fila}` (Vencimiento), `=+E{fila}+I{fila}+N(J{fila})` (Saldo) y resaltado amarillo automático en facturas vencidas |

---

## Generar ejecutable (`.exe`) para otro PC

Si quieres llevar la app a otra computadora **sin instalar Python ni escribir comandos allí**, compila el ejecutable una sola vez desde tu PC:

```powershell
.\.venv\Scripts\pip.exe install pyinstaller
.\.venv\Scripts\pyinstaller.exe --noconsole --onefile --collect-all customtkinter --name "RegistroCobranzas" app.py
```

El archivo quedará en `dist\RegistroCobranzas.exe`. Solo copia ese `.exe` al otro PC y ábrelo con doble clic.

---

## Privacidad

El archivo `.gitignore` está configurado para **no subir nunca** archivos `.xlsx`, la carpeta `reportes/` ni `config.json`, evitando que información real de cobranzas se publique accidentalmente en el repositorio.
