# Registro de Pagos Mensual para Excel

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)
![CustomTkinter](https://img.shields.io/badge/UI-CustomTkinter-1F4E78)
![openpyxl](https://img.shields.io/badge/Excel-openpyxl-217346?logo=microsoftexcel&logoColor=white)
![Plataforma](https://img.shields.io/badge/Plataforma-Windows-0078D6?logo=windows&logoColor=white)

Aplicación de escritorio sencilla y amigable pensada para facilitar la carga diaria de pagos y generar automáticamente planillas mensuales de Excel (`.xlsx`) con formato limpio y cálculo automático del total.

---

## Características principales

- **Interfaz simple y rápida:** formulario enfocado en 4 campos esenciales (`CONCEPTO`, `DESTINO`, `DETALLES` y `MONTO`) con navegación mediante la tecla `Enter`.
- **Un archivo Excel por mes:** organiza los reportes automáticamente con el formato `Pagos_YYYY-MM_Mes.xlsx` (por ejemplo, `Pagos_2026-12_Diciembre.xlsx`) para mantenerlos ordenados cronológicamente.
- **Carga automática de datos previos:** al abrir la app o cambiar de mes/año, carga en la tabla todos los pagos ya guardados en el Excel de ese periodo para seguir agregando o editando sin perder información.
- **Edición y eliminación al instante:** doble clic sobre cualquier fila (o con los botones de acción) para corregir o eliminar registros, actualizando el **Total** en tiempo real.
- **Formato inteligente de montos:** acepta números con punto o coma decimal y símbolo de moneda (por ejemplo: `1500`, `1500.50`, `1500,50` o `$ 1.500,50`).
- **Excel listo para entregar o imprimir:** genera la planilla con encabezado del mes, tabla con colores sobrios, bordes, formato de moneda y una fila **TOTAL** con fórmula real `=SUM(...)`.
- **Carpeta destino persistente:** recuerda automáticamente la última carpeta elegida mediante `config.json` (archivo local ignorado por Git).
- **Cargar Excel manual y recarga:** permite abrir cualquier archivo `.xlsx` compatible para ver su contenido en la tabla o recargarlo si fue editado externamente.

---

## Estructura del proyecto

```text
.
├── app.py               # Interfaz de escritorio (CustomTkinter + tabla Treeview)
├── excel_manager.py     # Lectura y generación de archivos Excel (.xlsx) con openpyxl
├── Iniciar_Pagos.bat    # Acceso directo para abrir la app sin ventana de consola
├── requirements.txt     # Dependencias de Python
├── .gitignore           # Excluye entorno virtual, config local y archivos .xlsx privados
└── README.md            # Documentación del proyecto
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
Haz **doble clic** en `Iniciar_Pagos.bat`. La aplicación se abrirá directamente sin mostrar la ventana negra de consola.

### Desde la terminal
```powershell
.\.venv\Scripts\python.exe app.py
```

### Flujo de trabajo diario
1. Selecciona el **Mes** y **Año** en la barra superior (por defecto se selecciona el mes actual).
2. *(Opcional)* Haz clic en **Carpeta destino...** para elegir dónde se guardarán los archivos Excel (la app recordará tu elección la próxima vez).
3. Completa `CONCEPTO`, `DESTINO`, `DETALLES` y `MONTO`, y presiona `Enter` o **+ Agregar pago**.
4. Revisa los registros cargados y el **TOTAL** en la tabla central. Puedes hacer **doble clic** en una fila para editarla o usar **Eliminar seleccionado**.
5. Haz clic en **Guardar en Excel** para crear o actualizar el archivo del mes, y en **Abrir Excel** si quieres verlo directamente en Microsoft Excel.

> **Nota:** Si el archivo Excel está abierto en Microsoft Excel al momento de guardar, la app te avisará para que lo cierres antes de sobrescribirlo y así evitar errores.

---

## Formato del Excel generado

Cada archivo mensual incluye:

| Fila | Contenido |
| :--- | :--- |
| **Fila 1** | Título combinado: `REGISTRO DE PAGOS - <MES> <AÑO>` |
| **Fila 3** | Encabezados: `CONCEPTO` \| `DESTINO` \| `DETALLES` \| `MONTO` |
| **Filas 4..N** | Registros de pagos con formato de moneda `$#,##0.00` y sombreado alterno |
| **Última fila** | Etiqueta `TOTAL` y fórmula real `=SUM(D4:Dn)` con borde contable |

---

## Generar ejecutable (`.exe`) para otra PC (opcional)

Si quieres llevar la app a una computadora sin Python instalado, puedes empaquetarla con **PyInstaller**:

```powershell
.\.venv\Scripts\pip.exe install pyinstaller
.\.venv\Scripts\pyinstaller.exe --noconsole --onefile --collect-all customtkinter --name "RegistroPagos" app.py
```

El ejecutable quedará en la carpeta `dist\RegistroPagos.exe`.

---

## Privacidad

El archivo `.gitignore` está configurado para **no subir nunca** archivos `.xlsx`, la carpeta `reportes/` ni `config.json`, evitando que información real de pagos se publique accidentalmente en el repositorio.
