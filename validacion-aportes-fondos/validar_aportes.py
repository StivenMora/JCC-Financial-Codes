# ============================================================
#  IMPORTACIONES Y CONFIGURACIÓN INICIAL
# ============================================================

import json
from pathlib import Path
import pandas as pd                     # Manejo de DataFrames
import tkinter as tk                    # Creación de ventanas para selección de archivos
from tkinter import filedialog, simpledialog
import os                               # Lectura de rutas del sistema
import tempfile                          # Creación de archivos temporales
import win32com.client as win32          # Control de Excel para convertir XLS a XLSX
from openpyxl import load_workbook       # Manejo de archivos XLSX
from datetime import datetime            # Manejo de fechas

"""
Este bloque importa todas las librerías necesarias para:
✔ Procesamiento de datos (pandas)
✔ Interacción gráfica con el usuario (tkinter)
✔ Control automático de Excel (win32com)
✔ Lectura/escritura de archivos .xlsx (openpyxl)
✔ Manejo de fechas (datetime)
"""


# ============================================================
#  CONFIGURACIONES DE HOJAS Y DICCIONARIOS DE HOMOLOGACIÓN
# ============================================================

CFG = json.loads(Path(__file__).with_name("config.json").read_text(encoding="utf-8"))

# Diccionario para homologar nombres de fondos en ARCHIVOS DE INVERSIONISTAS
REEMPLAZOS_INVERSIONISTAS = CFG["homologacion_inversionistas"]

# Diccionario para homologación en ARCHIVO DE BALANCE
REEMPLAZOS_BALANCE = CFG["homologacion_balance"]

"""
Este bloque define:
✔ Diccionarios de reemplazo para homologar nombres de fondos
"""


# ============================================================
#  SECCIÓN DE SELECCIÓN DE ARCHIVOS
# ============================================================

root = tk.Tk()                  # Crea ventana base
root.withdraw()                 # Oculta la ventana para no mostrar GUI vacía

# Selección de archivos de inversionistas (.xls)
archivos = filedialog.askopenfilenames(
    title="Seleccione los archivos de Saldo Inversionistas (.xls)",
    filetypes=[("Archivos Excel 97-2003", "*.xls")]
)

if not archivos:
    raise ValueError("No se seleccionaron archivos de Inversionistas.")

# Selección archivo subfondos
archivo_subfondos = filedialog.askopenfilename(
    title="Seleccione el archivo de Consulta Cierres (.xlsx)",
    filetypes=[("Archivos Excel", "*.xlsx")]
)

if not archivo_subfondos:
    raise ValueError("No se seleccionó el archivo de Subfondos.")

# Selección archivo balance
archivo_balance = filedialog.askopenfilename(
    title="Seleccione el archivo de Balance de Fondos (.xlsx)",
    filetypes=[("Archivos Excel", "*.xlsx")]
)

if not archivo_balance:
    raise ValueError("No se seleccionó el archivo de Balance.")

# Selección archivo validaciones
archivo_validaciones = filedialog.askopenfilename(
    title="Seleccione el archivo VALIDACIONES DE APORTES (.xlsx)",
    filetypes=[("Archivos Excel", "*.xlsx")]
)

if not archivo_validaciones:
    raise ValueError("No se seleccionó el archivo de validaciones.")

# Selección carpeta salida
carpeta_salida = filedialog.askdirectory(title="Seleccione la carpeta para guardar resultados")

if not carpeta_salida:
    raise ValueError("No se seleccionó carpeta de salida.")

"""
DOCSTRING DE LA SECCIÓN:
------------------------
Este bloque solicita al usuario, mediante ventanas emergentes:

1. Archivos de inversionistas (formato .xls)
2. Archivo de Subfondos
3. Archivo de Balance contable
4. Archivo de Validaciones
5. Carpeta de salida

Si cualquiera no se selecciona, se aborta el proceso.

Resultado:
✔ Rutas de entrada validadas
✔ Preparación para procesamiento posterior
"""


# ============================================================
#  PARTE 1 — PROCESAR ARCHIVOS DE INVERSIONISTAS
# ============================================================

excel = win32.Dispatch("Excel.Application")   # Abrimos Excel mediante COM
temp_files = []                                # Lista donde guardaremos versiones .xlsx temporales

try:
    for archivo in archivos:
        wb = excel.Workbooks.Open(archivo)     # Abre cada XLS en Excel real

        # Definimos ruta temporal donde se guardará como XLSX
        temp_path = os.path.join(
            tempfile.gettempdir(), 
            os.path.basename(archivo) + ".xlsx"
        )

        wb.SaveAs(temp_path, FileFormat=51)    # FileFormat=51 → XLSX
        wb.Close()                             # Cerrar archivo
        temp_files.append(temp_path)           # Agregar ruta a lista

    # Leer cada archivo temporal y concatenarlo
    df_unido = pd.concat(
        [pd.read_excel(f, engine="openpyxl", header=CFG["fila_encabezado_inversionistas"] - 1) for f in temp_files],
        ignore_index=True
    )

    # Agrupar por fondo → suma de saldos
    df_sumas_totales = df_unido.groupby("Fondo", as_index=False)["Saldo"].sum()

    # Aplicar homologaciones
    df_sumas_totales = df_sumas_totales.replace(REEMPLAZOS_INVERSIONISTAS)

finally:
    excel.Quit()   # Siempre cerramos Excel aunque haya error

"""
DOCSTRING PARTE 1:
------------------
Este bloque realiza:

1. Conversión de todos los archivos .xls a .xlsx mediante Excel real.
2. Unión de todos los archivos en un solo DataFrame.
3. Suma total de saldos por Fondo.
4. Homologación de nombres según reglas de negocio.

Salida:
✔ df_sumas_totales → contiene Fondo y Saldo Total
"""


# ============================================================
#  PARTE 2 — PROCESAR SUBFONDOS
# ============================================================

df_subfondos = pd.read_excel(archivo_subfondos)

df_subfondos = df_subfondos.rename(columns={"Sldo. Final": "Saldo"})  # Renombrar columna estándar

df_subfondos = df_subfondos.replace(REEMPLAZOS_INVERSIONISTAS)        # Homologar nombres

"""
DOCSTRING PARTE 2:
------------------
Este bloque:

1. Lee archivo de subfondos
2. Renombra "Sldo. Final" a "Saldo"
3. Homologa nombres de fondos

Salida:
✔ df_subfondos → listo para cruzarse en validaciones
"""


# ============================================================
#  PARTE 3 — PROCESAR BALANCE CONTABLE
# ============================================================

df = pd.read_excel(archivo_balance)

# Seleccionar solo cuentas Activo y Patrimonio
df_filtrado = df[df['Nombre_Cuenta'].astype(str).str.strip().str.upper().isin(['ACTIVO', 'PATRIMONIO'])]

df_filtrado1 = df_filtrado[['Nombre_Compañia', 'Nombre_Cuenta', 'Saldo_Final']]

df_filtrado1 = df_filtrado1.replace(REEMPLAZOS_BALANCE)

# Normalizar nombres
df_filtrado1['Nombre_Cuenta'] = df_filtrado1['Nombre_Cuenta'].astype(str).str.strip().str.upper()

# Pivot: una fila por fondo con columnas ACTIVO y PATRIMONIO
df_pivot = df_filtrado1.pivot_table(
    index='Nombre_Compañia',
    columns='Nombre_Cuenta',
    values='Saldo_Final',
    aggfunc='first'
).reset_index()

df_pivot.columns.name = None

for col in ['ACTIVO', 'PATRIMONIO']:
    if col not in df_pivot.columns:
        df_pivot[col] = 0

df_pivot['PATRIMONIO'] = df_pivot['PATRIMONIO'].abs()

# Renombrar columnas
df_pivot = df_pivot.rename(columns={
    'Nombre_Compañia': 'Fondo',
    'ACTIVO': 'Valor activo',
    'PATRIMONIO': 'Patrimonio Contable'
})

"""
DOCSTRING PARTE 3:
------------------
Este bloque:

1. Filtra solo las cuentas ACTIVO y PATRIMONIO del Balance.
2. Crea una tabla pivot donde cada fondo tiene sus valores.
3. Convierte patrimonio a valor absoluto.
4. Homologa nombres.
5. Renombra columnas a estándar.

Salida:
✔ df_pivot → contiene Fondo, Valor Activo, Patrimonio Contable
"""


# ============================================================
#  PARTE 4 — UNIFICACIÓN GENERAL
# ============================================================

df_totales_merge = pd.merge(
    df_sumas_totales.rename(columns={"Saldo": "Total"}),
    df_pivot,
    on="Fondo",
    how="left"
)[["Fondo", "Total", "Valor activo", "Patrimonio Contable"]]

"""
DOCSTRING PARTE 4:
------------------
El Merge final une:

- Total Inversionistas
- Valor Activo
- Patrimonio Contable

Resultado:
✔ df_totales_merge → DataFrame consolidado listo para escritura en VALIDACIONES
"""


# ============================================================
#  PARTE 5 — RELLENAR ARCHIVO DE VALIDACIONES
# ============================================================

wb = load_workbook(archivo_validaciones)

# Solicitar fecha al usuario
fecha_str = simpledialog.askstring("Fecha a usar", "Ingrese la fecha en formato dd/mm/yyyy:")

if not fecha_str:
    raise ValueError("No se ingresó ninguna fecha.")

try:
    fecha_usuario = datetime.strptime(fecha_str, "%d/%m/%Y").date()
except ValueError:
    raise ValueError("Formato de fecha inválido. Use dd/mm/yyyy.")

# Ciclo por cada fondo
for fondo in df_totales_merge["Fondo"].unique():

    if fondo in wb.sheetnames:             # Solo si la hoja existe
        ws = wb[fondo]

        # Buscar columna FECHA
        col_fecha = None
        for idx, cell in enumerate(ws[1], start=1):
            if str(cell.value).strip().upper() == "FECHA":
                col_fecha = idx
                break

        if not col_fecha:
            continue

        # Buscar LA FILA EXACTA que coincide con la fecha solicitada
        fila_target = None
        for row in range(2, ws.max_row + 1):
            val = ws.cell(row=row, column=col_fecha).value

            if isinstance(val, datetime):
                val = val.date()

            if val == fecha_usuario:
                fila_target = row
                break

        if not fila_target:
            continue

        # Obtener datos del fondo
        datos_fondo = df_totales_merge[df_totales_merge["Fondo"] == fondo].iloc[0]

        mapping = {
            "Patrimonio Contable": datos_fondo["Patrimonio Contable"],
            "Valor activo": datos_fondo["Valor activo"],
            "Contable Inversionistas": datos_fondo["Total"]
        }

        # Asignación automática por encabezado
        for col_idx, cell in enumerate(ws[1], start=1):
            if cell.value in mapping:
                ws.cell(row=fila_target, column=col_idx).value = mapping[cell.value]

        # Subfondos
        subfondos_fondo = df_subfondos[df_subfondos["Fondo"] == fondo]

        for col_idx, cell in enumerate(ws[1], start=1):
            if cell.value in subfondos_fondo["SubFondo"].values:
                valor_subfondo = subfondos_fondo[
                    subfondos_fondo["SubFondo"] == cell.value
                ]["Saldo"].values[0]

                ws.cell(row=fila_target, column=col_idx).value = valor_subfondo


# Guardar cambios
wb.save(archivo_validaciones)

print(f"✅ Proceso finalizado. Archivo validaciones actualizado: {archivo_validaciones}")

"""
DOCSTRING PARTE 5:
------------------
Este bloque:

1. Solicita la fecha al usuario.
2. Recorre cada fondo en el archivo de VALIDACIONES.
3. Ubica la columna FECHA en la hoja correspondiente.
4. Encuentra la fila exacta que coincide con la fecha ingresada.
5. Escribe:
   ✔ Patrimonio Contable   
   ✔ Valor Activo  
   ✔ Total Inversionistas  
6. Luego llena dinámicamente todos los Subfondos.

Salida final:
✔ Archivo VALIDACIONES actualizado fondo por fondo
✔ Mensaje final indicando éxito del proceso
"""
