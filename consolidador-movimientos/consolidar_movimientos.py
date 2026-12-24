import json
from pathlib import Path

import pandas as pd
import os
import re
import unicodedata
import tkinter as tk
from tkinter import filedialog, messagebox

# -----------------------------------------------------
# Seleccionar carpeta con los archivos de entrada
# -----------------------------------------------------
root = tk.Tk()
root.withdraw()
carpeta = filedialog.askdirectory(title="Seleccione la carpeta con los archivos de movimientos")

if not carpeta:
    messagebox.showerror("Error", "No se seleccionó ninguna carpeta de entrada.")
    raise SystemExit()

# -----------------------------------------------------
# Configuración
# -----------------------------------------------------
CFG = json.loads(Path(__file__).with_name("config.json").read_text(encoding="utf-8"))
COLUMNAS_OBJETIVO = CFG["columnas"]
PATRON_CUENTA = re.compile(CFG["patron_hoja"])
df_final = pd.DataFrame()

def normalizar(texto):
    if not isinstance(texto, str):
        return ""
    texto = texto.strip().lower()
    texto = unicodedata.normalize("NFKD", texto)
    texto = texto.encode("ascii", "ignore").decode("utf-8")
    return texto

# -----------------------------------------------------
# Procesar archivos
# -----------------------------------------------------
for archivo in os.listdir(carpeta):
    if archivo.endswith((".xlsx", ".xls", ".xlsm")):
        ruta = os.path.join(carpeta, archivo)
        print(f"\nProcesando: {archivo}")
        try:
            xls = pd.ExcelFile(ruta)
        except Exception as e:
            print(f"⚠️ No se pudo abrir {archivo}: {e}")
            continue

        for hoja in xls.sheet_names:
            match = PATRON_CUENTA.search(hoja)
            if not match:
                continue
            cuenta = match.group(1)

            try:
                df_raw = pd.read_excel(xls, sheet_name=hoja, header=None)
            except Exception as e:
                print(f"⚠️ Error leyendo hoja {hoja}: {e}")
                continue

            fila_encabezado = None
            for i, fila in df_raw.iterrows():
                fila_textos = [normalizar(str(x)) for x in fila]
                coincidencias = sum(1 for x in fila_textos if any(p in x for p in ["fecha", "detalle", "comprobante", "debito", "credito", "saldo"]))
                if coincidencias >= 3:
                    fila_encabezado = i
                    break

            if fila_encabezado is None:
                print(f"⚠️ No se encontró encabezado válido en hoja {hoja}.")
                continue

            df = pd.read_excel(xls, sheet_name=hoja, header=fila_encabezado)
            df.columns = [normalizar(c) for c in df.columns]
            print(f"✅ Encabezado detectado en fila {fila_encabezado} | columnas: {df.columns.tolist()}")

            cols_presentes = [c for c in COLUMNAS_OBJETIVO if c in df.columns]
            if len(cols_presentes) < CFG["minimo_columnas"]:
                print(f"⚠️ Hoja '{hoja}' no tiene suficientes columnas válidas, se omite.")
                continue

            df_sel = df[cols_presentes].copy()

            # --- 🔍 Filtrar solo filas con fechas válidas ---
            if "fecha" in df_sel.columns:
                df_sel["fecha_valida"] = pd.to_datetime(df_sel["fecha"], errors="coerce")
                df_sel = df_sel[~df_sel["fecha_valida"].isna()].drop(columns=["fecha_valida"])

            if df_sel.empty:
                print(f"⚠️ No se encontraron filas con fechas válidas en {hoja}.")
                continue

            df_sel.insert(0, "Cuenta Nro.", cuenta)
            df_sel.insert(0, "Archivo", archivo)
            df_final = pd.concat([df_final, df_sel], ignore_index=True)

# -----------------------------------------------------
# Guardar resultado solicitando nombre y ruta
# -----------------------------------------------------
if not df_final.empty:
    ruta_salida = filedialog.asksaveasfilename(
        title="Guardar consolidado como...",
        defaultextension=".xlsx",
        filetypes=[("Archivos Excel", "*.xlsx")],
        initialfile="Consolidado_Movimientos.xlsx"
    )

    if not ruta_salida:
        messagebox.showwarning("Cancelado", "No se seleccionó un nombre de archivo para guardar.")
        raise SystemExit()

    df_final.to_excel(ruta_salida, index=False)
    messagebox.showinfo("Proceso finalizado", f"Archivo consolidado guardado en:\n{ruta_salida}")
else:
    messagebox.showwarning("Sin datos", "No se encontraron hojas válidas.")
