"""Genera notas contables a partir de un Excel de rendimientos externos.

Los parámetros se definen en config.json (valores de ejemplo ficticios).
"""

import json
import re
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog

import pandas as pd

CFG = json.loads(Path(__file__).with_name("config.json").read_text(encoding="utf-8"))

# Encabezados CODIGO-CUENTA, p. ej. "123-456" o "1001.0-2005.0"
PATRON_PAR = re.compile(r"^\s*\d+(?:\.\d+)?\s*-\s*\d+(?:\.\d+)?\s*$")

MESES = [
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre",
]

COLUMNAS_SALIDA = [
    "Banco", "Cod Contabilidad", "Cuenta Banco", "Descripcion",
    "Concepto", "Id Cliente", "Fecha Nota",
    "Valor", "Valor Base", "Porcentaje",
]


# ---------- Lógica ----------

def limpiar_codigo(valor):
    """Elimina decimales residuales de un código ('123.0' -> '123')."""
    return re.sub(r"\.\d+$", "", str(valor).strip())


def formatear_descripcion(fecha):
    return CFG["descripcion"].format(
        dia=fecha.day, mes=MESES[fecha.month - 1], anio=fecha.year)


def columnas_de_referencia(encabezados):
    """Devuelve la segunda columna de cada par CODIGO-CUENTA detectado."""
    pares = [h for h in encabezados if PATRON_PAR.match(str(h))]
    return pares[1::2]


def generar_registros(ruta, fecha_busqueda, fecha_nota):
    """Recorre las hojas (omite las portadas) y arma los registros contables."""
    descripcion = formatear_descripcion(fecha_nota)
    fecha_nota_str = fecha_nota.strftime("%Y%m%d")
    registros = []

    with pd.ExcelFile(ruta) as xls:
        for hoja in xls.sheet_names[CFG["hojas_a_omitir"]:]:
            df = pd.read_excel(xls, sheet_name=hoja)
            df.columns = [str(c).strip() for c in df.columns]
            col_nit = next((c for c in df.columns if c.lower() == CFG["columna_nit"].lower()), None)
            if df.empty or CFG["columna_fecha"] not in df.columns or col_nit is None:
                continue

            fechas = pd.to_datetime(
                df[CFG["columna_fecha"]], format="%d/%m/%Y", errors="coerce"
            ).dt.normalize()
            columnas = columnas_de_referencia(df.columns)

            for _, fila in df[fechas == fecha_busqueda].iterrows():
                for col in columnas:
                    try:
                        valor = float(fila[col])
                    except (TypeError, ValueError):
                        continue
                    if pd.isna(valor):
                        continue

                    codigo, cuenta = map(limpiar_codigo, col.split("-"))
                    conceptos = CFG["conceptos_positivos" if valor >= 0
                                    else "conceptos_negativos"]
                    for concepto in conceptos:
                        registros.append([
                            CFG["codigo_banco"], codigo, cuenta, descripcion,
                            concepto, fila[col_nit], fecha_nota_str,
                            abs(valor), 1, 1,
                        ])

    return pd.DataFrame(registros, columns=COLUMNAS_SALIDA)


# ---------- Interfaz ----------

def pedir_fecha(titulo):
    texto = simpledialog.askstring(titulo, "Ingrese la fecha (dd/mm/aaaa):")
    if not texto:
        return None
    try:
        return pd.to_datetime(texto.strip(), format="%d/%m/%Y")
    except ValueError:
        messagebox.showerror("Error", "Formato inválido. Use dd/mm/aaaa.")
        return None


def main():
    root = tk.Tk()
    root.withdraw()

    ruta = filedialog.askopenfilename(
        title="Seleccione el archivo Excel de rendimientos externos",
        filetypes=[("Archivos Excel", "*.xlsx *.xls")],
    )
    if not ruta:
        messagebox.showwarning("Aviso", "No se seleccionó archivo.")
        return

    fecha_busqueda = pedir_fecha("Fecha de búsqueda")
    if fecha_busqueda is None:
        return

    if messagebox.askyesno("Fecha de nota", "¿Desea usar la fecha de hoy?"):
        fecha_nota = datetime.today()
    else:
        fecha_nota = pedir_fecha("Fecha de nota")
    if fecha_nota is None:
        return

    resultado = generar_registros(ruta, fecha_busqueda, fecha_nota)
    if resultado.empty:
        messagebox.showwarning("Sin datos", "No se encontraron registros válidos.")
        return

    destino = filedialog.asksaveasfilename(
        title="Guardar archivo como",
        defaultextension=".xlsx",
        filetypes=[("Archivo Excel", "*.xlsx")],
        initialfile="RESULTADO.xlsx",
    )
    if not destino:
        messagebox.showinfo("Cancelado", "No se guardó ningún archivo.")
        return

    resultado.to_excel(destino, index=False)
    messagebox.showinfo(
        "Proceso finalizado",
        f"Archivo generado:\n{destino}\nTotal de registros: {len(resultado)}",
    )


if __name__ == "__main__":
    main()
