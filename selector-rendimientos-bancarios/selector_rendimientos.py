import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import sys
import re
import ctypes
import json
from datetime import datetime
from pathlib import Path

CFG = json.loads(Path(__file__).with_name("config.json").read_text(encoding="utf-8"))

# =============================
# Ocultar consola en Windows
# =============================
def hide_console():
    if sys.platform == "win32":
        try:
            ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
        except:
            pass

# =============================
# Configuración de columnas
# =============================
COLUMNAS_OBJETIVO = [
    "FONDO",
    "Nro. Cuenta Bancaria",
    "Nit",
    "Entidad",
    "Cod Fondo",
    "Cod Banco",
    "Valor Rdmtos"
]
COL_VALOR = "Valor Rdmtos"

# =============================
# Utilidades de limpieza
# =============================
def clean_nit_col(s: pd.Series) -> pd.Series:
    s = s.astype(str).str.replace(r"[.\-\s]", "", regex=True)
    s = s.where(s.str.len() > 0, other=pd.NA)
    return s

def coerce_numeric(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s, errors="coerce")

def clean_and_ffill_fondo(col: pd.Series) -> pd.Series:
    col = col.copy()
    col = col.apply(lambda x: x.strip() if isinstance(x, str) else x)
    col = col.replace(r"^\s*$", pd.NA, regex=True)
    col = col.ffill()
    return col

def make_unique(cols):
    seen = {}
    out = []
    for c in cols:
        base = str(c)
        if base in seen:
            seen[base] += 1
            out.append(f"{base}.{seen[base]}")
        else:
            seen[base] = 0
            out.append(base)
    return out

def pick_first_match(df_columns, target_name: str):
    tnorm = target_name.strip().lower().replace(" ", "")
    # Exacta
    for c in df_columns:
        base = str(c).split(".", 1)[0].strip().lower().replace(" ", "")
        if base == tnorm:
            return c
    # Parcial
    for c in df_columns:
        base = str(c).split(".", 1)[0].strip().lower().replace(" ", "")
        if tnorm in base or base in tnorm:
            return c
    return None

def extract_columns(df: pd.DataFrame, targets: list[str]) -> pd.DataFrame:
    data = {}
    print("\n📌 Mapeo de columnas detectadas:")
    for t in targets:
        real = pick_first_match(df.columns, CFG["columnas"][t])
        print(f" - {t} → {real}")
        data[t] = df[real] if real is not None else pd.Series([pd.NA] * len(df), index=df.index)
    out = pd.DataFrame(data, index=df.index)
    return out

# =============================
# Selector de FONDO
# =============================
class SelectorFondoCorte:
    def __init__(self, parent, fondos_en_orden):
        self.selection = None
        self.win = tk.Toplevel(parent)
        self.win.title("Seleccione el FONDO de corte")
        self.win.geometry("420x520")

        tk.Label(self.win, text="Seleccione hasta qué FONDO cortar:", font=("Arial", 11)).pack(pady=8)

        container = ttk.Frame(self.win); container.pack(fill="both", expand=True)
        canvas = tk.Canvas(container)
        sb = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        self.var = tk.StringVar()
        if fondos_en_orden:
            self.var.set("" if pd.isna(fondos_en_orden[-1]) else str(fondos_en_orden[-1]))

        for f in fondos_en_orden:
            txt = "" if pd.isna(f) else str(f)
            rb = tk.Radiobutton(inner, text=txt, variable=self.var, value=txt, anchor="w", justify="left")
            rb.pack(fill="x", padx=10, pady=2)

        btns = ttk.Frame(self.win); btns.pack(pady=10)
        ttk.Button(btns, text="Aceptar", command=self._accept).pack(side="left", padx=8)
        ttk.Button(btns, text="Cancelar", command=self._cancel).pack(side="left", padx=8)

        self.win.protocol("WM_DELETE_WINDOW", self._cancel)
        self.win.grab_set()
        self.win.wait_window()

    def _accept(self):
        val = self.var.get()
        if not val:
            messagebox.showwarning("Atención", "Debe seleccionar un FONDO de corte.")
            return
        self.selection = val
        self.win.destroy()

    def _cancel(self):
        self.selection = None
        self.win.destroy()

# =============================
# App principal
# =============================
class App:
    def __init__(self, root, df, col_valor):
        self.root = root
        self.root.title("Selector de Rendimientos Bancarios")
        self.root.geometry("1100x600")
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

        self.view_df = df.copy()
        self.col_valor = col_valor

        frame = ttk.Frame(root); frame.pack(fill="both", expand=True, padx=8, pady=6)
        self.tree = ttk.Treeview(frame, columns=COLUMNAS_OBJETIVO, show="headings")
        for c in COLUMNAS_OBJETIVO:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=150, anchor="center")

        vsb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self.tree.pack(fill="both", expand=True)

        btns = ttk.Frame(root); btns.pack(fill="x", padx=8, pady=8)
        ttk.Button(btns, text="Exportar", command=self.exportar).pack(side="right", padx=6)
        ttk.Button(btns, text="Salir", command=self.on_closing).pack(side="right", padx=6)

        self.reload_table()

    def reload_table(self):
        self.tree.delete(*self.tree.get_children())
        for idx in self.view_df.index:
            fila = self.view_df.loc[idx]
            vals = []
            for c in COLUMNAS_OBJETIVO:
                val = fila.get(c, "")
                vals.append("" if pd.isna(val) else str(val))
            self.tree.insert("", "end", values=vals)

    def exportar(self):
        sel = self.view_df.copy()

        # Limpieza y columnas adicionales
        if "Nit" in sel.columns:
            sel["Nit"] = clean_nit_col(sel["Nit"])
        sel["Concepto"] = sel[self.col_valor].apply(lambda x: CFG["concepto_positivo"] if float(x) > 0 else CFG["concepto_negativo"])
        sel["Descripción"] = CFG["descripcion"]
        sel[self.col_valor] = coerce_numeric(sel[self.col_valor]).abs()

        # Convertir Cod Fondo y Cod Banco a texto
        for col in ["Cod Banco", "Cod Fondo"]:
            if col in sel.columns:
                sel[col] = pd.to_numeric(sel[col], errors="coerce")
                sel[col] = sel[col].dropna().astype(int).astype(str).reindex(sel.index)

        # Crear nuevas columnas requeridas
        fecha_actual = datetime.now().strftime("%d/%m/%Y")
        sel["Fecha Nota"] = fecha_actual
        sel["Valor Base"] = 1
        sel["Porcentaje"] = 1

        # Reordenar y renombrar columnas según especificación
        columnas_finales = {
            "Cod Banco": "Banco",
            "Cod Fondo": "Cod Contabilidad",
            "Nro. Cuenta Bancaria": "Cuenta Bancaria",
            "Descripción": "Descripcion",
            "Concepto": "Concepto",
            "Nit": "Id Cliente",
            "Fecha Nota": "Fecha Nota",
            "Valor Rdmtos": "Valor",
            "Valor Base": "Valor Base",
            "Porcentaje": "Porcentaje"
        }

        sel_export = sel[list(columnas_finales.keys())].rename(columns=columnas_finales)

        # Exportar a Excel
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            title="Guardar archivo exportado"
        )
        if path:
            sel_export.to_excel(path, index=False)
            messagebox.showinfo("Éxito", f"Archivo exportado con éxito:\n{path}")

    def on_closing(self):
        self.root.destroy()
        sys.exit(0)

# =============================
# Main
# =============================
def main():
    hide_console()
    root = tk.Tk()
    root.withdraw()

    path = filedialog.askopenfilename(title="Seleccione el archivo Excel", filetypes=[("Excel", "*.xlsx *.xls")])
    if not path:
        root.destroy()
        return

    df = pd.read_excel(path, header=CFG["fila_encabezado"] - 1)
    df.columns = [str(c).strip() for c in df.columns]
    df.columns = make_unique(df.columns)

    if 0 in df.index:
        df = df.drop(index=0).reset_index(drop=True)

    col_fondo_real = pick_first_match(df.columns, CFG["columnas"]["FONDO"])
    if col_fondo_real is None:
        messagebox.showerror("Error", "No se encontró la columna FONDO.")
        root.destroy()
        return
    df[col_fondo_real] = clean_and_ffill_fondo(df[col_fondo_real])

    fondos_en_orden = list(dict.fromkeys(df[col_fondo_real].dropna().tolist()))
    if not fondos_en_orden:
        messagebox.showerror("Error", "No se encontraron valores en la columna FONDO.")
        root.destroy()
        return

    sel_fondo = SelectorFondoCorte(root, fondos_en_orden)
    if not sel_fondo.selection:
        root.destroy()
        return

    corte = sel_fondo.selection
    indices_corte = df.index[df[col_fondo_real] == corte]
    if len(indices_corte) == 0:
        messagebox.showwarning("Atención", f"No se encontró el FONDO '{corte}'.")
        root.destroy()
        return

    idx_last = indices_corte.max()
    df_cut = df.loc[:idx_last].reset_index(drop=True)

    # --- Extraer columnas objetivo ---
    dfb = extract_columns(df_cut, COLUMNAS_OBJETIVO).copy()
    dfb["Nit"] = clean_nit_col(dfb["Nit"])
    dfb[COL_VALOR] = coerce_numeric(dfb[COL_VALOR])
    dfb = dfb.dropna(subset=["Nit", COL_VALOR], how="any").reset_index(drop=True)

    # --- Filtrar y convertir Cod Fondo / Cod Banco ---
    for col in ["Cod Banco", "Cod Fondo"]:
        if col in dfb.columns:
            dfb[col] = pd.to_numeric(dfb[col], errors="coerce")
            dfb = dfb.dropna(subset=[col])
            dfb = dfb[dfb[col] != 0]
            dfb[col] = dfb[col].astype(int).astype(str)

    if dfb.empty:
        messagebox.showwarning("Aviso", "No quedaron filas después del filtrado por Cod Banco/Cod Fondo.")
        root.destroy()
        return

    root.destroy()
    app_root = tk.Tk()
    App(app_root, dfb, COL_VALOR)
    app_root.mainloop()

if __name__ == "__main__":
    main()
