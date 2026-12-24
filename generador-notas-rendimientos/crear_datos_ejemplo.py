"""Crea un Excel con datos 100 % ficticios para probar el generador."""

import pandas as pd

detalle = pd.DataFrame({
    "Fecha": ["15/01/2026", "15/01/2026", "16/01/2026"],
    "NIT": [900000001, 900000002, 900000003],
    "1001-2001": [1000000, 500000, 750000],
    "1002-2002": [12500.50, -3200.00, 8100.25],
})

with pd.ExcelWriter("datos_ejemplo.xlsx") as writer:
    pd.DataFrame({"Nota": ["Datos ficticios"]}).to_excel(
        writer, sheet_name="Portada", index=False)
    detalle.to_excel(writer, sheet_name="Fondo A", index=False)

print("Creado datos_ejemplo.xlsx")
