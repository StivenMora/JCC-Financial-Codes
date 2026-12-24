# Generador de notas contables de rendimientos

Automatiza la conversión de un Excel de rendimientos externos (varias hojas)
en un archivo plano de notas contables, con interfaz de diálogos.

> Versión de demostración: datos y códigos contables ficticios.

## Qué hace

- Recorre todas las hojas del libro, excepto la primera (portada).
- Filtra las filas por la fecha del rendimiento.
- Detecta las columnas `CODIGO-CUENTA` y toma la segunda de cada par.
- Genera dos registros por valor, con conceptos distintos según el signo.
- Exporta el resultado a Excel.

## Uso

```bash
pip install -r requirements.txt
python crear_datos_ejemplo.py
python generador_notas.py
```

Seleccione `datos_ejemplo.xlsx` e ingrese `15/01/2026` como fecha de búsqueda.

## Tecnologías

Python, pandas, Tkinter, expresiones regulares.

## Configuración

Edite `config.json` para adaptar parámetros y nombres de columnas a sus archivos, sin modificar el código.
