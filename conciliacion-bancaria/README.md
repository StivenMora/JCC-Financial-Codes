# Sistema de conciliación bancaria

Aplicación de escritorio que concilia saldos entre extractos Multicash y dos sistemas (contable y fiduciario).

> Versión de demostración: nombres y parámetros ficticios.

## Qué hace

- Consolida archivos planos (`.txt`, `.gz`, `.ums`, `.aus`) y omite duplicados por hash MD5.
- Compara saldos y calcula diferencias.
- Clasifica cuentas contra un inventario de referencia.
- Genera hasta 5 reportes en Excel y los muestra en la interfaz.

## Uso

```bash
pip install -r requirements.txt
python reporte_general.py
```

## Configuración

Edite `config.json` para adaptar parámetros y nombres de columnas a sus archivos, sin modificar el código.
