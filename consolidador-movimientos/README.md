# Consolidador de movimientos bancarios

Une en un solo Excel los movimientos de todos los libros de una carpeta.

> Versión de demostración: nombres y parámetros ficticios.

## Qué hace

- Procesa las hojas cuyo nombre contiene `Cuenta Nro. <número>`.
- Detecta automáticamente la fila de encabezados.
- Conserva solo las filas con fecha válida.
- Agrega el archivo y la cuenta de origen.

## Uso

```bash
pip install -r requirements.txt
python consolidar_movimientos.py
```

## Configuración

Edite `config.json` para adaptar parámetros y nombres de columnas a sus archivos, sin modificar el código.
