# Selector de rendimientos bancarios

Prepara el archivo de notas contables de rendimientos a partir de un Excel por fondos.

> Versión de demostración: nombres y parámetros ficticios.

## Qué hace

- Permite elegir hasta qué fondo cortar.
- Limpia NIT, códigos y valores.
- Muestra la vista previa en una tabla.
- Exporta el archivo con concepto según el signo.
- Entrada: Excel con encabezados en la fila 4 y columnas `FONDO`, `Nro. Cuenta Bancaria`, `Nit`, `Entidad`, `Cod Fondo`, `Cod Banco`, `Valor Rdmtos`.

## Uso

```bash
pip install -r requirements.txt
python selector_rendimientos.py
```

## Configuración

Edite `config.json` para adaptar parámetros y nombres de columnas a sus archivos, sin modificar el código.
