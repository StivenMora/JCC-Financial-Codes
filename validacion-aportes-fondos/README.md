# Validación de aportes de fondos

Cruza saldos de inversionistas, subfondos y balance contable, y llena un libro de validaciones.

> Versión de demostración: nombres y parámetros ficticios.

## Qué hace

- Convierte archivos `.xls` a `.xlsx` con Excel.
- Suma saldos por fondo y homologa nombres.
- Obtiene activo y patrimonio del balance.
- Escribe los valores en la fila de la fecha indicada.
- Requiere Windows con Microsoft Excel.

## Uso

```bash
pip install -r requirements.txt
python validar_aportes.py
```

## Configuración

Edite `config.json` para adaptar parámetros y nombres de columnas a sus archivos, sin modificar el código.
