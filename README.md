# Trabajo

## Convertir Excel a texto

Instala la dependencia:

```bash
python -m pip install -r requirements.txt
```

Convierte todas las hojas de un archivo `.xlsx` o `.xlsm` en un `.txt` tabulado:

```bash
python excel_a_texto.py datos.xlsx
```

El archivo de salida se llama `datos.txt` por defecto. Puedes indicar otro
nombre o convertir una sola hoja:

```bash
python excel_a_texto.py datos.xlsx --salida resultado.txt --hoja Ventas
```

Los valores se guardan en UTF-8; las celdas vacías quedan en blanco. Las fórmulas
se convierten usando el último valor calculado y guardado en el libro.