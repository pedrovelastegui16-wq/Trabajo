import argparse
import csv
from pathlib import Path

from openpyxl import load_workbook


def convertir_excel(archivo_excel: Path, archivo_texto: Path, hoja: str | None = None) -> None:
    libro = load_workbook(archivo_excel, read_only=True, data_only=True)
    try:
        if hoja is not None:
            if hoja not in libro.sheetnames:
                raise ValueError(f"No existe la hoja '{hoja}' en el archivo.")
            hojas = [libro[hoja]]
        else:
            hojas = libro.worksheets

        with archivo_texto.open("w", encoding="utf-8", newline="") as salida:
            escritor = csv.writer(salida, delimiter="\t", lineterminator="\n")
            for indice, hoja_actual in enumerate(hojas):
                if indice:
                    salida.write("\n")
                salida.write(f"# Hoja: {hoja_actual.title}\n")
                escritor.writerows(
                    ("" if valor is None else str(valor) for valor in fila)
                    for fila in hoja_actual.iter_rows(values_only=True)
                )
    finally:
        libro.close()


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Convierte las hojas de un archivo Excel a texto tabulado."
    )
    parser.add_argument("excel", type=Path, help="Archivo de entrada .xlsx o .xlsm")
    parser.add_argument(
        "-o",
        "--salida",
        type=Path,
        help="Archivo de texto de salida (por defecto, usa el mismo nombre con .txt)",
    )
    parser.add_argument("--hoja", help="Convierte solo la hoja indicada")
    argumentos = parser.parse_args()

    if argumentos.excel.suffix.lower() not in {".xlsx", ".xlsm"}:
        parser.error("el archivo de entrada debe tener extensión .xlsx o .xlsm")
    if not argumentos.excel.is_file():
        parser.error(f"no se encontró el archivo: {argumentos.excel}")

    archivo_salida = argumentos.salida or argumentos.excel.with_suffix(".txt")
    if argumentos.excel.resolve() == archivo_salida.resolve():
        parser.error("el archivo de salida no puede ser el mismo que el de entrada")

    try:
        convertir_excel(argumentos.excel, archivo_salida, argumentos.hoja)
    except ValueError as error:
        parser.error(str(error))

    print(f"Archivo de texto creado: {archivo_salida}")


if __name__ == "__main__":
    main()
