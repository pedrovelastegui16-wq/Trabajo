import csv
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from excel_a_texto import convertir_excel


class ConvertirExcelTests(unittest.TestCase):
    def setUp(self) -> None:
        self.directorio = tempfile.TemporaryDirectory()
        self.addCleanup(self.directorio.cleanup)
        self.ruta = Path(self.directorio.name)
        self.archivo_excel = self.ruta / "datos.xlsx"
        self.archivo_texto = self.ruta / "datos.txt"

        libro = Workbook()
        hoja = libro.active
        hoja.title = "Ventas"
        hoja.append(["Producto", "Nota"])
        hoja.append(["Libro", "Incluye\ttab"])
        libro.create_sheet("Resumen").append(["Total", 2])
        libro.save(self.archivo_excel)

    def test_convierte_todas_las_hojas_a_texto_tabulado(self) -> None:
        convertir_excel(self.archivo_excel, self.archivo_texto)

        contenido = self.archivo_texto.read_text(encoding="utf-8")
        self.assertIn("# Hoja: Ventas\n", contenido)
        self.assertIn('"Incluye\ttab"', contenido)
        self.assertIn("\n# Hoja: Resumen\nTotal\t2\n", contenido)

    def test_convierte_solo_la_hoja_seleccionada(self) -> None:
        convertir_excel(self.archivo_excel, self.archivo_texto, "Resumen")

        with self.archivo_texto.open(encoding="utf-8", newline="") as archivo:
            filas = list(csv.reader(archivo, delimiter="\t"))
        self.assertEqual(filas, [["# Hoja: Resumen"], ["Total", "2"]])

    def test_falla_si_la_hoja_no_existe(self) -> None:
        with self.assertRaisesRegex(ValueError, "No existe la hoja"):
            convertir_excel(self.archivo_excel, self.archivo_texto, "Inexistente")


if __name__ == "__main__":
    unittest.main()
