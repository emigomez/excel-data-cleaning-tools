#!/usr/bin/env python3
"""Mejora continua 2 (15 dic 2026): texto que empieza por «=».

Caso real que fallaba: un concepto/código de cliente como «=2+2»,
«=ABC-123» o «=HYPERLINK(...)» se escribía en el .xlsx de salida como
fórmula ejecutable de Excel (data_type 'f'), no como el texto original:
Excel lo calculaba (o lo marcaba como error) y un enlace/fórmula
incrustado en los datos del cliente se activaba al abrir la entrega.
Debe conservarse el texto exacto, como texto, en todas las hojas
(datos, cabeceras, FILAS_REVISAR, RESUMEN e INFORME_CAMBIOS), y el
informe debe contar cuántas celdas se han protegido así.
"""
import sys, tempfile, unittest
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook

AQUI = Path(__file__).resolve().parent
BASE = AQUI.parent
sys.path.insert(0, str(BASE))
for _cand in (BASE / "pruebas" / "pylibs", BASE.parent / "pruebas" / "pylibs"):
    if _cand.exists():
        sys.path.insert(0, str(_cand))
try:
    import limpieza_datos as ld
except ImportError:
    import clean_data as ld


def conjunto(df, informe=(), revisar=None):
    return {"nombre": "DATOS_LIMPIOS", "df": df, "informe": list(informe),
            "extras": {"resumen": [],
                       "posibles_duplicados": pd.DataFrame(),
                       "filas_revisar": (revisar if revisar is not None
                                         else pd.DataFrame())},
            "origen": "test"}


class TestTextoConIgualNoEsFormula(unittest.TestCase):
    def escribe(self, conjuntos):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        salida = Path(tmp.name) / "salida.xlsx"
        ld.escribir_libro(salida, conjuntos)
        return salida, load_workbook(salida)

    def sin_formulas(self, wb):
        for ws in wb.worksheets:
            for fila in ws.iter_rows():
                for celda in fila:
                    self.assertNotEqual(
                        celda.data_type, "f",
                        f"{ws.title}!{celda.coordinate}={celda.value!r}")

    def test_conceptos_con_igual_se_conservan_como_texto(self):
        conceptos = ["=2+2", '=HYPERLINK("http://ejemplo.es","click")',
                     "=ABC-123", "+2+2", "-2+2", "@SUM(A1:A2)", "normal"]
        df = pd.DataFrame({"concepto": conceptos,
                           "importe": ["1,00"] * len(conceptos)})
        out, informe, extras = ld.limpiar(df)
        salida, wb = self.escribe([{"nombre": "DATOS_LIMPIOS", "df": out,
                                    "informe": informe, "extras": extras,
                                    "origen": "test"}])
        self.sin_formulas(wb)
        ws = wb["DATOS_LIMPIOS"]
        valores = [ws.cell(row=i, column=1).value
                   for i in range(2, 2 + len(conceptos))]
        self.assertEqual(valores, conceptos)  # texto exacto, sin apóstrofo
        for i in range(2, 5):  # las tres que empiezan por «=»
            self.assertEqual(ws.cell(row=i, column=1).data_type, "s")
            self.assertTrue(ws.cell(row=i, column=1).quotePrefix)
        # los importes siguen siendo números, no texto
        self.assertEqual(ws.cell(row=2, column=2).data_type, "n")
        self.assertEqual(ws.cell(row=2, column=2).value, 1.0)
        # y al releer con pandas se recupera el texto original
        releido = pd.read_excel(salida, sheet_name="DATOS_LIMPIOS")
        self.assertEqual(list(releido["concepto"]), conceptos)

    def test_cabecera_y_filas_revisar_con_igual(self):
        df = pd.DataFrame({"=codigo": ["=X-1", "ok"], "valor": [1, 2]})
        revisar = pd.DataFrame([{"fila_original": 1, "columna": "email",
                                 "valor": "=no-es-email",
                                 "motivo": "email dudoso"}])
        _, wb = self.escribe([conjunto(df, revisar=revisar)])
        self.sin_formulas(wb)
        self.assertEqual(wb["DATOS_LIMPIOS"]["A1"].value, "=codigo")
        self.assertEqual(wb["DATOS_LIMPIOS"]["A2"].value, "=X-1")
        valores = [c.value for fila in wb["FILAS_REVISAR"].iter_rows()
                   for c in fila]
        self.assertIn("=no-es-email", valores)

    def test_informe_cuenta_las_celdas_protegidas(self):
        df = pd.DataFrame({"concepto": ["=2+2", "=ABC-123", "normal"]})
        _, wb = self.escribe([conjunto(df)])
        filas = [(c[0].value, c[1].value)
                 for c in wb["INFORME_CAMBIOS"].iter_rows(min_row=2)
                 if c[0].value]
        protegidas = [(k, v) for k, v in filas
                      if "empiezan por" in str(k) and "texto" in str(k)]
        self.assertEqual(len(protegidas), 1)
        self.assertEqual(protegidas[0][1], 2)

    def test_sin_igual_no_hay_nota_ni_cambios(self):
        df = pd.DataFrame({"concepto": ["normal", "+34 600 123 456"],
                           "importe": [1.5, 2.5]})
        salida, wb = self.escribe([conjunto(df)])
        self.sin_formulas(wb)
        claves = [c[0].value for c in wb["INFORME_CAMBIOS"].iter_rows()
                  if c[0].value]
        self.assertFalse(any("empiezan por" in str(k) for k in claves))
        releido = pd.read_excel(salida, sheet_name="DATOS_LIMPIOS")
        self.assertEqual(list(releido["concepto"]),
                         ["normal", "+34 600 123 456"])
        self.assertEqual(list(releido["importe"]), [1.5, 2.5])

    def test_csv_europeo_extremo_a_extremo(self):
        with tempfile.TemporaryDirectory() as tmp:
            entrada = Path(tmp) / "clientes.csv"
            entrada.write_text(
                "concepto;importe\n=2+2;1.234,56\nNormal;10,00\n",
                encoding="utf-8")
            df, origen = ld.leer_csv(entrada)
            out, informe, extras = ld.limpiar(df)
            salida, wb = self.escribe(
                [{"nombre": "DATOS_LIMPIOS", "df": out, "informe": informe,
                  "extras": extras, "origen": origen}])
            self.sin_formulas(wb)
            releido = pd.read_excel(salida, sheet_name="DATOS_LIMPIOS")
            self.assertEqual(list(releido["concepto"]), ["=2+2", "Normal"])
            self.assertAlmostEqual(releido["importe"].sum(), 1244.56)


if __name__ == "__main__":
    unittest.main()
