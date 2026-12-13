#!/usr/bin/env python3
"""Mejora continua 1 (13 dic 2026): filas Subtotal/Total general.

Caso real que fallaba: una factura con Subtotal + IVA + Total general
sumaba 1026 en el informe (detalle 363): las filas de subtotal y de
total general se contaban como detalle, en silencio, rompiendo la
reconciliación prometida en el núcleo v1. Solo se reconocía la
etiqueta exacta «TOTAL».
"""
import sys, tempfile, unittest
from pathlib import Path
import pandas as pd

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


def limpia(conceptos, importes):
    df = pd.DataFrame({"concepto": conceptos, "importe": importes})
    return ld.limpiar(df)


class TestFilasSubtotalTotal(unittest.TestCase):
    def test_factura_subtotal_iva_total_general(self):
        out, informe, extras = limpia(
            ["Servicio A", "Servicio B", "Subtotal", "IVA",
             "Total general"],
            ["100,00", "200,00", "300,00", "63,00", "363,00"])
        d = dict(informe)
        self.assertEqual(len(out), 5)  # ninguna fila se borra
        self.assertEqual(d["Total importe antes de deduplicar"], 363.0)
        self.assertEqual(d["Total importe después"], 363.0)
        self.assertTrue(any("Subtotal declarado en importe coincide"
                            in k for k in d))
        self.assertIn("Total declarado en importe coincide con el detalle", d)
        revisar = extras["filas_revisar"]
        self.assertEqual(sorted(revisar["fila_original"]), [3, 5])

    def test_etiquetas_de_total_habituales(self):
        for etiqueta in ("TOTAL:", "Grand Total", "Total a pagar",
                         "Importe total", "Total factura", "Suma total"):
            with self.subTest(etiqueta=etiqueta):
                _, informe, _ = limpia(
                    ["A", "B", etiqueta], ["100,00", "200,00", "300,00"])
                d = dict(informe)
                self.assertEqual(d["Total importe después"], 300.0)
                self.assertIn(
                    "Total declarado en importe coincide con el detalle", d)

    def test_subtotal_incorrecto_senalado(self):
        _, informe, extras = limpia(
            ["A", "B", "Subtotal"], ["100,00", "200,00", "999,00"])
        d = dict(informe)
        self.assertEqual(d["Total importe después"], 300.0)
        self.assertTrue(any("Subtotal declarado en importe NO coincide"
                            in k for k in d))
        motivos = extras["filas_revisar"]
        fila3 = motivos[motivos["fila_original"] == 3]
        self.assertTrue(any("subtotal" in m for m in fila3["motivo"]))

    def test_total_general_incorrecto_senalado(self):
        _, informe, extras = limpia(
            ["A", "Total general"], ["100,00", "999,00"])
        self.assertTrue(any("NO coincide" in k for k, _ in informe))
        motivos = extras["filas_revisar"]
        self.assertTrue(any("distinto" in m for m in motivos["motivo"]))

    def test_dos_secciones_con_su_total(self):
        _, informe, _ = limpia(
            ["A", "B", "Total", "C", "D", "Total"],
            ["100,00", "200,00", "300,00", "50,00", "50,00", "100,00"])
        d = dict(informe)
        self.assertEqual(d["Total importe después"], 400.0)
        self.assertFalse(any("NO coincide" in k for k in d))
        coincide = [k for k in d if "coincide con el detalle" in k]
        self.assertTrue(coincide)

    def test_subtotales_por_seccion_y_total_final(self):
        _, informe, _ = limpia(
            ["A", "B", "Subtotal", "C", "Subtotal", "Total"],
            ["100,00", "200,00", "300,00", "50,00", "50,00", "350,00"])
        d = dict(informe)
        self.assertEqual(d["Total importe después"], 350.0)
        self.assertFalse(any("NO coincide" in k for k in d))

    def test_sin_falso_positivo_conceptos_parecidos(self):
        out, informe, extras = limpia(
            ["Totalmente pagado", "Total blackout", "Subtotalizador"],
            ["100,00", "200,00", "50,00"])
        d = dict(informe)
        self.assertEqual(d["Total importe después"], 350.0)
        self.assertEqual(len(extras["filas_revisar"]), 0)
        self.assertEqual(len(out), 3)

    def test_csv_europeo_extremo_a_extremo(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "factura.csv"
            p.write_text(
                "concepto;importe\nServicio A;1.000,00\n"
                "Servicio B;200,00\nSubtotal;1.200,00\nIVA;252,00\n"
                "Total general;1.452,00\n", encoding="utf-8")
            df, _ = ld.leer_csv(p)
            out, informe, _ = ld.limpiar(df)
        d = dict(informe)
        self.assertEqual(d["Total importe después"], 1452.0)
        self.assertFalse(any("NO coincide" in k for k in d))
        self.assertEqual(len(out), 5)


if __name__ == "__main__":
    unittest.main()
