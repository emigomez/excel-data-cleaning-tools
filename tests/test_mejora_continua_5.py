#!/usr/bin/env python3
"""Mejora continua 5 (25 dic 2026): importes «due»/«vat»/«pvp».

Caso real que fallaba: en una factura en inglés, «amount due»,
«total due» y «balance due» caían en la rama de fechas (por el
«due») y «vat amount»/«vat_rate» en la de NIF (por el «vat»):
salían como texto «100,00» sin convertir, sin totales reconciliados
ni contraste del Total declarado, justo lo que promete el núcleo.
«pvp» (precio de venta al público, habitual en catálogos ES) tampoco
se reconocía como importe.

Conservador: «due date» y «fecha de vencimiento» siguen siendo
fechas; «vat number»/«tax id» siguen siendo identificadores;
«tarifa» NO se suma como dinero (a menudo es el nombre del plan:
«Básica»/«Premium») y «vat_rate» es un porcentaje, no se totaliza.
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


class TestImportesDueVatPvp(unittest.TestCase):
    def test_factura_inglesa_due_y_vat_reconciliados(self):
        df = pd.DataFrame({
            "concept": ["Service A", "Service B", "Total"],
            "vat amount": ["21,00", "42,00", "63,00"],
            "amount due": ["121,00", "242,00", "363,00"],
        })
        out, informe, _ = ld.limpiar(df)
        d = dict(informe)
        self.assertEqual(len(out), 3)
        self.assertEqual(list(out["vat amount"]), [21.0, 42.0, 63.0])
        self.assertEqual(list(out["amount due"]), [121.0, 242.0, 363.0])
        self.assertEqual(d["Total vat amount después"], 63.0)
        self.assertEqual(d["Total amount due después"], 363.0)
        for col in ("vat amount", "amount due"):
            self.assertIn(f"Total declarado en {col} coincide "
                          "con el detalle", d)
        self.assertFalse(any("NO coincide" in k for k in d))

    def test_variantes_due(self):
        for cabecera in ("amount due", "total due", "balance due",
                         "due amount", "payment due"):
            with self.subTest(cabecera=cabecera):
                df = pd.DataFrame({
                    "concept": ["A", "B", "Total"],
                    cabecera: ["100,00", "200,00", "300,00"]})
                out, informe, _ = ld.limpiar(df)
                d = dict(informe)
                self.assertEqual(list(out[cabecera]),
                                 [100.0, 200.0, 300.0])
                self.assertEqual(d[f"Total {cabecera} después"], 300.0)
                self.assertIn(f"Total declarado en {cabecera} coincide "
                              "con el detalle", d)

    def test_pvp_es_importe(self):
        for cabecera in ("pvp", "PVP con IVA", "pvp sin iva",
                         "pvp recomendado"):
            with self.subTest(cabecera=cabecera):
                df = pd.DataFrame({
                    "producto": ["A", "B", "Total"],
                    cabecera: ["10,00", "20,00", "30,00"]})
                out, informe, _ = ld.limpiar(df)
                d = dict(informe)
                self.assertEqual(list(out[cabecera]), [10.0, 20.0, 30.0])
                self.assertEqual(d[f"Total {cabecera} después"], 30.0)

    def test_vat_rate_porcentaje_no_totalizado(self):
        df = pd.DataFrame({"concept": ["A", "B"],
                           "vat_rate": ["21%", "10%"]})
        out, informe, _ = ld.limpiar(df)
        d = dict(informe)
        self.assertEqual(list(out["vat_rate"]), [21.0, 10.0])
        self.assertNotIn("Total vat_rate después", d)
        self.assertTrue(any(k.startswith("Porcentajes en vat_rate")
                            for k in d))

    def test_fechas_e_identificadores_intactos(self):
        df = pd.DataFrame({
            "cliente": ["Ana", "Luis"],
            "due date": ["03/01/2026", "15/02/2026"],
            "fecha de vencimiento": ["03/01/2026", "15/02/2026"],
            "vat number": ["es b-12345678", "es b-87654321"],
            "tax id": ["es b-12345678", "es b-87654321"],
        })
        out, informe, extras = ld.limpiar(df)
        d = dict(informe)
        self.assertEqual(list(out["due date"]),
                         ["2026-01-03", "2026-02-15"])
        self.assertEqual(list(out["fecha de vencimiento"]),
                         ["2026-01-03", "2026-02-15"])
        self.assertEqual(list(out["vat number"]),
                         ["ESB12345678", "ESB87654321"])
        self.assertEqual(list(out["tax id"]),
                         ["ESB12345678", "ESB87654321"])
        for col in ("due date", "vat number", "tax id"):
            self.assertNotIn(f"Total {col} después", d)

    def test_tarifa_nombre_de_plan_no_es_dinero(self):
        df = pd.DataFrame({"cliente": ["Ana", "Luis"],
                           "tarifa": ["Básica", "Premium"]})
        out, informe, extras = ld.limpiar(df)
        d = dict(informe)
        self.assertEqual(list(out["tarifa"]), ["Básica", "Premium"])
        self.assertNotIn("Total tarifa después", d)
        self.assertFalse(any("tarifa" in m
                             for m in extras["filas_revisar"]["motivo"]))

    def test_monedas_mezcladas_y_ambiguo_en_amount_due(self):
        df = pd.DataFrame({"concept": ["A", "B"],
                           "amount due": ["121,00 €", "242,00 $"]})
        out, informe, _ = ld.limpiar(df)
        d = dict(informe)
        self.assertTrue(any(k.startswith("Monedas mezcladas en amount due")
                            for k in d))
        self.assertEqual(list(out["amount due_moneda"]), ["EUR", "USD"])
        df = pd.DataFrame({"concept": ["A", "B"],
                           "amount due": ["1.234", "2.345"]})
        _, informe, extras = ld.limpiar(df)
        d = dict(informe)
        self.assertTrue(any(k.startswith("Importes ambiguos en amount due")
                            for k in d))
        self.assertTrue(any("ambiguo" in m
                            for m in extras["filas_revisar"]["motivo"]))

    def test_csv_europeo_extremo_a_extremo(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "invoice.csv"
            p.write_text(
                "concept;vat amount;amount due;due date\n"
                "Service A;21,00;121,00;03/01/2026\n"
                "Service B;42,00;242,00;15/02/2026\n"
                "Total;63,00;363,00;\n", encoding="utf-8")
            df, _ = ld.leer_csv(p)
            out, informe, _ = ld.limpiar(df)
        d = dict(informe)
        self.assertEqual(len(out), 3)
        self.assertEqual(d["Total vat amount después"], 63.0)
        self.assertEqual(d["Total amount due después"], 363.0)
        self.assertEqual(list(out["due date"])[:2],
                         ["2026-01-03", "2026-02-15"])
        self.assertFalse(any("NO coincide" in k for k in d))


if __name__ == "__main__":
    unittest.main()
