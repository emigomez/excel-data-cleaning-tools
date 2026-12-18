#!/usr/bin/env python3
"""Mejora continua 3 (18 dic 2026): cabeceras de importe de factura.

Caso real que fallaba: las columnas habituales de una factura europea
(«precio unitario», «base imponible», «cuota IVA», «subtotal»,
«total factura») no se reconocían como importes. Se convertían por la
vía genérica, pero sin totales reconciliados en el informe, sin aviso
de importe ambiguo («1.234»), sin detectar monedas mezcladas (€ y $
en la misma columna se perdían en silencio) y sin contrastar la fila
Total declarada: justo la reconciliación que promete el núcleo v1.

La ampliación es conservadora: «total unidades» (un conteo),
«tipo IVA» (un porcentaje) o «cuota de mercado» no deben sumarse
como dinero.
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


class TestCabecerasImporteFactura(unittest.TestCase):
    def test_factura_europea_columnas_reconciliadas(self):
        df = pd.DataFrame({
            "concepto": ["Servicio A", "Servicio B", "Total"],
            "precio unitario": ["100,00", "200,00", None],
            "base imponible": ["100,00", "200,00", "300,00"],
            "cuota IVA": ["21,00", "42,00", "63,00"],
            "subtotal": ["121,00", "242,00", "363,00"],
            "total factura": ["121,00", "242,00", "363,00"],
        })
        out, informe, extras = ld.limpiar(df)
        d = dict(informe)
        self.assertEqual(len(out), 3)  # ninguna fila se borra
        # totales del detalle (sin la fila Total: nada de doble conteo)
        self.assertEqual(d["Total precio unitario después"], 300.0)
        self.assertEqual(d["Total base imponible después"], 300.0)
        self.assertEqual(d["Total cuota IVA después"], 63.0)
        self.assertEqual(d["Total subtotal después"], 363.0)
        self.assertEqual(d["Total total factura después"], 363.0)
        # y el Total declarado se contrasta en cada columna
        for col in ("base imponible", "cuota IVA", "subtotal",
                    "total factura"):
            self.assertIn(f"Total declarado en {col} coincide "
                          "con el detalle", d)
        self.assertFalse(any("NO coincide" in k for k in d))
        revisar = extras["filas_revisar"]
        self.assertEqual(sorted(revisar["fila_original"]), [3])

    def test_variantes_de_cabecera_habituales(self):
        for cabecera in ("precio unitario", "precio de venta",
                         "base imponible", "base gravable",
                         "taxable base", "cuota IVA", "cuota de IVA",
                         "IVA cuota", "subtotal", "subtotal línea",
                         "total factura", "total línea", "total a pagar",
                         "total neto", "total con IVA", "total IVA"):
            with self.subTest(cabecera=cabecera):
                df = pd.DataFrame({
                    "concepto": ["A", "B", "Total"],
                    cabecera: ["100,00", "200,00", "300,00"]})
                _, informe, _ = ld.limpiar(df)
                d = dict(informe)
                self.assertEqual(d[f"Total {cabecera} después"], 300.0)
                self.assertIn(f"Total declarado en {cabecera} coincide "
                              "con el detalle", d)

    def test_ambiguo_senalado_en_precio_unitario(self):
        # «1.234» sin contexto: ¿miles EU o decimal US? Nunca en silencio.
        df = pd.DataFrame({"concepto": ["A", "B"],
                           "precio unitario": ["1.234", "2.345"]})
        _, informe, extras = ld.limpiar(df)
        d = dict(informe)
        clave = [k for k in d if k.startswith(
            "Importes ambiguos en precio unitario")]
        self.assertEqual(len(clave), 1)
        self.assertEqual(d[clave[0]], 2)
        revisar = extras["filas_revisar"]
        self.assertTrue(any("ambiguo" in m for m in revisar["motivo"]))

    def test_monedas_mezcladas_en_cuota_iva(self):
        df = pd.DataFrame({"concepto": ["A", "B"],
                           "cuota IVA": ["21,00 €", "42,00 $"]})
        out, informe, _ = ld.limpiar(df)
        d = dict(informe)
        self.assertTrue(any(k.startswith("Monedas mezcladas en cuota IVA")
                            for k in d))
        self.assertEqual(list(out["cuota IVA"]), [21.0, 42.0])
        self.assertEqual(list(out["cuota IVA_moneda"]), ["EUR", "USD"])

    def test_no_numerico_en_base_imponible_senalado(self):
        df = pd.DataFrame({"concepto": ["A", "B", "C"],
                           "base imponible": ["100,00", "pendiente",
                                              "200,00"]})
        out, informe, extras = ld.limpiar(df)
        d = dict(informe)
        self.assertEqual(d["Importes no numéricos en base imponible "
                           "(conservados)"], 1)
        self.assertEqual(d["Total base imponible después"], 300.0)
        self.assertIn("pendiente", list(out["base imponible"]))
        revisar = extras["filas_revisar"]
        self.assertTrue(any("no numérico" in m
                            for m in revisar["motivo"]))

    def test_sin_falso_positivo_conteos_y_porcentajes(self):
        # Conteos y tipos no son dinero: no se suman en el informe.
        df = pd.DataFrame({
            "concepto": ["A", "B"],
            "total unidades": ["2", "3"],
            "total productos": ["10", "20"],
            "tipo IVA": ["21", "21"],
            "cuota de mercado": ["10,5", "20,5"],
        })
        out, informe, _ = ld.limpiar(df)
        d = dict(informe)
        for col in ("total unidades", "total productos", "tipo IVA",
                    "cuota de mercado"):
            self.assertNotIn(f"Total {col} después", d)
        self.assertEqual(list(out["total unidades"]), [2, 3])
        self.assertEqual(list(out["tipo IVA"]), [21.0, 21.0])

    def test_totales_antes_y_despues_de_deduplicar(self):
        df = pd.DataFrame({"concepto": ["A", "A", "B"],
                           "base imponible": ["100,00", "100,00",
                                              "200,00"]})
        _, informe, _ = ld.limpiar(df)
        d = dict(informe)
        self.assertEqual(d["Total base imponible antes de deduplicar"],
                         400.0)
        self.assertEqual(d["Total base imponible después"], 300.0)

    def test_csv_europeo_extremo_a_extremo(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "factura.csv"
            p.write_text(
                "concepto;base imponible;cuota IVA;total factura\n"
                "Servicio A;100,00;21,00;121,00\n"
                "Servicio B;200,00;42,00;242,00\n"
                "Total;300,00;63,00;363,00\n", encoding="utf-8")
            df, _ = ld.leer_csv(p)
            out, informe, _ = ld.limpiar(df)
        d = dict(informe)
        self.assertEqual(len(out), 3)
        self.assertEqual(d["Total base imponible después"], 300.0)
        self.assertEqual(d["Total cuota IVA después"], 63.0)
        self.assertEqual(d["Total total factura después"], 363.0)
        self.assertFalse(any("NO coincide" in k for k in d))


if __name__ == "__main__":
    unittest.main()
