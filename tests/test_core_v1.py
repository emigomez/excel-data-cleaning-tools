#!/usr/bin/env python3
"""Núcleo v1: casos límite que nunca deben dar salida silenciosamente
incorrecta. Cada fallo es corrección probada o error claro."""
import os, subprocess, sys, tempfile, unittest
from datetime import date, datetime
from pathlib import Path
import pandas as pd

AQUI = Path(__file__).resolve().parent
BASE = AQUI.parent
sys.path.insert(0, str(BASE))
for _cand in (BASE / "pruebas" / "pylibs", BASE.parent / "pruebas" / "pylibs"):
    if _cand.exists():
        sys.path.insert(0, str(_cand))
try:
    import clean_data as ld
except ImportError:
    import clean_data as ld

PRUEBAS = BASE.parent / "pruebas"
if not PRUEBAS.exists():
    PRUEBAS = BASE.parent / "pruebas"


def pdf_texto_sin_tabla(path):
    contenido = b"BT /F1 12 Tf 50 750 Td (Informe sin tablas) Tj ET"
    objetos = [b"<< /Type /Catalog /Pages 2 0 R >>",
               b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
               b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] "
               b"/Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
               b"<< /Length " + str(len(contenido)).encode() +
               b" >>\nstream\n" + contenido + b"\nendstream",
               b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    salida, offsets = bytearray(b"%PDF-1.4\n"), []
    for i, obj in enumerate(objetos, 1):
        offsets.append(len(salida))
        salida += f"{i} 0 obj\n".encode() + obj + b"\nendobj\n"
    xref = len(salida)
    salida += f"xref\n0 {len(objetos)+1}\n0000000000 65535 f \n".encode()
    for off in offsets:
        salida += f"{off:010d} 00000 n \n".encode()
    salida += (f"trailer << /Size {len(objetos)+1} /Root 1 0 R >>\n"
               f"startxref\n{xref}\n%%EOF").encode()
    Path(path).write_bytes(bytes(salida))


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def csv(self, nombre, contenido, encoding="utf-8"):
        p = self.dir / nombre
        p.write_bytes(contenido.encode(encoding)
                      if isinstance(contenido, str) else contenido)
        return p

    def limpia_csv(self, nombre, contenido, encoding="utf-8"):
        df, origen = ld.leer_csv(self.csv(nombre, contenido, encoding))
        return (*ld.limpiar(df), origen)


class TestEntradasLimite(Base):
    def test_csv_vacio_error_claro(self):
        for contenido in ("", "   \n\n"):
            with self.assertRaises(SystemExit) as ctx:
                ld.leer_csv(self.csv("vacio.csv", contenido))
            self.assertIn("vacío", str(ctx.exception))

    def test_csv_binario_error_claro(self):
        with self.assertRaises(SystemExit) as ctx:
            ld.leer_csv(self.csv("bin.csv", b"\x00\x01\x89PNG\x00\xff"))
        self.assertIn("binarios", str(ctx.exception))

    def test_csv_utf16_excel(self):
        out, _, _, origen = self.limpia_csv(
            "utf16.csv", "nombre\temail\timporte\nAna\tana@x.com\t10,50\n",
            encoding="utf-16")
        self.assertIn("utf-16", origen)
        self.assertEqual(out.loc[0, "importe"], 10.5)

    def test_solo_cabecera_conserva_columnas(self):
        out, informe, _, _ = self.limpia_csv(
            "cab.csv", "nombre,email,importe\n")
        self.assertEqual(list(out.columns), ["nombre", "email", "importe"])
        self.assertEqual(len(out), 0)

    def test_una_fila_y_una_columna(self):
        out, *_ = self.limpia_csv("una.csv", "nombre\nAna\nLuis\nAna\n")
        self.assertEqual(list(out["nombre"]), ["Ana", "Luis"])

    def test_columnas_repetidas_y_sin_nombre(self):
        out, *_ = self.limpia_csv(
            "cols.csv", "nombre,,importe,\nAna,x,10,\nLuis,y,20,\n")
        self.assertEqual(list(out.columns),
                         ["nombre", "columna_2", "importe"])
        out, *_ = self.limpia_csv(
            "cols2.csv", ",,\nAna,1,2\nLuis,3,4\n")
        self.assertEqual(len(out), 2)  # no se come la primera fila
        self.assertEqual(out.iloc[0, 0], "Ana")

    def test_sin_cabecera_no_pierde_primera_fila(self):
        out, _, _, origen = self.limpia_csv(
            "sincab.csv",
            "Ana,ana@x.com,10.50\nLuis,luis@x.com,20.00\n")
        self.assertIn("sin_cabecera", origen)
        self.assertEqual(len(out), 2)
        self.assertEqual(out.iloc[0, 0], "Ana")

    def test_filas_irregulares_error_claro(self):
        with self.assertRaises(SystemExit) as ctx:
            ld.leer_csv(self.csv(
                "rag.csv", "nombre,email\nAna,ana@x.com,EXTRA\n"))
        self.assertIn("irregulares", str(ctx.exception))

    def test_comillas_y_saltos_dentro_de_celda(self):
        out, *_ = self.limpia_csv(
            "q.csv",
            'nombre;nota;importe\nAna;"línea1\nlínea2; ok";"10,50"\n'
            'Luis;"dijo ""hola""";"20,00"\n')
        self.assertEqual(len(out), 2)
        self.assertIn("línea2; ok", out.loc[0, "nota"])
        self.assertEqual(out.loc[1, "nota"], 'dijo "hola"')

    def test_unicode_emoji(self):
        out, *_ = self.limpia_csv(
            "uni.csv", "nombre,ciudad\n😀 Ana,Madrid\n李雷,北京\nÅsa,Göteborg\n")
        self.assertEqual(out.loc[1, "nombre"], "李雷")
        self.assertEqual(out.loc[2, "ciudad"], "Göteborg")

    def test_columna_fila_original_del_cliente(self):
        out, *_ = self.limpia_csv(
            "col.csv", "_fila_original,nombre\n99,Ana\n")
        self.assertIn("_fila_original (cliente)", out.columns)


class TestNumerosFechas(Base):
    def test_importes_signo_y_contables(self):
        self.assertEqual(ld.parse_importe("+750,25"), 750.25)
        self.assertEqual(ld.parse_importe("(1.234,56)"), -1234.56)
        self.assertEqual(ld.parse_importe("500,00-"), -500.0)
        self.assertEqual(ld.parse_importe("1'234.56"), 1234.56)

    def test_importe_ambiguo_senalado(self):
        out, informe, extras, _ = self.limpia_csv(
            "amb.csv", "concepto,importe\nA,1.234\nB,2.345\n")
        self.assertTrue(any("ambiguos" in k for k, _ in informe))
        self.assertEqual(len(extras["filas_revisar"]), 2)

    def test_cantidad_ceros_y_codigo_intacto(self):
        out, *_ = self.limpia_csv(
            "cant.csv", "codigo,cantidad,stockcode\n00123,007,85123A\n")
        self.assertEqual(out.loc[0, "codigo"], "00123")
        self.assertEqual(int(out.loc[0, "cantidad"]), 7)
        self.assertEqual(out.loc[0, "stockcode"], "85123A")

    def test_total_no_doble_cuenta_y_coincide(self):
        out, informe, _, _ = self.limpia_csv(
            "tot.csv", 'concepto,importe\nA,"100,00"\nB,"200,00"\n'
                       'TOTAL,"300,00"\n')
        d = dict(informe)
        self.assertEqual(d["Total importe después"], 300.0)
        self.assertIn("Total declarado en importe coincide con el detalle", d)

    def test_total_declarado_distinto_senalado(self):
        _, informe, extras, _ = self.limpia_csv(
            "tot2.csv", 'concepto,importe\nA,"100,00"\nTOTAL,"999,00"\n')
        self.assertTrue(any("NO coincide" in k for k, _ in informe))
        self.assertTrue(any("distinto" in m
                            for m in extras["filas_revisar"]["motivo"]))

    def test_email_repetido_no_borra_fila_distinta(self):
        out, informe, extras, _ = self.limpia_csv(
            "em.csv", "nombre,email,importe\nAna,ana@x.com,10\n"
                      "Ana Maria,ana@x.com,999\n")
        self.assertEqual(len(out), 2)
        self.assertTrue(any("repetidos" in k for k, _ in informe))

    def test_fechas_limite(self):
        self.assertEqual(ld.parse_fecha("29/02/2024"), "2024-02-29")
        self.assertIsNone(ld.parse_fecha("29/02/2023"))
        self.assertIsNone(ld.parse_fecha("31/04/2026"))
        self.assertEqual(ld.parse_fecha("01/01/1900"), "1900-01-01")
        self.assertEqual(ld.parse_fecha("20260103"), "2026-01-03")
        self.assertEqual(ld.parse_fecha("3-ene-26"), "2026-01-03")
        self.assertIsNone(ld.parse_fecha("44927"))  # serial: no adivinar

    def test_nombres_apostrofo_mc(self):
        self.assertEqual(ld.titulo_seguro("O'BRIEN"), "O'Brien")
        self.assertEqual(ld.titulo_seguro("McDONALD"), "McDonald")


class TestExcelPdf(Base):
    def libro(self, nombre, construir):
        from openpyxl import Workbook
        p = self.dir / nombre
        wb = Workbook()
        construir(wb)
        wb.save(p)
        return p

    def test_excel_fechas_1900(self):
        def build(wb):
            ws = wb.active
            ws.append(["nombre", "fecha"])
            ws.append(["A", date(1900, 1, 1)])
            ws.append(["B", date(1900, 2, 28)])
            ws.append(["C", datetime(2026, 1, 3, 14, 30)])
        hojas = ld.leer_excel(self.libro("f1900.xlsx", build))
        out, _, _ = ld.limpiar(hojas[0][1])
        self.assertEqual(list(out["fecha"]),
                         ["1900-01-01", "1900-02-28", "2026-01-03"])

    def test_excel_combinadas_verticales_rellenas(self):
        def build(wb):
            ws = wb.active
            ws.append(["ciudad", "nombre", "importe"])
            ws.append(["Madrid", "Ana", 10])
            ws.append([None, "Luis", 20])
            ws.merge_cells("A2:A3")
        p = self.libro("merged.xlsx", build)
        hojas = ld.leer_excel(p)
        out, _, _ = ld.limpiar(hojas[0][1])
        self.assertEqual(list(out["ciudad"]), ["Madrid", "Madrid"])
        self.assertTrue(any("combinadas verticales" in x
                            for x in ld._info_excel(p)))

    def test_excel_corrupto_error_claro(self):
        p = self.csv("corrupto.xlsx", b"esto no es un xlsx")
        with self.assertRaises(SystemExit) as ctx:
            ld.leer_excel(p)
        self.assertIn("como Excel", str(ctx.exception))

    def test_pdf_corrupto_y_sin_tablas_errores_distintos(self):
        p = self.csv("corrupto.pdf", b"esto no es un pdf")
        with self.assertRaises(SystemExit) as ctx:
            ld.leer_pdf(p)
        self.assertIn("como PDF", str(ctx.exception))
        p2 = self.dir / "texto.pdf"
        pdf_texto_sin_tabla(p2)
        with self.assertRaises(SystemExit) as ctx:
            ld.leer_pdf(p2)
        self.assertIn("ninguna tabla detectable", str(ctx.exception))


class TestCliGuardas(Base):
    def cli(self, *args):
        env = dict(os.environ)
        env["PYTHONPATH"] = os.pathsep.join(
            [str(BASE / "pruebas" / "pylibs"),
             str(BASE.parent / "pruebas" / "pylibs"),
             env.get("PYTHONPATH", "")])
        script = BASE / ("limpieza_datos.py"
                         if (BASE / "limpieza_datos.py").exists()
                         else "clean_data.py")
        return subprocess.run([sys.executable, str(script),
                               *map(str, args)],
                              capture_output=True, text=True, env=env)

    def test_no_sobrescribe_original(self):
        p = self.csv("datos.csv", "nombre,importe\nAna,10\n")
        r = self.cli(p, p)
        self.assertNotEqual(r.returncode, 0)
        self.assertIn("original", r.stderr + r.stdout)
        self.assertIn("Ana", p.read_text())  # intacto

    def test_entrada_inexistente(self):
        r = self.cli(self.dir / "no.csv", self.dir / "out.xlsx")
        self.assertNotEqual(r.returncode, 0)
        self.assertIn("No existe", r.stderr + r.stdout)

    def test_fuzzy_apagado_por_defecto(self):
        p = self.csv("crm.csv",
                     "nombre,email\nAna Garcia,ana@x.com\n"
                     "Ana Garsia,ana@gmial.com\n")
        salida = self.dir / "out.xlsx"
        r = self.cli(p, salida)
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertNotIn("POSIBLES_DUPLICADOS",
                         pd.ExcelFile(salida).sheet_names)


class TestDatasetsNuevos(Base):
    def _dataset(self, nombre, filas, duplicados):
        p = PRUEBAS / nombre
        if not p.exists():
            self.skipTest(f"{nombre} no está en pruebas/")
        df, _ = ld.leer_csv(p)
        out, informe, extras = ld.limpiar(df)
        self.assertEqual(len(out), filas)
        self.assertEqual(dict(informe)["Duplicados exactos eliminados"],
                         duplicados)
        self.assertEqual(len(extras["filas_revisar"]), 0)

    def test_iris(self):
        self._dataset("iris.csv", 149, 1)

    def test_tips(self):
        self._dataset("tips.csv", 243, 1)

    def test_gapminder(self):
        self._dataset("gapminderDataFiveYear.csv", 1704, 0)


if __name__ == "__main__":
    unittest.main()
