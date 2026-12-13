#!/usr/bin/env python3
"""Suite reproducible v3. Ejecutar desde hidden_files:
    python3 -m unittest discover -s tests -v
Los datasets públicos de ../pruebas se usan si están; si no, se omiten.
"""
import json, subprocess, sys, tempfile, time, unittest
from pathlib import Path
import pandas as pd

AQUI = Path(__file__).resolve().parent
BASE = AQUI.parent
sys.path.insert(0, str(BASE))
for _cand in (BASE / "pruebas" / "pylibs", BASE.parent / "pruebas" / "pylibs"):
    if _cand.exists():
        sys.path.insert(0, str(_cand))
import clean_data as ld

PRUEBAS = BASE.parent / "pruebas"


def pdf_tabla_bancaria(path, paginas=2):
    """PDF digital mínimo con tabla reglada y cabecera repetida por página."""
    def esc(t):
        return t.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
    objetos, contenidos = [], []
    filas_pagina = [
        [["Fecha", "Concepto", "Importe", "Saldo"],
         ["03/01/2026", "Nomina", "1.850,00", "2.100,00"],
         ["04/01/2026", "Recibo luz", "-72,40", "2.027,60"]],
        [["Fecha", "Concepto", "Importe", "Saldo"],
         ["05/01/2026", "Supermercado", "-54,10", "1.973,50"],
         ["06/01/2026", "Transferencia", "200,00", "2.173,50"]],
    ][:paginas]
    for filas in filas_pagina:
        ops = ["BT /F1 11 Tf 50 760 Td (Extracto bancario) Tj ET"]
        y = 720
        for fila in filas:
            x = 50
            for celda, ancho in zip(fila, [90, 180, 110, 110]):
                ops.append(f"{x} {y-22} {ancho} 22 re S")
                ops.append(f"BT /F1 10 Tf {x+5} {y-15} Td ({esc(celda)}) Tj ET")
                x += ancho
            y -= 22
        contenidos.append("\n".join(ops).encode("latin-1"))
    n = len(contenidos)
    objetos.append(b"<< /Type /Catalog /Pages 2 0 R >>")
    kids = " ".join(f"{3+i*2} 0 R" for i in range(n))
    objetos.append(f"<< /Type /Pages /Kids [{kids}] /Count {n} >>".encode())
    for i, contenido in enumerate(contenidos):
        objetos.append((f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] "
                        f"/Contents {4+i*2} 0 R /Resources << /Font << /F1 "
                        f"{3+n*2} 0 R >> >> >>").encode())
        objetos.append(b"<< /Length " + str(len(contenido)).encode() +
                       b" >>\nstream\n" + contenido + b"\nendstream")
    objetos.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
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


class TestUnidades(unittest.TestCase):
    def test_importes_eu_us(self):
        self.assertEqual(ld.parse_importe("1.234,56 €"), 1234.56)
        self.assertEqual(ld.parse_importe("$1,234.56"), 1234.56)
        self.assertEqual(ld.parse_importe("18,870", "auto"), 18870)
        self.assertEqual(ld.parse_importe("(1.234,56)"), -1234.56)
        self.assertEqual(ld.parse_importe("12,5%"), 12.5)
        self.assertEqual(ld.parse_importe("10 20"), "10 20")  # no inventar

    def test_fechas(self):
        self.assertEqual(ld.parse_fecha("3 ene 2026"), "2026-01-03")
        self.assertEqual(ld.parse_fecha("3 de enero de 2026"), "2026-01-03")
        self.assertEqual(ld.parse_fecha("Jan 4, 2026"), "2026-01-04")
        self.assertEqual(ld.parse_fecha("03/04/2026", "dmy"), "2026-04-03")
        self.assertEqual(ld.parse_fecha("03/04/2026", "mdy"), "2026-03-04")
        self.assertIsNone(ld.parse_fecha("2026-13-01"))
        orden, amb = ld._vota_orden_fecha(
            pd.Series(["01/13/2026", "02/14/2026", "03/04/2026"]))
        self.assertEqual((orden, amb), ("mdy", 1))

    def test_telefono_email_pais(self):
        self.assertEqual(ld.parse_telefono("+1 (415) 555-0132 ext 9"),
                         "+14155550132 x9")
        self.assertEqual(ld.parse_telefono("4155550132", "US"), "+14155550132")
        self.assertEqual(ld.parse_telefono("07123456789", "GB"), "+447123456789")
        self.assertEqual(ld.parse_telefono("0033 6 12 34 56 78"), "+33612345678")
        self.assertEqual(ld.normaliza_email(" ANA @ GMAIL . COM ")[0],
                         "ana@gmail.com")
        self.assertFalse(ld.normaliza_email("ana@gmail")[1])
        self.assertEqual(ld.normaliza_pais("España"), "ES")
        self.assertEqual(ld.normaliza_pais("United Kingdom"), "GB")

    def test_nombre_e_iban(self):
        self.assertEqual(ld.separa_nombre("María José García López"),
                         ("María José", "García López"))
        self.assertEqual(ld.separa_nombre("García López, Ana"),
                         ("Ana", "García López"))
        self.assertTrue(ld._iban_valido("ES91 2100 0418 4502 0005 1332"))
        self.assertFalse(ld._iban_valido("ES00 2100 0418 4502 0005 1332"))


class TestCasosCliente(unittest.TestCase):
    def test_crm_sucio(self):
        df = pd.DataFrame({
            "nombre": ["  ANA\u200b GARCÍA ", "Ana Garsía", "LUIS PÉREZ",
                       "N/A", "María José de la Cruz"],
            "email": ["ANA @ GMAIL . COM", "ana@gmial.com",
                      "luis@empresa.es", "null", "mj@empresa.es"],
            "telefono": ["612 34 56 78", "612345679", "+34 655 12 34 56",
                         "-", "0034 677 88 99 00"],
            "ciudad": ["MADRID", "Madrid", "barcelona", "-", "Valencia"],
            "pais": ["España", "Spain", "ES", "-", "ES"],
            "fecha_alta": ["3 ene 2026", "04/01/2026", "2026-02-01",
                           "-", "15/03/2026"],
            "importe": ["1.234,56 €", "10,00 €", "89,90 €", "-", "45 €"],
            "notas": ["VIP", "", "", "pendiente de completar", ""]})
        # fuzzy/separar son experimentales: opt-in explícito, no núcleo v1
        out, informe, extras = ld.limpiar(df, separar_nombre=True, fuzzy=True)
        self.assertEqual(len(out), 5)  # fuzzy no borra
        self.assertEqual(out.loc[0, "nombre"], "Ana García")
        self.assertEqual(out.loc[0, "email"], "ana@gmail.com")
        self.assertEqual(out.loc[0, "telefono"], "+34612345678")
        self.assertTrue(pd.isna(out.loc[3, "nombre"]))
        self.assertEqual(out.loc[4, "nombre_pila"], "María José")
        self.assertGreaterEqual(len(extras["posibles_duplicados"]), 1)
        totales = dict(informe)
        self.assertAlmostEqual(totales["Total importe después"], 1379.46)

    def test_productos(self):
        df = pd.DataFrame({
            "sku": [" abc-001 ", "ABC-001", "xyz-9"],
            "producto": ["Camiseta básica", "Camiseta básica talla M",
                         "iPhone 15 funda"],
            "categoria": ["ROPA", "ropa", "Accesorios"],
            "precio": ["19,99 €", "19,99 €", "$24.50"],
            "stock": ["10", "5", "0"]})
        out, informe, _ = ld.limpiar(df)
        self.assertEqual(len(out), 3)  # SKU repetido puede ser variante
        self.assertEqual(list(out["sku"]), ["ABC-001", "ABC-001", "XYZ-9"])
        self.assertEqual(out.loc[2, "producto"], "iPhone 15 funda")
        self.assertIn("importe_moneda" if "importe_moneda" in out else
                      "precio_moneda", out.columns)
        self.assertTrue(any("SKU repetidos" in k for k, _ in informe))

    def test_extracto_bancario(self):
        df = pd.DataFrame({
            "fecha": ["03/01/2026", "04/01/2026", "05/01/2026", ""],
            "concepto": ["Nómina", "Recibo luz", "Supermercado", "TOTAL"],
            "importe": ["1.850,00", "-72,40", "-54,10", "1.723,50"],
            "saldo": ["2.100,00", "2.027,60", "1.973,50", ""]})
        out, informe, extras = ld.limpiar(df)
        self.assertEqual(len(out), 4)  # total conservado y señalado
        self.assertTrue(any("fila de total" in m
                            for m in extras["filas_revisar"]["motivo"]))
        self.assertAlmostEqual(out["importe"].iloc[:3].sum(), 1723.50)

    def test_facturas_y_porcentajes(self):
        df = pd.DataFrame({
            "factura": ["F-001", "F-002"], "cliente": ["ACME SL", "beta sa"],
            "fecha": ["01/02/2026", "2 feb 2026"],
            "base": ["1.000,00 €", "500,00 €"], "iva": ["21%", "21%"],
            "total": ["1.210,00 €", "605,00 €"]})
        out, informe, _ = ld.limpiar(df)
        self.assertEqual(out.loc[0, "cliente"], "Acme SL")
        self.assertEqual(out.loc[0, "iva"], 21.0)  # puntos, no 0.21
        self.assertAlmostEqual(dict(informe)["Total total después"], 1815.0)

    def test_contacto_y_ciudad_cp(self):
        df = pd.DataFrame({
            "nombre": ["Ana García"], "contacto": ["ana@x.es / 612345678"],
            "ciudad": ["28001 Madrid"]})
        out, _, _ = ld.limpiar(df, separar_contacto=True,
                               separar_ciudad_cp=True)
        self.assertEqual(out.loc[0, "email_extraido"], "ana@x.es")
        self.assertEqual(out.loc[0, "telefono_extraido"], "+34612345678")
        self.assertEqual(out.loc[0, "codigo_postal_extraido"], "28001")
        self.assertEqual(out.loc[0, "ciudad_extraida"], "Madrid")
        self.assertEqual(out.loc[0, "ciudad"], "28001 Madrid")  # original


class TestArchivos(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def cli(self, *args):
        import os
        env = dict(os.environ)
        env["PYTHONPATH"] = os.pathsep.join(
            [str(BASE / "pruebas" / "pylibs"),
             str(BASE.parent / "pruebas" / "pylibs"),
             env.get("PYTHONPATH", "")])
        r = subprocess.run([sys.executable, str(BASE / "clean_data.py"),
                            *map(str, args)], capture_output=True, text=True,
                           env=env)
        self.assertEqual(r.returncode, 0, r.stderr + r.stdout)
        return r.stdout

    def test_csv_cabecera_desplazada_cp1252(self):
        p = self.dir / "clientes.csv"
        p.write_bytes(("Informe de clientes;;;\n;;;\n"
                       "nombre;email;ciudad\n"
                       "José Núñez;jose@x.es;Málaga\n").encode("cp1252"))
        df, origen = ld.leer_csv(p)
        self.assertEqual(list(df.columns), ["nombre", "email", "ciudad"])
        self.assertEqual(df.loc[0, "nombre"], "José Núñez")
        self.assertIn("cabecera_fila=3", origen)

    def test_excel_multihoja_y_formulas(self):
        p = self.dir / "libro.xlsx"
        with pd.ExcelWriter(p, engine="openpyxl") as w:
            pd.DataFrame([["Informe", None], [None, None],
                          ["nombre", "email"], ["Ana", "ana@x.es"]]
                         ).to_excel(w, sheet_name="Clientes", index=False,
                                    header=False)
            pd.DataFrame({"sku": ["a-1"], "precio": ["10,00 €"]}
                         ).to_excel(w, sheet_name="Productos", index=False)
        salida = self.dir / "salida.xlsx"
        self.cli(p, salida)
        hojas = pd.ExcelFile(salida).sheet_names
        self.assertIn("Clientes", hojas)
        self.assertIn("Productos", hojas)
        self.assertIn("RESUMEN", hojas)
        clientes = pd.read_excel(salida, sheet_name="Clientes")
        self.assertEqual(clientes.loc[0, "nombre"], "Ana")

    def test_fusionar_dividir_pivot_json_xml(self):
        a, b = self.dir / "ene.csv", self.dir / "feb.csv"
        a.write_text("nombre,ciudad,importe\nAna,Madrid,10\nLuis,Sevilla,20\n")
        b.write_text("nombre,ciudad,importe\nAna,Madrid,10\nEva,Madrid,5\n")
        salida = self.dir / "fusion.xlsx"
        self.cli(a, b, salida, "--fusionar")
        df = pd.read_excel(salida, sheet_name="DATOS_LIMPIOS")
        self.assertEqual(len(df), 3)  # duplicado entre archivos fuera
        self.assertIn("archivo_origen", df.columns)

        dividido = self.dir / "dividido.xlsx"
        self.cli(salida, dividido, "--hoja", "DATOS_LIMPIOS",
                 "--dividir-por", "ciudad")
        self.assertIn("Madrid", pd.ExcelFile(dividido).sheet_names)

        pivot = self.dir / "pivot.xlsx"
        self.cli(a, pivot, "--resumen-por", "ciudad",
                 "--resumen-valor", "importe")
        resumen = pd.read_excel(pivot, sheet_name="RESUMEN_PIVOT")
        self.assertEqual(resumen["suma_importe"].sum(), 30)

        js = self.dir / "datos.json"
        js.write_text(json.dumps([{"nombre": "ANA", "email": "ANA@X.ES"}]))
        out_json = self.dir / "limpio.json"
        self.cli(js, out_json)
        self.assertEqual(json.loads(out_json.read_text())[0]["email"],
                         "ana@x.es")
        xml = self.dir / "datos.xml"
        xml.write_text("<root><row><nombre>ANA</nombre>"
                       "<email>ANA@X.ES</email></row></root>")
        out_xml = self.dir / "xml.xlsx"
        self.cli(xml, out_xml)
        self.assertEqual(pd.read_excel(out_xml, sheet_name="DATOS_LIMPIOS")
                         .loc[0, "email"], "ana@x.es")

    def test_pdf_bancario_multipagina(self):
        try:
            import pdfplumber  # noqa
        except ImportError:
            self.skipTest("pdfplumber no instalado")
        p = self.dir / "extracto.pdf"
        pdf_tabla_bancaria(p)
        salida = self.dir / "extracto.xlsx"
        self.cli(p, salida, "--pdf-origen")
        hojas = pd.ExcelFile(salida).sheet_names
        datos = [h for h in hojas if h.startswith("tabla")]
        self.assertEqual(len(datos), 1)  # misma estructura: combinadas
        df = pd.read_excel(salida, sheet_name=datos[0])
        self.assertEqual(len(df), 4)  # cabecera repetida eliminada
        self.assertAlmostEqual(df["Importe"].sum(), 1923.50)

    def test_pdf_escaneado_pide_ocr(self):
        try:
            import pdfplumber  # noqa
            from PIL import Image, ImageDraw
        except ImportError:
            self.skipTest("pdfplumber/Pillow no instalados")
        img = Image.new("RGB", (800, 400), "white")
        ImageDraw.Draw(img).text((40, 40), "Factura escaneada 123,45 EUR",
                                 fill="black")
        p = self.dir / "escaneado.pdf"
        img.save(p, "PDF")
        with self.assertRaises(SystemExit):
            ld.leer_pdf(p)


class TestDatasetsPublicos(unittest.TestCase):
    def _limpia_archivo(self, nombre, **kw):
        p = PRUEBAS / nombre
        if not p.exists():
            self.skipTest(f"falta {nombre}")
        df, _ = ld.leer_csv(p) if p.suffix == ".csv" else (None, None)
        return ld.limpiar(df, **kw)

    def test_titanic_wine_bank(self):
        out, _, _ = self._limpia_archivo("titanic.csv")
        self.assertEqual(len(out), 891)
        out, _, _ = self._limpia_archivo("wine.csv")
        self.assertEqual(out.shape[1], 12)
        out, _, _ = self._limpia_archivo(
            "bank-additional/bank-additional.csv")
        self.assertGreater(len(out), 4000)

    def test_online_retail_15k(self):
        p = PRUEBAS / "retail_15k.xlsx"
        if not p.exists():
            self.skipTest("falta retail_15k.xlsx")
        hojas = ld.leer_excel(p)
        out, informe, _ = ld.limpiar(hojas[0][1])
        self.assertEqual(dict(informe)["Duplicados exactos eliminados"], 260)
        self.assertIn("Total UnitPrice después", dict(informe))

    def test_rendimiento_fuzzy_15k(self):
        n = 15000
        df = pd.DataFrame({
            "nombre": [f"Cliente{i} Apellido{i % 3000}" for i in range(n)],
            "email": [f"c{i}@x.es" for i in range(n)],
            "telefono": [f"6{i:08d}"[:9] for i in range(n)],
            "ciudad": ["Madrid"] * n})
        inicio = time.time()
        out, _, extras = ld.limpiar(df)
        self.assertEqual(len(out), n)
        self.assertLess(time.time() - inicio, 60)


if __name__ == "__main__":
    unittest.main(verbosity=2)
