#!/usr/bin/env python3
"""Mejora continua 4 (22 dic 2026): cabeceras E-mail / Mobile / WhatsApp.

Caso real que fallaba: un CRM exportado en inglés con columnas
«E-mail», «Mobile» y «WhatsApp» no se reconocía como email/teléfono
(«e_mail» no contiene «email»; «mobile»/«whatsapp» no estaban en la
lista). El email no se normalizaba ni se señalaba el dudoso o el
repetido, el WhatsApp quedaba sin formato internacional y «Mobile»
pasaba por la vía numérica genérica: 612 345 678 salía como número
612345678.0 en la entrega.

La ampliación es conservadora: «Mailing address» (dirección postal),
«Mobile app» o «Email marketing» (un sí/no) no son columnas de
contacto y deben quedar intactas, sin avisos.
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


class TestCabecerasContacto(unittest.TestCase):
    def test_crm_ingles_email_mobile_whatsapp(self):
        df = pd.DataFrame({
            "nombre": ["Ana", "Luis", "Ana García"],
            "E-mail": [" ANA@Example.COM ", "no-es-email",
                       "ana@example.com"],
            "Mobile": ["612 345 678", "123", "612345678"],
            "WhatsApp": ["+34 699 111 222", "699222333", "699111222"],
        })
        out, informe, extras = ld.limpiar(df)
        d = dict(informe)
        self.assertEqual(len(out), 3)  # ninguna fila se borra
        self.assertEqual(list(out["E-mail"]),
                         ["ana@example.com", "no-es-email",
                          "ana@example.com"])
        # texto internacional, nunca número 612345678.0
        self.assertEqual(list(out["Mobile"]),
                         ["+34612345678", "123", "+34612345678"])
        self.assertEqual(list(out["WhatsApp"]),
                         ["+34699111222", "+34699222333", "+34699111222"])
        revisar = extras["filas_revisar"]
        motivos = {(r.columna, r.motivo) for r in revisar.itertuples()}
        self.assertIn(("E-mail", "email con formato dudoso"), motivos)
        self.assertIn(("E-mail", "email repetido en otra fila"), motivos)
        self.assertIn(("Mobile", "teléfono no válido para su país"),
                      motivos)
        self.assertEqual(d["Emails repetidos en E-mail "
                           "(conservados, revisar)"], 2)

    def test_variantes_email(self):
        for cabecera in ("E-mail", "E-Mail Address", "e mail",
                         "Work E-mail", "E-mail 2"):
            with self.subTest(cabecera=cabecera):
                df = pd.DataFrame({
                    "nombre": ["Ana", "Luis"],
                    cabecera: [" ANA@Example.COM ", "malo"]})
                out, _, extras = ld.limpiar(df)
                self.assertEqual(out[cabecera].iloc[0], "ana@example.com")
                motivos = set(extras["filas_revisar"]["motivo"])
                self.assertIn("email con formato dudoso", motivos)

    def test_variantes_telefono(self):
        for cabecera in ("Mobile", "Mobile number", "WhatsApp",
                         "WhatsApp number", "Cell", "Cellphone",
                         "Telephone", "Tel.", "Tlf", "Tfno",
                         "Contact number", "Número de contacto",
                         "Mobile 2"):
            with self.subTest(cabecera=cabecera):
                df = pd.DataFrame({
                    "nombre": ["Ana", "Luis"],
                    cabecera: ["612 345 678", "123"]})
                out, _, extras = ld.limpiar(df)
                self.assertEqual(out[cabecera].iloc[0], "+34612345678")
                motivos = set(extras["filas_revisar"]["motivo"])
                self.assertIn("teléfono no válido para su país", motivos)

    def test_sin_falsos_positivos(self):
        # Dirección postal, app y opt-in de marketing no son contacto:
        # quedan intactos y sin ningún aviso de email/teléfono.
        df = pd.DataFrame({
            "nombre": ["Ana", "Luis"],
            "Mailing address": ["Calle A 1", "Calle B 2"],
            "Mobile app": ["Android", "iOS"],
            "Email marketing": ["yes", "no"],
            "WhatsApp opt-in": ["yes", "no"],
        })
        out, informe, extras = ld.limpiar(df)
        self.assertEqual(list(out["Mailing address"]),
                         ["Calle A 1", "Calle B 2"])
        self.assertEqual(list(out["Mobile app"]), ["Android", "iOS"])
        self.assertEqual(list(out["Email marketing"]), ["yes", "no"])
        self.assertEqual(list(out["WhatsApp opt-in"]), ["yes", "no"])
        self.assertEqual(len(extras["filas_revisar"]), 0)
        self.assertFalse(any("mail" in k.lower() or "tel" in k.lower()
                             for k, _ in informe
                             if k not in ("Filas entrada",
                                          "Columnas entrada")))

    def test_fuzzy_usa_e_mail_y_mobile(self):
        # El detector experimental de posibles duplicados también debe
        # encontrar las columnas con estas cabeceras.
        df = pd.DataFrame({
            "nombre": ["Ana García", "Ana Garcia"],
            "E-mail": ["ana@example.com", "ana2@example.com"],
            "Mobile": ["+34612345678", "+34612345678"],
            "ciudad": ["Madrid", "Madrid"],
        })
        pares = ld.posibles_duplicados(df)
        self.assertGreaterEqual(len(pares), 1)
        self.assertIn("mismo teléfono", pares["motivo"].iloc[0])

    def test_entrega_excel_como_texto(self):
        # En el .xlsx, Mobile/WhatsApp/E-mail salen como texto (@),
        # igual que telefono/email: Excel no debe reinterpretarlos.
        df = pd.DataFrame({
            "nombre": ["Ana"],
            "E-mail": ["ana@example.com"],
            "Mobile": ["+34612345678"],
            "WhatsApp": ["+34699111222"],
        })
        out, informe, extras = ld.limpiar(df)
        with tempfile.TemporaryDirectory() as tmp:
            salida = Path(tmp) / "salida.xlsx"
            ld.escribir_libro(salida, [{
                "nombre": "Clientes", "df": out, "informe": informe,
                "extras": extras, "origen": "test"}])
            from openpyxl import load_workbook
            ws = load_workbook(salida)["Clientes"]
            cabeceras = {c.value: c.column for c in ws[1]}
            for col in ("E-mail", "Mobile", "WhatsApp"):
                celda = ws.cell(row=2, column=cabeceras[col])
                self.assertEqual(celda.number_format, "@", col)
                self.assertIsInstance(celda.value, str, col)

    def test_csv_europeo_extremo_a_extremo(self):
        with tempfile.TemporaryDirectory() as tmp:
            entrada = Path(tmp) / "clientes.csv"
            entrada.write_bytes(
                "nombre;E-mail;Mobile\n"
                "Ana; ANA@Example.COM ;612 345 678\n"
                "Luis;luis@example.com;699 222 333\n".encode("utf-8"))
            conjuntos = ld._conjuntos_de_archivo(
                entrada, _Args())
            out = conjuntos[0]["df"]
            self.assertEqual(list(out["E-mail"]),
                             ["ana@example.com", "luis@example.com"])
            self.assertEqual(list(out["Mobile"]),
                             ["+34612345678", "+34699222333"])


class _Args:
    numeros = "auto"
    fechas = "auto"
    sin_dedupe = False
    pais = "ES"
    hoja = None
    fuzzy = False
    fuzzy_umbral = 0.88
    separar_nombre = False
    separar_ciudad_cp = False
    separar_contacto = False


if __name__ == "__main__":
    unittest.main()
