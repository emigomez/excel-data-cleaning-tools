#!/usr/bin/env python3
"""Limpieza de Excel/CSV y PDF con tablas -> Excel, para el gig de Fiverr.

NÚCLEO v1 (lo que el gig promete, validado con tests y datos reales):
    - Excel/CSV sucios: cabecera desplazada o ausente, filas/columnas
      vacías, duplicados exactos, formatos de texto, fechas a ISO,
      importes EU/US con totales reconciliados, emails y teléfonos
      normalizados, celdas dudosas conservadas en FILAS_REVISAR e
      informe de cambios (RESUMEN + INFORME_CAMBIOS).
    - PDF digital con tablas -> Excel (tablas multipágina combinadas,
      cabeceras repetidas fuera; escaneado sin texto = error claro).

EXPERIMENTAL (no ofrecido en el gig; no usar en pedidos sin validar
antes con el caso concreto): --fusionar, --dividir-por, --resumen-por
(pivot), --fuzzy, --separar-*, entrada JSON/XML, salida JSON y OCR
(no implementado: el escaneado se detecta y se para).

Ejemplos del núcleo:
    python limpieza_datos.py entrada.csv salida.xlsx
    python limpieza_datos.py entrada.xlsx salida.xlsx          # todas las hojas visibles
    python limpieza_datos.py entrada.xlsx salida.xlsx --hoja Clientes
    python limpieza_datos.py entrada.pdf salida.xlsx           # requiere pdfplumber

Regla de oro: nada destructivo en silencio. Lo dudoso se conserva y va a
FILAS_REVISAR; ningún duplicado no exacto se borra automáticamente.
Todo local: ningún dato sale del equipo.
"""
import argparse, csv, difflib, io, json, re, sys, unicodedata
from collections import Counter, defaultdict
from pathlib import Path
import pandas as pd

VERSION = "3.1.5 (núcleo v1 validado; extras experimentales)"

# ---------------------------------------------------------------- texto
_INVISIBLE = dict.fromkeys(map(ord, "\u200b\u200c\u200d\ufeff\u00ad"), None)
_NULOS = {"", "n/a", "n.a.", "na", "#n/a", "null", "none", "nan", "-", "--",
          "—", "sin datos", "sin dato", "no consta", "no disponible",
          "not available", "s/d"}

def limpia_texto(v):
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return pd.NA
    if not isinstance(v, str):
        return v
    s = unicodedata.normalize("NFC", v).translate(_INVISIBLE)
    s = s.replace("\xa0", " ").replace("\t", " ")
    s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return pd.NA if s.lower() in _NULOS else s

def sin_acentos(s):
    return "".join(c for c in unicodedata.normalize("NFKD", str(s))
                   if not unicodedata.combining(c))

def _norm_col(c):
    return re.sub(r"[^a-z0-9]+", "_", sin_acentos(str(c).lower())).strip("_")

def _norm_clave(v):
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return ""
    return re.sub(r"[^a-z0-9]+", " ", sin_acentos(str(v).lower())).strip()

# ---------------------------------------------------------------- importes
_RE_EU = re.compile(r"^-?\d{1,3}(\.\d{3})+(,\d+)?$|^-?\d+,\d{1,2}$")
_RE_US = re.compile(r"^-?\d{1,3}(,\d{3})+(\.\d+)?$|^-?\d+\.\d{1,2}$")
_MONEDAS = {"€": "EUR", "$": "USD", "£": "GBP", "¥": "JPY"}

def detecta_moneda(v):
    if not isinstance(v, str):
        return None
    for simbolo, codigo in _MONEDAS.items():
        if simbolo in v:
            return codigo
    m = re.search(r"\b(EUR|USD|GBP|MXN|ARS|COP|CLP|PEN|BRL)\b", v, re.I)
    return m.group(1).upper() if m else None

def _limpia_importe_str(v):
    s = str(v).strip().replace("\xa0", " ")
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1].strip()
    if s.endswith("-"):
        neg, s = True, s[:-1].strip()
    s = re.sub(r"\b(EUR|USD|GBP|MXN|ARS|COP|CLP|PEN|BRL)\b", "", s, flags=re.I)
    s = re.sub(r"[€$£¥\s]", "", s)
    if re.fullmatch(r"[+-]?\d{1,3}('\d{3})+([.,]\d+)?", s):
        s = s.replace("'", "")  # miles suizos: 1'234.56
    if s.endswith("%"):
        s = s[:-1]
    return ("-" if neg and not s.startswith("-") else "") + s

def parse_importe(v, locale="auto"):
    """Convierte un importe EU/US a float. Devuelve el original si no puede."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    crudo = str(v).strip()
    if re.search(r"\d\s+\d", crudo) and not re.fullmatch(
            r"-?\d{1,3}([ \xa0]\d{3})+([.,]\d+)?\s*([€$£¥%]|EUR|USD|GBP)?",
            crudo, re.I):
        return v  # varios números en una celda (PDF fusionado): no inventar
    s = _limpia_importe_str(v)
    if s.startswith("+"):
        s = s[1:]
    if not re.fullmatch(r"-?[\d.,]+", s or "") or len(re.sub(r"\D", "", s)) > 15:
        return v
    try:
        if "," in s and "." in s:
            if s.rfind(",") > s.rfind("."):
                return float(s.replace(".", "").replace(",", "."))
            return float(s.replace(",", ""))
        if "," in s:
            ent, _, dec = s.partition(",")
            miles_us = (s.count(",") > 1 or
                        (len(dec) == 3 and 1 <= len(ent.lstrip("-")) <= 3
                         and ent.lstrip("-") != "0"))
            if locale == "us" or (locale == "auto" and miles_us):
                return float(s.replace(",", ""))
            return float(s.replace(",", "."))
        if "." in s and locale == "eu" and re.fullmatch(r"-?\d{1,3}(\.\d{3})+", s):
            return float(s.replace(".", ""))
        return float(s)
    except ValueError:
        return v

def _vota_locale(serie):
    eu = us = 0
    for v in serie.dropna().astype(str).head(500):
        s = _limpia_importe_str(v)
        if _RE_EU.match(s) and not _RE_US.match(s):
            eu += 1
        elif _RE_US.match(s) and not _RE_EU.match(s):
            us += 1
    return "eu" if eu > us else "us" if us > eu else "auto"

# ---------------------------------------------------------------- teléfono / email / país
# país -> (prefijo, longitudes nacionales válidas)
_PAISES = {"ES": ("34", {9}), "US": ("1", {10}), "CA": ("1", {10}),
           "MX": ("52", {10}), "GB": ("44", {10}), "FR": ("33", {9}),
           "DE": ("49", {10, 11}), "IT": ("39", {9, 10}), "PT": ("351", {9}),
           "AR": ("54", {10, 11}), "CO": ("57", {10}), "CL": ("56", {9}),
           "PE": ("51", {9}), "BR": ("55", {10, 11}), "NL": ("31", {9}),
           "BE": ("32", {8, 9}), "CH": ("41", {9}), "AT": ("43", {9, 10}),
           "IE": ("353", {9}), "PL": ("48", {9})}
_ALIAS_PAIS = {
    "espana": "ES", "spain": "ES", "es": "ES", "estados unidos": "US",
    "united states": "US", "usa": "US", "us": "US", "eeuu": "US",
    "mexico": "MX", "mx": "MX", "reino unido": "GB", "united kingdom": "GB",
    "uk": "GB", "gb": "GB", "inglaterra": "GB", "francia": "FR",
    "france": "FR", "fr": "FR", "alemania": "DE", "germany": "DE",
    "de": "DE", "italia": "IT", "italy": "IT", "it": "IT",
    "portugal": "PT", "pt": "PT", "argentina": "AR", "ar": "AR",
    "colombia": "CO", "co": "CO", "chile": "CL", "cl": "CL",
    "peru": "PE", "pe": "PE", "brasil": "BR", "brazil": "BR", "br": "BR",
    "canada": "CA", "ca": "CA", "paises bajos": "NL", "netherlands": "NL",
    "nl": "NL", "belgica": "BE", "belgium": "BE", "be": "BE",
    "suiza": "CH", "switzerland": "CH", "ch": "CH", "austria": "AT",
    "at": "AT", "irlanda": "IE", "ireland": "IE", "ie": "IE",
    "polonia": "PL", "poland": "PL", "pl": "PL"}

def normaliza_pais(v):
    if not isinstance(v, str):
        return v
    return _ALIAS_PAIS.get(_norm_clave(v), v.strip())

def _parse_telefono_full(v, pais="ES"):
    """Devuelve (valor, válido). Extensión se conserva como ' x123'."""
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return v, True
    s = str(v).strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    ext = ""
    m = re.search(r"(?i)(?:ext\.?|x|anexo)\s*(\d{1,6})\s*$", s)
    if m:
        ext, s = " x" + m.group(1), s[:m.start()]
    d = re.sub(r"[^\d+]", "", s)
    if d.startswith("00"):
        d = "+" + d[2:]
    pais = normaliza_pais(str(pais).upper()) if pais else "ES"
    if d.startswith("+"):
        digitos = d[1:]
        valido = digitos.isdigit() and 7 <= len(digitos) <= 15
        # prefijo conocido: comprobar longitud nacional
        for codigo, (prefijo, largos) in _PAISES.items():
            if digitos.startswith(prefijo) and len(digitos) - len(prefijo) in largos:
                valido = True
                break
        return (d + ext if valido else str(v).strip()), valido
    if not d.isdigit():
        return str(v).strip(), False
    if pais in _PAISES:
        prefijo, largos = _PAISES[pais]
        nacional = d
        if nacional.startswith("0") and pais in ("GB", "FR", "DE", "NL", "BE", "CH", "AT", "IE", "MX"):
            nacional = nacional[1:]  # cero troncal
        if len(nacional) in largos:
            if pais == "ES" and nacional[0] not in "6789":
                return str(v).strip(), False
            return "+" + prefijo + nacional + ext, True
        if d.startswith(prefijo) and len(d) - len(prefijo) in largos:
            return "+" + d + ext, True
    return str(v).strip(), False

def parse_telefono(v, pais="ES"):
    return _parse_telefono_full(v, pais)[0]

_RE_EMAIL = re.compile(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")

def normaliza_email(v):
    """Devuelve (valor, válido, corregido). Arregla espacios y mailto:."""
    if not isinstance(v, str):
        return v, True, False
    original = v
    s = re.sub(r"(?i)^mailto:", "", v.strip()).lower()
    s = re.sub(r"\s*@\s*", "@", s)
    s = re.sub(r"\s*\.\s*", ".", s)
    s = s.strip(" <>;,")
    valido = bool(_RE_EMAIL.match(s)) and ".." not in s
    return (s if valido else original.strip()), valido, (s != original.strip())

# Cabeceras de contacto habituales en CRM/exportaciones: «E-mail» se
# normaliza a e_mail (no contiene «email») y «Mobile»/«WhatsApp» no
# estaban en la lista, así que no se normalizaban y «Mobile» salía
# como número (612345678.0). Detección por tokens, conservadora:
# «Mailing address», «Mobile app» o «Email marketing» no son contacto.
_NO_CONTACTO = {"marketing", "campaign", "campana", "status", "estado",
                "verified", "verificado", "valid", "valido", "domain",
                "dominio", "provider", "proveedor", "type", "tipo",
                "opt", "consent", "consentimiento", "subscribed",
                "subscription", "sent", "enviado", "opened", "clicked",
                "app", "device", "dispositivo", "os", "platform",
                "plataforma", "model", "modelo", "brand", "marca"}

def _es_columna_email(lc):
    """lc = _norm_col(cabecera). True si es columna de emails."""
    tokens = lc.split("_")
    if _NO_CONTACTO & set(tokens):
        return False
    if lc == "mail":
        return True
    if any(a == "e" and b == "mail" for a, b in zip(tokens, tokens[1:])):
        return True
    return any(t.startswith(("email", "correo")) for t in tokens)

def _es_columna_telefono(lc):
    """lc = _norm_col(cabecera). True si es columna de teléfonos."""
    tokens = lc.split("_")
    if _NO_CONTACTO & set(tokens):
        return False
    if any(t.startswith(("telefono", "telephone", "phone", "movil",
                         "celular", "mobile", "whatsapp", "cellphone"))
           or t == "cell" or re.fullmatch(r"(tel|tlf|tfno)\d*", t)
           for t in tokens):
        return True
    # «Contact number» / «Número de contacto»
    return bool({"contact", "contacto"} & set(tokens)
                and {"number", "numero", "num"} & set(tokens))

# ---------------------------------------------------------------- nombres
_PARTICULAS = {"de", "del", "la", "las", "los", "y", "e", "da", "do", "van", "von"}
_SIGLAS = {"SL", "SA", "SLU", "SRL", "LLC", "INC", "LTD", "GMBH", "BV", "NV"}

def titulo_seguro(v):
    if not isinstance(v, str) or not v:
        return v
    if v != v.upper() and v != v.lower() and not re.search(r"(?i)\bmc[a-z]{2,}\b", v):
        return v
    out = []
    for i, w in enumerate(v.split(" ")):
        if w.upper().strip(".,") in _SIGLAS:
            out.append(w.upper())
        elif w.lower() in _PARTICULAS and i > 0:
            out.append(w.lower())
        elif re.match(r"(?i)^mc[a-z]", w):
            out.append("Mc" + w[2:].capitalize())
        elif re.match(r"(?i)^o'[a-z]", w):
            out.append("O'" + w[2:].capitalize())
        else:
            out.append("-".join(p.capitalize() for p in w.split("-")))
    return " ".join(out)

_NOMBRES_COMPUESTOS = {"maria jose", "maria del carmen", "maria angeles",
    "maria pilar", "maria teresa", "maria luisa", "juan carlos",
    "juan jose", "juan antonio", "jose maria", "jose antonio",
    "jose luis", "jose manuel", "francisco javier", "ana maria",
    "maria dolores", "maria isabel", "maria cristina"}

def separa_nombre(v):
    """(nombre_pila, apellidos). Heurística conservadora, original intacto."""
    if not isinstance(v, str) or len(v.split()) < 2:
        return (v, pd.NA) if isinstance(v, str) else (pd.NA, pd.NA)
    if "," in v:  # Apellidos, Nombre
        apellidos, _, nombre = v.partition(",")
        return nombre.strip(), apellidos.strip()
    palabras = v.split()
    clave2 = _norm_clave(" ".join(palabras[:2]))
    clave3 = _norm_clave(" ".join(palabras[:3]))
    n = 3 if clave3 in _NOMBRES_COMPUESTOS else 2 if clave2 in _NOMBRES_COMPUESTOS else 1
    if len(palabras) - n < 1:
        n = 1
    return " ".join(palabras[:n]), " ".join(palabras[n:])

# ---------------------------------------------------------------- fechas
_FORMATOS_DMY = ["%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y",
                 "%d/%m/%y", "%Y-%m-%d %H:%M:%S", "%d/%m/%Y %H:%M",
                 "%d/%m/%Y %H:%M:%S"]
_FORMATOS_MDY = ["%Y-%m-%d", "%Y/%m/%d", "%m/%d/%Y", "%m-%d-%Y",
                 "%m/%d/%y", "%Y-%m-%d %H:%M:%S", "%m/%d/%Y %H:%M"]
_MESES = {m: i + 1 for i, m in enumerate(
    ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
     "agosto", "septiembre", "octubre", "noviembre", "diciembre"])}
_MESES.update({m[:3]: n for m, n in list(_MESES.items())})
_MESES.update({"set": 9, "sept": 9})
_MESES.update({m: i + 1 for i, m in enumerate(
    ["january", "february", "march", "april", "may", "june", "july",
     "august", "september", "october", "november", "december"])})
_MESES.update({m[:3]: n for m, n in list(_MESES.items()) if len(m) > 3})

def parse_fecha(v, orden="dmy"):
    """ISO o None si no encaja (no reinterpretar en silencio)."""
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return None
    if hasattr(v, "strftime") and not isinstance(v, str):
        return v.strftime("%Y-%m-%d")
    s = str(v).strip()
    if re.fullmatch(r"(19|20)\d{6}", s):  # AAAAMMDD compacto, inequívoco
        f = pd.to_datetime(s, format="%Y%m%d", errors="coerce")
        return None if pd.isna(f) else f.strftime("%Y-%m-%d")
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}([ T]\d{2}:\d{2}(:\d{2})?)?", s):
        f = pd.to_datetime(s, errors="coerce")
        return None if pd.isna(f) else f.strftime("%Y-%m-%d")
    # 3 ene 2026 / 3 de enero de 2026 / Jan 3, 2026 / 3 January 2026
    t = sin_acentos(s.lower()).replace(",", " ")
    t = re.sub(r"\bde\b", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    m = re.fullmatch(r"(\d{1,2})[- ]([a-z]{3,10})\.?[- ](\d{2,4})", t)
    if m and m.group(2) in _MESES:
        anio = int(m.group(3))
        if anio < 100:
            anio += 2000
        try:
            return pd.Timestamp(anio, _MESES[m.group(2)],
                                int(m.group(1))).strftime("%Y-%m-%d")
        except ValueError:
            return None
    m = re.fullmatch(r"([a-z]{3,10})\.? (\d{1,2}) (\d{4})", t)
    if m and m.group(1) in _MESES:
        try:
            return pd.Timestamp(int(m.group(3)), _MESES[m.group(1)],
                                int(m.group(2))).strftime("%Y-%m-%d")
        except ValueError:
            return None
    for fmt in (_FORMATOS_DMY if orden != "mdy" else _FORMATOS_MDY):
        f = pd.to_datetime(s, format=fmt, errors="coerce")
        if not pd.isna(f):
            return f.strftime("%Y-%m-%d")
    return None

def _vota_orden_fecha(serie):
    dmy = mdy = ambiguas = 0
    for v in serie.dropna().astype(str):
        m = re.fullmatch(r"(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})", v.strip())
        if not m:
            continue
        a, b = int(m.group(1)), int(m.group(2))
        if a > 12 and b <= 12:
            dmy += 1
        elif b > 12 and a <= 12:
            mdy += 1
        elif a <= 12 and b <= 12 and a != b:
            ambiguas += 1
    return ("mdy" if mdy > dmy else "dmy"), ambiguas

def _iban_valido(s):
    t = re.sub(r"\s+", "", str(s)).upper()
    if not re.fullmatch(r"[A-Z]{2}\d{2}[A-Z0-9]{11,30}", t):
        return False
    reordenado = t[4:] + t[:4]
    resto = 0
    for c in reordenado:
        resto = (resto * (10 if c.isdigit() else 100) +
                 (int(c) if c.isdigit() else ord(c) - 55)) % 97
    return resto == 1

# Filas agregadas de factura/extracto: no son detalle y nunca deben
# sumarse con él (doble conteo silencioso en la reconciliación).
# Etiquetas conservadoras: «Total blackout» o «Totalmente pagado»
# son conceptos, no totales, y no encajan aquí.
_ETIQUETAS_TOTAL = {
    "total", "totales", "total general", "grand total", "total factura",
    "total a pagar", "importe total", "suma total", "total neto",
    "total bruto", "total con iva", "total sin iva",
    "total iva incluido", "total due", "amount due", "balance due",
    "total amount", "amount total"}

def _clase_fila_total(v):
    """'subtotal', 'total' o None según la etiqueta de una celda."""
    if not isinstance(v, str):
        return None
    etiqueta = _norm_clave(v)  # sin acentos ni puntuación: TOTAL: -> total
    if etiqueta in ("subtotal", "sub total", "total parcial") or \
            re.fullmatch(r"sub ?total .+", etiqueta):
        return "subtotal"
    if etiqueta in _ETIQUETAS_TOTAL:
        return "total"
    return None

def _es_columna_importe(lc):
    """¿La cabecera normalizada es una columna de dinero?

    Incluye las cabeceras habituales de factura europea (precio
    unitario, base imponible, cuota IVA, subtotal, total factura):
    sin esto se convertían por la vía genérica, sin totales
    reconciliados ni aviso de ambiguo o de monedas mezcladas.
    Conservador a propósito: «total unidades» es un conteo y
    «tipo IVA» un porcentaje, no dinero que sumar."""
    if any(k in lc for k in ("importe", "amount", "saldo", "balance",
                             "coste", "costo", "unitprice", "unit_price",
                             "debe", "haber", "debit", "credit",
                             "descuento", "discount", "porcentaje",
                             "percent")):
        return True
    if lc in ("precio", "price", "total", "iva", "vat_rate") or \
            lc.endswith(("_precio", "_price", "_total")):
        return True
    return bool(
        re.search(r"(^|_)(precios?|prices?|sub_?total|pvp)(_|$)", lc)
        or re.search(r"(^|_)((amount|total|balance|payment)_due|"
                     r"due_(amount|total|balance|payment))(_|$)", lc)
        or re.search(r"(^|_)(base_(imponible|gravable)|taxable_base|"
                     r"tax_base|cuota_(de_)?iva|iva_cuota)(_|$)", lc)
        or re.search(r"(^|_)total_(factura|linea|neto|bruto|general|"
                     r"a_pagar|con_iva|sin_iva|iva_incluido|iva|due)"
                     r"(_|$)", lc))


def _es_columna_fecha(lc):
    """Fecha, sin secuestrar importes «due»: «amount due» es dinero,
    «due date»/«fecha de vencimiento» son fechas."""
    if any(k in lc for k in ("fecha", "date", "nacimiento", "alta",
                             "vencimiento")):
        return True
    return "due" in lc and not _es_columna_importe(lc)

def _es_columna_id_fiscal(lc):
    """NIF/CIF/DNI/VAT number, sin secuestrar «vat amount»/«vat_rate»."""
    if _es_columna_importe(lc):
        return False
    return any(k in lc for k in ("nif", "cif", "dni", "nie", "tax_id")) \
        or "vat" in lc.split("_")

# ---------------------------------------------------------------- lectura
_CABECERAS_CONOCIDAS = {
    "nombre", "name", "apellido", "apellidos", "email", "correo", "mail",
    "telefono", "phone", "movil", "mobile", "whatsapp", "celular",
    "telephone", "ciudad", "city", "pais", "country",
    "direccion", "address", "fecha", "date", "importe", "amount", "total",
    "precio", "price", "cantidad", "quantity", "sku", "producto", "product",
    "cliente", "customer", "proveedor", "supplier", "factura", "invoice",
    "concepto", "descripcion", "description", "saldo", "balance", "iva",
    "stock", "categoria", "category", "codigo", "code", "id", "estado",
    "status", "empresa", "company", "cp", "postal", "zip"}

def _parece_dato(v):
    s = str(v).strip()
    return bool(re.fullmatch(r"-?[\d.,]+ ?[€$£%]?", s) or
                re.fullmatch(r"\d{1,4}[/-]\d{1,2}[/-]\d{1,4}", s) or
                "@" in s or re.fullmatch(r"\+?[\d ()-]{7,}", s))

def detectar_cabecera(bruto, max_filas=15):
    """Índice de la fila de cabecera: puntúa texto único/conocido y penaliza
    filas de datos. Resuelve títulos y filas vacías antes de la cabecera."""
    mejor, mejor_puntos = 0, -10**9
    for i in range(min(max_filas, len(bruto))):
        valores = [limpia_texto(v) for v in bruto.iloc[i]]
        rellenos = [v for v in valores if not pd.isna(v)]
        if len(rellenos) < 1:
            continue
        textos = [str(v) for v in rellenos]
        puntos = len(rellenos) * 2 + len(set(map(_norm_clave, textos)))
        puntos += sum(4 for t in textos
                      if set(_norm_col(t).split("_")) & _CABECERAS_CONOCIDAS)
        puntos -= sum(4 for t in textos if _parece_dato(t))
        puntos -= sum(2 for t in textos if len(t) > 45)
        if i + 1 < len(bruto):
            siguiente = [limpia_texto(v) for v in bruto.iloc[i + 1]]
            puntos += sum(1 for v in siguiente if not pd.isna(v))
        puntos -= i * 0.1  # a igualdad, la primera
        if puntos > mejor_puntos:
            mejor, mejor_puntos = i, puntos
    return mejor

def _desde_bruto(bruto):
    # Cabecera estructurada pero en blanco (",,," antes de los datos):
    # es la cabecera, no hay que comerse la primera fila de datos.
    for i in range(min(15, len(bruto))):
        valores = [limpia_texto(v) for v in bruto.iloc[i]]
        if len(valores) > 1 and all(pd.isna(v) for v in valores):
            siguiente = [str(limpia_texto(v)) for v in bruto.iloc[i + 1]
                         if pd.notna(limpia_texto(v))] \
                if i + 1 < len(bruto) else []
            es_cabecera = any(set(_norm_col(t).split("_"))
                              & _CABECERAS_CONOCIDAS for t in siguiente)
            parece_datos = any(_parece_dato(t) for t in siguiente)
            if siguiente and parece_datos and not es_cabecera:
                df = bruto.iloc[i + 1:].copy()
                df.columns = [f"columna_{j+1}" for j in range(len(valores))]
                return df.reset_index(drop=True), i
            continue
        break
    fila = detectar_cabecera(bruto)
    # Sin cabecera: la fila elegida parece datos (emails/números/fechas)
    # y no contiene ninguna palabra de cabecera conocida. Conservarla
    # como dato con columnas genéricas; perderla sería silencioso.
    valores = [limpia_texto(v) for v in bruto.iloc[fila]]
    rellenos = [str(v) for v in valores if pd.notna(v)]
    conocidas = any(set(_norm_col(t).split("_")) & _CABECERAS_CONOCIDAS
                    for t in rellenos)
    datos_like = sum(1 for t in rellenos if _parece_dato(t))
    if rellenos and not conocidas and datos_like >= max(1, len(rellenos) - 1) \
            and fila + 1 < len(bruto):
        df = bruto.iloc[fila:].copy()
        df.columns = [f"columna_{j+1}" for j in range(len(valores))]
        fantasma = [c for c in df.columns
                    if df[c].map(limpia_texto).isna().all()]
        return df.drop(columns=fantasma).reset_index(drop=True), -1
    df = bruto.iloc[fila + 1:].copy()
    df.columns = [str(c).strip() if pd.notna(c) and str(c).strip()
                  else f"columna_{i+1}"
                  for i, c in enumerate(bruto.iloc[fila])]
    # columnas fantasma por delimitador final: cabecera y datos vacíos
    fantasma = [c for c in df.columns if c.startswith("columna_")
                and df[c].map(limpia_texto).isna().all()]
    return df.drop(columns=fantasma).reset_index(drop=True), fila

def leer_csv(path):
    raw = Path(path).read_bytes()
    if not raw.strip():
        sys.exit(f"El archivo {Path(path).name} está vacío: nada que limpiar.")
    texto, enc = None, "utf-8-sig"
    # Excel exporta a menudo UTF-16 (con BOM o con NULs alternos)
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")) or (
            len(raw) > 100 and raw[1:200:2].count(0) > 40):
        texto, enc = raw.decode("utf-16"), "utf-16"
    elif raw.startswith((b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff")):
        texto, enc = raw.decode("utf-32"), "utf-32"
    else:
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                texto = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
    if "\x00" in texto:
        sys.exit(f"{Path(path).name} no parece un CSV de texto "
                 "(contiene bytes binarios). Revisa el formato de origen.")
    if not texto.strip():
        sys.exit(f"El archivo {Path(path).name} está vacío: nada que limpiar.")
    muestra = "\n".join(texto.splitlines()[:20])
    try:
        delim = csv.Sniffer().sniff(muestra, delimiters=",;\t|").delimiter
    except csv.Error:
        delim = max(",;\t|", key=muestra.count)
    try:
        bruto = pd.read_csv(io.StringIO(texto), sep=delim, dtype=str,
                            keep_default_na=False, header=None)
    except pd.errors.ParserError as e:
        sys.exit(f"CSV con filas irregulares en {Path(path).name}: {e}. "
                 "Revisa comillas sin cerrar o columnas de más en esa línea.")
    except pd.errors.EmptyDataError:
        sys.exit(f"El archivo {Path(path).name} está vacío: nada que limpiar.")
    df, fila = _desde_bruto(bruto)
    cabecera = "sin_cabecera" if fila < 0 else f"cabecera_fila={fila+1}"
    return df, (f"csv delimitador={delim!r} codificacion={enc} {cabecera}")

def _info_excel(path):
    """Fórmulas y hojas ocultas: se informan, no se pierden en silencio."""
    info = []
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=False, data_only=False)
        formulas = 0
        for ws in wb.worksheets:
            if ws.sheet_state != "visible":
                info.append(f"hoja oculta no procesada: {ws.title}")
            for rango in ws.merged_cells.ranges:
                if rango.min_col == rango.max_col and rango.max_row > rango.min_row:
                    info.append(f"celdas combinadas verticales en {ws.title} "
                                f"({rango}): valor rellenado en todas las filas")
                elif rango.max_col > rango.min_col:
                    info.append(f"celdas combinadas horizontales en {ws.title} "
                                f"({rango}): revisar a mano, solo la primera "
                                "celda lleva valor")
            for fila in ws.iter_rows():
                formulas += sum(1 for c in fila
                                if isinstance(c.value, str)
                                and c.value.startswith("="))
        if formulas:
            info.append(f"{formulas} celdas con fórmula: se conservan los "
                        "valores calculados, no las fórmulas")
        wb.close()
    except Exception:
        pass
    return info

def _rellenar_combinadas_verticales(path, nombre, bruto):
    """Una ciudad combinada en 3 filas es el valor de las 3, no 2 vacíos."""
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=False, data_only=True)
        ws = wb[nombre]
        for rango in ws.merged_cells.ranges:
            if rango.min_col == rango.max_col and rango.max_row > rango.min_row:
                valor = bruto.iat[rango.min_row - 1, rango.min_col - 1] \
                    if rango.min_row - 1 < len(bruto) and \
                    rango.min_col - 1 < len(bruto.columns) else None
                for r in range(rango.min_row, rango.max_row + 1):
                    if r - 1 < len(bruto) and rango.min_col - 1 < len(bruto.columns):
                        bruto.iat[r - 1, rango.min_col - 1] = valor
        wb.close()
    except Exception:
        pass
    return bruto

def leer_excel(path, hoja=None):
    """Devuelve lista de (nombre_hoja, df, origen). Sin hoja: todas las visibles."""
    try:
        xls = pd.ExcelFile(path)
    except Exception as e:
        sys.exit(f"No se pudo abrir {Path(path).name} como Excel ({e}). "
                 "Si es .xls antiguo o está corrupto, ábrelo y guárdalo "
                 "como .xlsx antes de limpiarlo.")
    hojas = xls.sheet_names
    if hoja is not None:
        hojas = [hojas[int(hoja)] if str(hoja).isdigit() else hoja]
    else:
        try:
            from openpyxl import load_workbook
            wb = load_workbook(path, read_only=True)
            visibles = [ws.title for ws in wb.worksheets
                        if ws.sheet_state == "visible"]
            wb.close()
            hojas = [h for h in hojas if h in visibles] or hojas
        except Exception:
            pass
    salida = []
    for nombre in hojas:
        try:
            bruto = pd.read_excel(xls, sheet_name=nombre, dtype=str, header=None)
        except Exception as e:
            sys.exit(f"No se pudo leer la hoja {nombre!r} de "
                     f"{Path(path).name} ({e}).")
        if bruto.empty or bruto.dropna(how="all").empty:
            salida.append((nombre, pd.DataFrame(),
                           f"excel hoja={nombre} (vacía, omitida)"))
            continue
        bruto = _rellenar_combinadas_verticales(path, nombre, bruto)
        df, fila = _desde_bruto(bruto)
        cabecera = "sin_cabecera" if fila < 0 else f"cabecera_fila={fila+1}"
        salida.append((nombre, df, f"excel hoja={nombre} {cabecera}"))
    return salida

def leer_json(path):
    texto = Path(path).read_text(encoding="utf-8-sig")
    try:
        datos = json.loads(texto)
    except json.JSONDecodeError:
        datos = [json.loads(l) for l in texto.splitlines() if l.strip()]
    if isinstance(datos, dict):
        for clave in ("data", "items", "records", "results"):
            if isinstance(datos.get(clave), list):
                datos = datos[clave]
                break
        else:
            datos = [datos]
    return pd.json_normalize(datos).astype(object), "json"

def leer_pdf(path, combinar=True, con_origen=False):
    try:
        import pdfplumber
    except ImportError:
        sys.exit("Para PDF instala pdfplumber: pip install pdfplumber")
    tablas, avisos = [], []
    hay_texto = False
    try:
        pdf_ctx = pdfplumber.open(path)
    except Exception as e:
        sys.exit(f"No se pudo abrir {Path(path).name} como PDF ({e}). "
                 "¿Está corrupto o protegido con contraseña?")
    with pdf_ctx as pdf:
        for n, page in enumerate(pdf.pages, 1):
            try:
                extraidas = page.extract_tables() or []
                texto_pagina = (page.extract_text() or "").strip()
            except Exception as e:
                sys.exit(f"Error leyendo la página {n} de "
                         f"{Path(path).name} ({e}).")
            hay_texto = hay_texto or bool(texto_pagina)
            if not extraidas and not texto_pagina:
                avisos.append(f"página {n}: sin texto seleccionable "
                              "(posible escaneado, hace falta OCR)")
            for t in extraidas:
                filas = [[("" if c is None else
                           re.sub(r"\s+", " ", str(c).replace("\n", " ")).strip())
                          for c in fila] for fila in t]
                filas = [f for f in filas if any(f)]
                if len(filas) < 2:
                    continue
                if any(not c for c in filas[0]) and len(filas) > 2:
                    cab = [(a + " " + b).strip()
                           for a, b in zip(filas[0], filas[1])]
                    filas = [cab] + filas[2:]
                ancho = max(len(f) for f in filas)
                filas = [f + [""] * (ancho - len(f)) for f in filas]
                cab = [c or f"columna_{i+1}" for i, c in enumerate(filas[0])]
                df = pd.DataFrame(filas[1:], columns=cab)
                if con_origen:
                    df.insert(0, "pagina_pdf", n)
                if len(df) and df.astype(str).apply(
                        lambda s: s.str.len()).max().max() > 120:
                    avisos.append(f"página {n}: celdas muy largas, revisar "
                                  "tabla compleja/celdas fusionadas")
                tablas.append((f"p{n}_tabla{len(tablas)+1}", df))
    if not tablas:
        if hay_texto:
            sys.exit("El PDF tiene texto pero ninguna tabla detectable: "
                     "no hay nada que convertir a Excel sin trabajo manual.")
        sys.exit("No se encontraron tablas ni texto en el PDF: parece "
                 "escaneado y haría falta OCR (no incluido en el núcleo v1).")
    if combinar and len(tablas) > 1:
        grupos, orden = {}, []
        for nombre, df in tablas:
            firma = tuple(_norm_col(c) for c in df.columns
                          if c != "pagina_pdf")
            if firma not in grupos:
                grupos[firma] = []
                orden.append(firma)
            grupos[firma].append(df)
        combinadas = []
        for i, firma in enumerate(orden, 1):
            partes = grupos[firma]
            if len(partes) == 1:
                combinadas.append((f"tabla{i}", partes[0]))
            else:
                base = partes[0].copy()
                for otra in partes[1:]:
                    otra = otra.copy()
                    otra.columns = base.columns[:len(otra.columns)]
                    base = pd.concat([base, otra], ignore_index=True)
                avisos.append(f"{len(partes)} tablas con la misma estructura "
                              f"combinadas en tabla{i} (cabeceras repetidas "
                              "se eliminan en la limpieza)")
                combinadas.append((f"tabla{i}", base))
        tablas = combinadas
    return tablas, avisos

# ---------------------------------------------------------------- fuzzy
def posibles_duplicados(df, umbral=0.88):
    """Pares sospechosos para revisión humana. Nunca borra nada."""
    cols = {_norm_col(c): c for c in df.columns}
    def busca(*claves):
        for k in claves:
            for nc, c in cols.items():
                if k in nc:
                    return c
        return None
    c_nombre = busca("nombre", "name", "cliente", "customer", "empresa", "company")
    c_email = next((c for nc, c in cols.items()
                    if _es_columna_email(nc)), None)
    c_tel = next((c for nc, c in cols.items()
                  if _es_columna_telefono(nc)), None)
    c_ciudad = busca("ciudad", "city")
    if not c_nombre or len(df) < 2:
        return pd.DataFrame(columns=["fila_a", "fila_b", "similitud",
                                     "motivo", "valor_a", "valor_b"])
    registros = []
    for idx, fila in df.iterrows():
        nombre = _norm_clave(fila.get(c_nombre))
        if not nombre:
            continue
        registros.append({
            "idx": idx, "nombre": nombre, "tokens": nombre.split(),
            "email": _norm_clave(fila.get(c_email)) if c_email else "",
            "tel": re.sub(r"\D", "", str(fila.get(c_tel) or "")) if c_tel else "",
            "ciudad": _norm_clave(fila.get(c_ciudad)) if c_ciudad else "",
            "visible": str(fila.get(c_nombre))})
    bloques = defaultdict(list)
    for r in registros:
        if r["tel"]:
            bloques[("tel", r["tel"])].append(r)
        if r["email"]:
            bloques[("email", r["email"])].append(r)
        if len(r["tokens"]) >= 2:
            bloques[("ape", r["tokens"][-1], r["ciudad"])].append(r)
            bloques[("ini", r["tokens"][0], r["tokens"][-1][:1])].append(r)
    pares, vistos = [], set()
    for clave, grupo in bloques.items():
        if len(grupo) > 200:
            continue
        for i in range(len(grupo)):
            for j in range(i + 1, len(grupo)):
                a, b = grupo[i], grupo[j]
                par = tuple(sorted((a["idx"], b["idx"])))
                if par in vistos:
                    continue
                vistos.add(par)
                sim_nombre = difflib.SequenceMatcher(
                    None, a["nombre"], b["nombre"]).ratio()
                motivos, puntos = [], sim_nombre * 0.55
                if a["tel"] and a["tel"] == b["tel"]:
                    puntos += 0.30
                    motivos.append("mismo teléfono")
                elif a["email"] and b["email"]:
                    sim_email = difflib.SequenceMatcher(
                        None, a["email"], b["email"]).ratio()
                    puntos += sim_email * 0.30
                    if sim_email > 0.85:
                        motivos.append("email casi idéntico")
                if a["ciudad"] and a["ciudad"] == b["ciudad"]:
                    puntos += 0.15
                    motivos.append("misma ciudad")
                if sim_nombre >= 0.85:
                    motivos.insert(0, "nombre muy parecido")
                if puntos >= umbral or (sim_nombre >= 0.92 and motivos):
                    pares.append({
                        "fila_a": int(a["idx"]) + 1, "fila_b": int(b["idx"]) + 1,
                        "similitud": round(min(puntos, 1.0), 3),
                        "motivo": ", ".join(motivos) or "nombre muy parecido",
                        "valor_a": a["visible"], "valor_b": b["visible"]})
    pares.sort(key=lambda p: -p["similitud"])
    return pd.DataFrame(pares[:1000],
                        columns=["fila_a", "fila_b", "similitud", "motivo",
                                 "valor_a", "valor_b"])

# ---------------------------------------------------------------- limpieza
def limpiar(df, numeros="auto", fechas="auto", dedupe=True, pais="ES",
            fuzzy=False, fuzzy_umbral=0.88, separar_nombre=False,
            separar_ciudad_cp=False, separar_contacto=False):
    """Devuelve (df_limpio, informe, extras). extras: posibles_duplicados,
    filas_revisar y resumen en lenguaje claro para el cliente."""
    informe, revisar = [], []
    df = df.copy()
    informe += [("Filas entrada", len(df)), ("Columnas entrada", len(df.columns))]
    df.columns = [re.sub(r"\s+", " ", str(c)).strip() or f"columna_{i+1}"
                  for i, c in enumerate(df.columns)]
    vistos, cols = {}, []
    for c in df.columns:
        vistos[c] = vistos.get(c, 0) + 1
        cols.append(c if vistos[c] == 1 else f"{c}_{vistos[c]}")
    df.columns = cols
    if "_fila_original" in df.columns:
        df = df.rename(columns={"_fila_original": "_fila_original (cliente)"})
    df.insert(0, "_fila_original", range(1, len(df) + 1))

    nulos_disfrazados = 0
    for c in df.columns[1:]:
        if df[c].dtype == object:
            antes = df[c]
            df[c] = antes.map(limpia_texto)
            nulos_disfrazados += int((antes.notna() & df[c].isna() &
                antes.astype(str).str.strip().ne("")).sum())
    if nulos_disfrazados:
        informe.append(("Nulos disfrazados convertidos a vacío "
                        "(N/A, null, -, sin datos…)", nulos_disfrazados))

    # cabeceras repetidas dentro de los datos (PDF multipágina, pegados)
    claves_cab = [_norm_clave(c) for c in df.columns]
    repetidas = df.apply(lambda f: sum(
        1 for v, k in zip(f, claves_cab)
        if _norm_clave(v) and _norm_clave(v) == k) >= max(2, len(df.columns) - 1),
        axis=1) if len(df) else pd.Series(dtype=bool)
    if repetidas.any():
        informe.append(("Filas de cabecera repetida eliminadas",
                        int(repetidas.sum())))
        df = df[~repetidas].reset_index(drop=True)

    vacias_f = int(df.iloc[:, 1:].isna().all(axis=1).sum()) if len(df) else 0
    df = df.dropna(how="all", subset=list(df.columns[1:]))
    # Sin filas de datos las columnas se conservan: son la estructura.
    vacias_c = [c for c in df.columns[1:] if df[c].isna().all()] if len(df) else []
    df = df.drop(columns=vacias_c).reset_index(drop=True)
    if vacias_f or vacias_c:
        informe.append(("Filas vacías eliminadas", vacias_f))
        informe.append(("Columnas vacías eliminadas",
                        ", ".join(vacias_c) or 0))

    # --- separaciones opcionales (original siempre intacto)
    if separar_contacto:
        for c in list(df.columns[1:]):
            if any(k in _norm_col(c) for k in ("contacto", "contact")):
                emails = df[c].astype(str).str.extract(
                    r"([\w.+-]+@[\w-]+\.[\w.]+)", expand=False)
                tels = df[c].astype(str).str.extract(
                    r"(\+?\d[\d ()-]{7,}\d)", expand=False)
                if emails.notna().any():
                    df["email_extraido"] = emails
                if tels.notna().any():
                    df["telefono_extraido"] = tels
                informe.append((f"Contacto separado desde {c}",
                                int(emails.notna().sum() + tels.notna().sum())))
    if separar_nombre:
        for c in list(df.columns[1:]):
            nc = _norm_col(c)
            if nc in ("nombre", "name", "nombre_completo", "full_name",
                      "cliente", "customer") and not any(
                    "apellido" in _norm_col(x) for x in df.columns):
                partes = df[c].map(separa_nombre)
                df["nombre_pila"] = [p[0] for p in partes]
                df["apellidos"] = [p[1] for p in partes]
                informe.append((f"Nombre y apellidos separados desde {c}",
                                int(df["apellidos"].notna().sum())))
                break
    if separar_ciudad_cp:
        for c in list(df.columns[1:]):
            if any(k in _norm_col(c) for k in ("ciudad", "city", "localidad")):
                extraido = df[c].astype(str).str.extract(
                    r"^\s*(\d{5})\s+(.+)$|^\s*(.+?)\s+(\d{5})\s*$")
                cp = extraido[0].fillna(extraido[3])
                ciudad = extraido[1].fillna(extraido[2])
                if cp.notna().any():
                    df["codigo_postal_extraido"] = cp
                    df["ciudad_extraida"] = ciudad.map(titulo_seguro)
                    informe.append((f"Ciudad y CP separados desde {c}",
                                    int(cp.notna().sum())))
                break

    # país por fila (para teléfonos nacionales)
    c_pais = next((c for c in df.columns[1:]
                   if _norm_col(c) in ("pais", "country", "country_code")), None)
    if c_pais:
        df[c_pais] = df[c_pais].map(normaliza_pais)

    def marca(fila, columna, valor, motivo):
        revisar.append({"fila_original": int(fila), "columna": columna,
                        "valor": valor, "motivo": motivo})

    # fila_original -> (clase, etiqueta): subtotales y totales se
    # conservan, se señalan y quedan fuera de las sumas del detalle.
    filas_total = {}
    for f, fila in zip(df["_fila_original"], df.itertuples(index=False)):
        for v in fila[1:]:
            clase = _clase_fila_total(v)
            if clase:
                filas_total[int(f)] = (clase, str(v).strip())
                break
    totales_antes, monedas_mixtas = {}, []
    for c in list(df.columns[1:]):
        lc, serie = _norm_col(c), df[c]
        if _es_columna_email(lc):
            resultados = serie.map(normaliza_email)
            df[c] = [r[0] for r in resultados]
            corregidos = sum(1 for r in resultados if r[2] and r[1])
            malos = [(f, v) for f, v, r in
                     zip(df["_fila_original"], serie, resultados)
                     if pd.notna(v) and not r[1]]
            if corregidos:
                informe.append((f"Emails corregidos en {c} (espacios/mayúsculas)",
                                corregidos))
            if malos:
                informe.append((f"Emails con formato dudoso en {c} (conservados)",
                                len(malos)))
                for f, v in malos[:200]:
                    marca(f, c, v, "email con formato dudoso")
        elif _es_columna_telefono(lc):
            valores, invalidos = [], []
            for f, v, p in zip(df["_fila_original"], serie,
                               df[c_pais] if c_pais else [pais] * len(df)):
                valor, valido = _parse_telefono_full(
                    v, p if isinstance(p, str) and p in _PAISES else pais)
                valores.append(valor)
                if pd.notna(v) and not valido:
                    invalidos.append((f, v))
            df[c] = valores
            if invalidos:
                informe.append((f"Teléfonos dudosos en {c} (conservados)",
                                len(invalidos)))
                for f, v in invalidos[:200]:
                    marca(f, c, v, "teléfono no válido para su país")
        elif _es_columna_fecha(lc):
            orden, ambiguas = (fechas, 0)
            if fechas == "auto":
                orden, ambiguas = _vota_orden_fecha(serie)
                informe.append((f"Orden de fechas detectado en {c}",
                                "día/mes" if orden == "dmy" else "mes/día"))
            else:
                _, ambiguas = _vota_orden_fecha(serie)
            nuevas = serie.map(lambda v: parse_fecha(v, orden))
            invalidas = [(f, v) for f, v, n in
                         zip(df["_fila_original"], serie, nuevas)
                         if pd.notna(v) and n is None]
            df[c] = nuevas.where(nuevas.notna(), serie)
            if ambiguas:
                informe.append((f"Fechas ambiguas en {c} interpretadas como "
                                + ("día/mes" if orden == "dmy" else "mes/día"),
                                ambiguas))
            if invalidas:
                informe.append((f"Fechas no reconocidas en {c} (conservadas)",
                                len(invalidas)))
                for f, v in invalidas[:200]:
                    marca(f, c, v, "fecha no reconocida")
        elif "iban" in lc:
            df[c] = serie.map(lambda v: re.sub(r"\s+", "", str(v)).upper()
                              if isinstance(v, str) else v)
            malos = [(f, v) for f, v in zip(df["_fila_original"], df[c])
                     if pd.notna(v) and not _iban_valido(v)]
            if malos:
                informe.append((f"IBAN que no pasan el dígito de control en {c}",
                                len(malos)))
                for f, v in malos[:200]:
                    marca(f, c, v, "IBAN inválido (dígito de control)")
        elif any(k in lc for k in ("postal", "zip")) or lc == "cp":
            def _cp(v):
                s = re.sub(r"\.0$", "", str(v).strip()) if pd.notna(v) else v
                return s.zfill(5) if isinstance(s, str) and re.fullmatch(
                    r"\d{4}", s) and str(pais).upper() == "ES" else s
            df[c] = serie.map(_cp)
        elif any(k in lc for k in ("sku", "referencia", "codigo_producto")):
            df[c] = serie.map(lambda v: str(v).strip().upper()
                              if isinstance(v, str) else v)
        elif _es_columna_id_fiscal(lc):
            df[c] = serie.map(lambda v: re.sub(r"[\s-]", "", str(v)).upper()
                              if isinstance(v, str) else v)
        elif _es_columna_importe(lc):
            monedas = serie.map(detecta_moneda)
            presentes = sorted(set(monedas.dropna()))
            if len(presentes) > 1:
                monedas_mixtas.append(c)
                df[c + "_moneda"] = monedas.where(monedas.notna(), pd.NA)
                informe.append((f"Monedas mezcladas en {c} (columna "
                                f"{c}_moneda creada, sin convertir)",
                                ", ".join(presentes)))
            elif presentes:
                informe.append((f"Moneda detectada en {c}", presentes[0]))
            es_pct = any(k in lc for k in ("descuento", "discount",
                                           "porcentaje", "percent")) or \
                re.search(r"(^|_)rate(_|$)", lc) or (
                serie.dropna().astype(str).str.endswith("%").mean() > 0.5
                if serie.notna().any() else False)
            loc = _vota_locale(serie) if numeros == "auto" else numeros
            df[c] = serie.map(lambda v: parse_importe(v, loc))
            contexto_claro = serie.dropna().astype(str).str.contains(
                r"\d[.,]\d{1,2}(?:[^\d]|$)|\d[.,]\d{3}[.,]\d").any()
            if numeros == "auto" and not contexto_claro:
                # 1.234 sin contexto: ¿miles EU o decimal US? Se interpreta
                # como miles y se señala, nunca en silencio.
                ambiguos = [(f, v) for f, v in
                            zip(df["_fila_original"], serie)
                            if isinstance(v, str) and re.fullmatch(
                                r"[+-]?\d{1,3}[.,]\d{3}", v.strip())]
                if ambiguos:
                    informe.append((f"Importes ambiguos en {c} (1.234: "
                                    "interpretados como miles, revisar)",
                                    len(ambiguos)))
                    for f, v in ambiguos[:200]:
                        marca(f, c, v, "importe ambiguo miles/decimales")
            if es_pct:
                informe.append((f"Porcentajes en {c} como puntos "
                                "(12,5% → 12.5)", int(serie.notna().sum())))
            if not es_pct:
                detalle = df[~df["_fila_original"].isin(filas_total)]
                totales_antes[c] = pd.to_numeric(
                    detalle[c], errors="coerce").sum()
            no_num = [(f, v) for f, v, n in
                      zip(df["_fila_original"], serie, df[c])
                      if pd.notna(v) and pd.isna(pd.to_numeric(
                          pd.Series([n]), errors="coerce").iloc[0])]
            if no_num:
                informe.append((f"Importes no numéricos en {c} (conservados)",
                                len(no_num)))
                for f, v in no_num[:200]:
                    marca(f, c, v, "importe no numérico")
        elif any(k in lc for k in ("nombre", "name", "ciudad", "city",
                                   "proveedor", "supplier", "cliente",
                                   "customer", "apellido", "empresa",
                                   "company", "categoria", "category",
                                   "marca", "brand")):
            df[c] = serie.map(titulo_seguro)
        elif any(k in lc for k in ("direccion", "address", "calle", "street")):
            df[c] = serie.map(lambda v: titulo_seguro(
                re.sub(r"\s*,\s*", ", ", v)) if isinstance(v, str) else v)
        elif re.search(r"(^|_)(cantidad|quantity|stock|unidades|units)($|_)",
                       lc):  # no StockCode: es un código, no una cantidad
            loc = _vota_locale(serie) if numeros == "auto" else numeros
            df[c] = serie.map(lambda v: parse_importe(v, loc))
            numerica = pd.to_numeric(df[c], errors="coerce")
            if numerica.notna().sum() == serie.notna().sum() and \
                    numerica.dropna().mod(1).eq(0).all():
                df[c] = numerica.astype("Int64")
            no_num = [(f, v) for f, v, n in
                      zip(df["_fila_original"], serie, numerica)
                      if pd.notna(v) and pd.isna(n)]
            if no_num:
                informe.append((f"Cantidades no numéricas en {c} (conservadas)",
                                len(no_num)))
                for f, v in no_num[:200]:
                    marca(f, c, v, "cantidad no numérica")
        elif lc in ("activo", "active", "suscrito", "subscribed", "es_cliente"):
            mapa = {"si": "Sí", "sí": "Sí", "yes": "Sí", "true": "Sí",
                    "1": "Sí", "no": "No", "false": "No", "0": "No"}
            df[c] = serie.map(lambda v: mapa.get(str(v).strip().lower(), v)
                              if pd.notna(v) else v)
        elif not any(k in lc for k in ("id", "codigo", "code", "ticket",
                                       "referencia", "sku", "iban", "url",
                                       "web", "descripcion", "description",
                                       "concepto", "notas", "notes")):
            muestra = serie.dropna().astype(str)
            if len(muestra) and muestra.str.match(r"0\d").any() and \
                    pd.to_numeric(muestra.map(lambda v: parse_importe(v)),
                                  errors="coerce").notna().mean() >= 0.9:
                informe.append((f"Columna {c} conservada como texto "
                                "(ceros a la izquierda, posible código)",
                                int(muestra.str.match(r"0\d").sum())))
            if len(muestra) and not muestra.str.match(r"0\d").any():
                loc = _vota_locale(serie) if numeros == "auto" else numeros
                conv = muestra.map(lambda v: parse_importe(v, loc))
                if pd.to_numeric(conv, errors="coerce").notna().mean() >= 0.9:
                    df[c] = serie.map(lambda v: parse_importe(v, loc))
                    if any(k in lc for k in ("stock", "cantidad", "quantity",
                                             "unidades", "units")):
                        numerica = pd.to_numeric(df[c], errors="coerce")
                        if numerica.dropna().mod(1).eq(0).all():
                            df[c] = numerica.astype("Int64")

    # filas de subtotal/total: se conservan y se señalan
    # (no deben sumarse dos veces con el detalle)
    for f in sorted(filas_total):
        clase, etiqueta = filas_total[f]
        marca(f, "(fila)", etiqueta,
              f"fila de {clase}: conservada, excluida de los totales "
              "del informe")

    datos = [c for c in df.columns if c not in
             ("_fila_original", "archivo_origen", "pagina_pdf")]
    exactos = int(df.duplicated(subset=datos).sum())
    if dedupe and exactos:
        df = df.drop_duplicates(subset=datos).reset_index(drop=True)
    informe.append(("Duplicados exactos " +
                    ("eliminados" if dedupe else "detectados"), exactos))
    for c in datos:
        if _es_columna_email(_norm_col(c)):
            # Mismo email pero filas distintas: puede ser compra repetida
            # o familiar compartiendo correo. Nunca borrar: señalar.
            con_email = df[df[c].notna()]
            dup = con_email[con_email.duplicated(subset=[c], keep=False)]
            if len(dup):
                informe.append((f"Emails repetidos en {c} "
                                "(conservados, revisar)", int(len(dup))))
                for f, v in zip(dup["_fila_original"], dup[c]):
                    marca(f, c, v, "email repetido en otra fila")
            # mismo SKU repetido: puede ser variante, solo informar
    for c in datos:
        if "sku" in _norm_col(c):
            repetidos = int(df[df[c].notna()].duplicated(subset=[c]).sum())
            if repetidos:
                informe.append((f"SKU repetidos en {c} (conservados, "
                                "posibles variantes)", repetidos))
    for c, total in totales_antes.items():
        if c in df.columns:
            detalle = df[~df["_fila_original"].isin(filas_total)]
            despues = pd.to_numeric(detalle[c], errors="coerce").sum()
            informe.append((f"Total {c} antes de deduplicar",
                            round(float(total), 2)))
            informe.append((f"Total {c} después", round(float(despues), 2)))
            # Contraste de cada fila agregada contra su detalle:
            # subtotal contra el detalle previo (desde el anterior
            # subtotal/total); un único total contra todo el detalle
            # (Subtotal + IVA + Total general cuadra así); varios
            # totales, cada uno contra su sección.
            posiciones = {int(f): i for i, f in
                          enumerate(df["_fila_original"])}
            valores = pd.to_numeric(df[c], errors="coerce").tolist()
            presentes = sorted(
                (posiciones[f], f, clase)
                for f, (clase, _) in filas_total.items() if f in posiciones)
            con_valor = [(pos, f, clase) for pos, f, clase in presentes
                         if pd.notna(valores[pos])]
            n_totales = sum(1 for _, _, clase in con_valor
                            if clase == "total")
            for pos, f, clase in con_valor:
                declarado = float(valores[pos])
                if clase == "total" and n_totales == 1:
                    esperado, ambito = float(despues), "el detalle"
                else:
                    previas = [p for p, _, otra in presentes
                               if p < pos and (clase == "subtotal"
                                               or otra == "total")]
                    desde = max(previas) + 1 if previas else 0
                    esperado = sum(
                        float(valores[i]) for i in range(desde, pos)
                        if pd.notna(valores[i]) and int(
                            df["_fila_original"].iloc[i]) not in filas_total)
                    ambito = ("el detalle previo" if clase == "subtotal"
                              else "el detalle")
                nombre = "Subtotal" if clase == "subtotal" else "Total"
                if abs(declarado - esperado) < 0.01:
                    informe.append((f"{nombre} declarado en {c} coincide "
                                    f"con {ambito}", round(declarado, 2)))
                else:
                    informe.append((f"{nombre} declarado en {c} NO coincide "
                                    f"con {ambito}",
                                    f"declarado {round(declarado, 2)} "
                                    f"vs detalle {round(esperado, 2)}"))
                    marca(f, c, declarado,
                          f"{clase} declarado distinto de la suma del "
                          "detalle" + (" previo" if clase == "subtotal"
                                       else ""))

    df_salida = df.drop(columns=["_fila_original"]).reset_index(drop=True)
    # fuzzy sobre índices de salida, con fila original para localizar
    fuzzy_df = pd.DataFrame(columns=["fila_a", "fila_b", "similitud",
                                     "motivo", "valor_a", "valor_b"])
    if fuzzy:
        fuzzy_df = posibles_duplicados(df_salida, fuzzy_umbral)
        if len(fuzzy_df):
            originales = df["_fila_original"].tolist()
            fuzzy_df["fila_a"] = fuzzy_df["fila_a"].map(
                lambda i: originales[i - 1])
            fuzzy_df["fila_b"] = fuzzy_df["fila_b"].map(
                lambda i: originales[i - 1])
        informe.append(("Posibles duplicados fuzzy (NO eliminados, "
                        "ver POSIBLES_DUPLICADOS)", len(fuzzy_df)))
    informe.append(("Filas salida", len(df_salida)))
    revisar_df = pd.DataFrame(revisar, columns=["fila_original", "columna",
                                                "valor", "motivo"])
    resumen = _resumen(informe, len(df_salida), len(revisar_df), len(fuzzy_df))
    return df_salida, informe, {"posibles_duplicados": fuzzy_df,
                                "filas_revisar": revisar_df,
                                "resumen": resumen}

def _resumen(informe, filas_salida, n_revisar, n_fuzzy):
    d = dict(informe)
    lineas = [f"Datos limpios: {filas_salida} filas listas para usar."]
    for clave, texto in [
            ("Duplicados exactos eliminados", "duplicados exactos eliminados"),
            ("Nulos disfrazados convertidos a vacío (N/A, null, -, sin datos…)",
             "valores tipo N/A/null convertidos a vacío"),
            ("Filas vacías eliminadas", "filas vacías eliminadas")]:
        if d.get(clave):
            lineas.append(f"• {d[clave]} {texto}.")
    for k, v in informe:
        if k.startswith("Total ") and k.endswith("después"):
            lineas.append(f"• {k}: {v} (reconciliado con el original).")
    if n_fuzzy:
        lineas.append(f"• {n_fuzzy} posibles duplicados parecidos (typos) "
                      "en POSIBLES_DUPLICADOS: no se ha borrado ninguno, "
                      "decide tú cuáles fusionar.")
    if n_revisar:
        lineas.append(f"• {n_revisar} celdas dudosas conservadas tal cual "
                      "en FILAS_REVISAR (emails/teléfonos/fechas/importes).")
    if not n_fuzzy and not n_revisar:
        lineas.append("• Sin celdas dudosas ni duplicados parecidos.")
    return lineas

# ---------------------------------------------------------------- salida
def _nombre_hoja(nombre, usados):
    limpio = re.sub(r"[\[\]:*?/\\]", "_", str(nombre)).strip()[:31] or "hoja"
    base, n = limpio, 2
    while limpio in usados:
        sufijo = f"_{n}"
        limpio = base[:31 - len(sufijo)] + sufijo
        n += 1
    usados.add(limpio)
    return limpio

def _escribir(w, df, hoja):
    df.to_excel(w, sheet_name=hoja, index=False)
    ws = w.sheets[hoja]
    ws.freeze_panes = "A2"
    if len(df.columns):
        ws.auto_filter.ref = ws.dimensions
    from openpyxl.styles import Font, PatternFill
    for celda in ws[1]:
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill("solid", fgColor="2F5597")
    for j, c in enumerate(df.columns, 1):
        lc = _norm_col(c)
        ancho = min(42, max(11, len(str(c)) + 2))
        if len(df):
            ancho = min(42, max(ancho, int(df[c].astype(str).str.len()
                                           .quantile(0.9)) + 2))
        ws.column_dimensions[ws.cell(row=1, column=j).column_letter].width = ancho
        if _es_columna_email(lc) or _es_columna_telefono(lc) or \
                any(k in lc for k in ("postal", "nif", "cif", "dni",
                                      "iban", "sku", "codigo")):
            for fila in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                fila[0].number_format = "@"

def _texto_no_formula(ws):
    """Texto del cliente que empieza por «=» no debe volverse fórmula.

    openpyxl interpreta «=2+2»/«=HYPERLINK(...)» como fórmula ejecutable
    al escribirla; la entrega no contiene ninguna fórmula intencionada,
    así que toda celda fórmula es texto del cliente y se reescribe como
    texto exacto (quotePrefix = el apóstrofo de Excel, sin alterar el
    valor). Devuelve cuántas celdas se han protegido."""
    n = 0
    for fila in ws.iter_rows():
        for celda in fila:
            if celda.data_type == "f":
                celda.data_type = "s"
                celda.quotePrefix = True
                n += 1
    return n

def escribir_libro(salida, conjuntos):
    """conjuntos: lista de dicts nombre/df/informe/extras/origen."""
    usados = set()
    with pd.ExcelWriter(salida, engine="openpyxl") as w:
        resumen, informe_total = [], []
        for conj in conjuntos:
            resumen.append((conj["nombre"], ""))
            resumen += [("", linea) for linea in conj["extras"]["resumen"]]
            informe_total.append((f"[{conj['nombre']}] Origen", conj["origen"]))
            informe_total += [(f"[{conj['nombre']}] {k}", v)
                              for k, v in conj["informe"]]
        pd.DataFrame(resumen, columns=["hoja", "resumen"]).to_excel(
            w, sheet_name=_nombre_hoja("RESUMEN", usados), index=False)
        for conj in conjuntos:
            _escribir(w, conj["df"], _nombre_hoja(conj["nombre"], usados))
        nombre_informe = _nombre_hoja("INFORME_CAMBIOS", usados)
        pd.DataFrame(informe_total, columns=["comprobacion", "valor"]).to_excel(
            w, sheet_name=nombre_informe, index=False)
        fuzzy = pd.concat([c["extras"]["posibles_duplicados"].assign(
            hoja=c["nombre"]) for c in conjuntos
            if len(c["extras"]["posibles_duplicados"])], ignore_index=True) \
            if any(len(c["extras"]["posibles_duplicados"])
                   for c in conjuntos) else pd.DataFrame()
        if len(fuzzy):
            _escribir(w, fuzzy, _nombre_hoja("POSIBLES_DUPLICADOS", usados))
        for conj in conjuntos:
            pivot = conj["extras"].get("pivot")
            if pivot is not None and len(pivot):
                _escribir(w, pivot, _nombre_hoja("RESUMEN_PIVOT", usados))
        revisar = pd.concat([c["extras"]["filas_revisar"].assign(
            hoja=c["nombre"]) for c in conjuntos
            if len(c["extras"]["filas_revisar"])], ignore_index=True) \
            if any(len(c["extras"]["filas_revisar"])
                   for c in conjuntos) else pd.DataFrame()
        if len(revisar):
            _escribir(w, revisar, _nombre_hoja("FILAS_REVISAR", usados))
        # barrido final de todas las hojas (datos, cabeceras, revisar,
        # resumen e informe): ningún texto del cliente sale como fórmula
        protegidas = sum(_texto_no_formula(ws)
                         for ws in w.sheets.values())
        if protegidas:
            w.sheets[nombre_informe].append(
                ["Celdas de texto que empiezan por «=» escritas como "
                 "texto, no como fórmula de Excel", protegidas])

def _conjuntos_de_archivo(path, a):
    ext = Path(path).suffix.lower()
    opciones = dict(numeros=a.numeros, fechas=a.fechas,
                    dedupe=not a.sin_dedupe, pais=a.pais,
                    fuzzy=a.fuzzy, fuzzy_umbral=a.fuzzy_umbral,
                    separar_nombre=a.separar_nombre,
                    separar_ciudad_cp=a.separar_ciudad_cp,
                    separar_contacto=a.separar_contacto)
    if ext == ".pdf":
        tablas, avisos = leer_pdf(path, combinar=not a.pdf_sin_combinar,
                                  con_origen=a.pdf_origen)
        conjuntos = []
        for nombre, df in tablas:
            limpio, informe, extras = limpiar(df, **opciones)
            conjuntos.append({"nombre": nombre, "df": limpio,
                              "informe": informe + [("Aviso", x)
                                                     for x in avisos],
                              "extras": extras,
                              "origen": f"pdf {Path(path).name}"})
        return conjuntos
    if ext in (".csv", ".tsv", ".txt"):
        df, origen = leer_csv(path)
        hojas = [("DATOS_LIMPIOS", df, origen)]
    elif ext in (".xlsx", ".xlsm", ".ods"):
        hojas = leer_excel(path, a.hoja)
        avisos = _info_excel(path) if ext != ".ods" else []
        hojas = [(n, d, o + ("; " + "; ".join(avisos) if avisos else ""))
                 for n, d, o in hojas]
        if len(hojas) == 1:
            hojas = [("DATOS_LIMPIOS", hojas[0][1], hojas[0][2])]
    elif ext == ".xml":
        df = pd.read_xml(path).astype(object)
        hojas = [("DATOS_LIMPIOS", df, "xml plano")]
    elif ext in (".json", ".jsonl", ".ndjson"):
        df, origen = leer_json(path)
        hojas = [("DATOS_LIMPIOS", df, origen)]
    elif ext == ".xls":
        sys.exit("El formato .xls antiguo no está en el núcleo v1: ábrelo "
                 "en Excel/LibreOffice y guárdalo como .xlsx.")
    else:
        sys.exit(f"Formato no soportado: {ext or '(sin extensión)'} "
                 "(núcleo v1: csv, xlsx, pdf)")
    conjuntos = []
    for nombre, df, origen in hojas:
        if len(df.columns) == 0:
            continue  # hoja realmente vacía; solo-cabecera sí se entrega
        limpio, informe, extras = limpiar(df, **opciones)
        conjuntos.append({"nombre": nombre, "df": limpio, "informe": informe,
                          "extras": extras, "origen": origen})
    if not conjuntos:
        sys.exit("No se encontraron datos que limpiar (¿hojas vacías/ocultas?)")
    return conjuntos

def main():
    ap = argparse.ArgumentParser(
        description=f"Limpieza Excel/CSV/PDF/JSON v{VERSION}")
    ap.add_argument("archivos", nargs="+",
                    help="entrada(s) y, al final, la salida")
    ap.add_argument("--hoja", default=None,
                    help="hoja concreta (sin esto: todas las visibles)")
    ap.add_argument("--numeros", choices=["eu", "us", "auto"], default="auto")
    ap.add_argument("--fechas", choices=["dmy", "mdy", "auto"], default="auto",
                    help="auto detecta por la columna; dmy/mdy fuerzan")
    ap.add_argument("--pais", default="ES",
                    help="país por defecto para teléfonos nacionales")
    ap.add_argument("--sin-dedupe", action="store_true")
    ap.add_argument("--fuzzy", action="store_true",
                    help="[experimental] señalar posibles duplicados con typos (no borra)")
    ap.add_argument("--sin-fuzzy", action="store_true",
                    help="compatibilidad: el fuzzy ya viene apagado por defecto")
    ap.add_argument("--fuzzy-umbral", type=float, default=0.88)
    ap.add_argument("--separar-nombre", action="store_true", help="[experimental] separación opcional, original intacto")
    ap.add_argument("--separar-ciudad-cp", action="store_true", help="[experimental] separación opcional, original intacto")
    ap.add_argument("--separar-contacto", action="store_true", help="[experimental] separación opcional, original intacto")
    ap.add_argument("--fusionar", action="store_true",
                    help="[experimental] unir varios archivos (columnas compatibles)")
    ap.add_argument("--dividir-por", default=None,
                    help="[experimental] una hoja por cada valor de esta columna")
    ap.add_argument("--pdf-sin-combinar", action="store_true")
    ap.add_argument("--resumen-por", default=None,
                    help="[experimental] columna para tabla resumen (conteo y suma)")
    ap.add_argument("--resumen-valor", default=None,
                    help="[experimental] columna numérica a sumar en --resumen-por")
    ap.add_argument("--pdf-origen", action="store_true",
                    help="añadir columna pagina_pdf")
    a = ap.parse_args()
    if len(a.archivos) < 2:
        ap.error("hacen falta entrada y salida")
    entradas, salida = a.archivos[:-1], a.archivos[-1]
    if len(entradas) > 1 and not a.fusionar:
        ap.error("varios archivos de entrada requieren --fusionar")
    for entrada in entradas:
        if not Path(entrada).is_file():
            sys.exit(f"No existe el archivo de entrada: {entrada}")
        if Path(entrada).resolve() == Path(salida).resolve():
            sys.exit("La salida no puede ser el mismo archivo que la "
                     "entrada: el original del cliente no se toca.")
    if not Path(salida).parent.exists():
        sys.exit(f"No existe la carpeta de salida: {Path(salida).parent}")

    if a.fusionar:
        partes, origenes = [], []
        for path in entradas:
            for conj in _conjuntos_de_archivo(path, a):
                parte = conj["df"].copy()
                parte.insert(0, "archivo_origen", Path(path).name)
                partes.append(parte)
                origenes.append(conj["origen"])
        unido = pd.concat(partes, ignore_index=True, sort=False)
        limpio, informe, extras = limpiar(
            unido, numeros=a.numeros, fechas=a.fechas,
            dedupe=not a.sin_dedupe, pais=a.pais, fuzzy=a.fuzzy,
            fuzzy_umbral=a.fuzzy_umbral)
        informe.insert(0, ("Archivos fusionados", len(entradas)))
        conjuntos = [{"nombre": "DATOS_LIMPIOS", "df": limpio,
                      "informe": informe, "extras": extras,
                      "origen": "; ".join(origenes)}]
    else:
        conjuntos = _conjuntos_de_archivo(entradas[0], a)

    if a.dividir_por:
        if len(conjuntos) != 1:
            sys.exit("--dividir-por necesita un solo conjunto de datos")
        conj = conjuntos[0]
        columna = next((c for c in conj["df"].columns
                        if _norm_col(c) == _norm_col(a.dividir_por)), None)
        if columna is None:
            sys.exit(f"No existe la columna {a.dividir_por!r}")
        valores = conj["df"][columna].dropna().unique()
        if len(valores) > 50:
            sys.exit(f"{len(valores)} valores distintos en {columna}: "
                     "demasiadas hojas, acotar antes")
        nuevos = []
        for valor in valores:
            sub = conj["df"][conj["df"][columna] == valor].reset_index(drop=True)
            nuevos.append({"nombre": str(valor), "df": sub,
                           "informe": [(f"Filas {valor}", len(sub))],
                           "extras": {"resumen": [f"{len(sub)} filas de "
                                                   f"{columna} = {valor}."],
                                      "posibles_duplicados": pd.DataFrame(),
                                      "filas_revisar": pd.DataFrame()},
                           "origen": conj["origen"]})
        sin_valor = conj["df"][conj["df"][columna].isna()]
        if len(sin_valor):
            nuevos.append({"nombre": "SIN_VALOR",
                           "df": sin_valor.reset_index(drop=True),
                           "informe": [("Filas sin valor", len(sin_valor))],
                           "extras": {"resumen": [f"{len(sin_valor)} filas "
                                                   f"sin {columna}."],
                                      "posibles_duplicados": pd.DataFrame(),
                                      "filas_revisar": pd.DataFrame()},
                           "origen": conj["origen"]})
        conjuntos = nuevos

    if a.resumen_por:
        if len(conjuntos) != 1:
            sys.exit("--resumen-por necesita un solo conjunto de datos")
        df = conjuntos[0]["df"]
        grupo = next((c for c in df.columns
                      if _norm_col(c) == _norm_col(a.resumen_por)), None)
        if grupo is None:
            sys.exit(f"No existe la columna {a.resumen_por!r}")
        pivot = df.groupby(grupo, dropna=False).size().rename("filas").reset_index()
        if a.resumen_valor:
            valor = next((c for c in df.columns
                          if _norm_col(c) == _norm_col(a.resumen_valor)), None)
            if valor is None:
                sys.exit(f"No existe la columna {a.resumen_valor!r}")
            sumas = df.groupby(grupo, dropna=False)[valor].apply(
                lambda x: pd.to_numeric(x, errors="coerce").sum())
            pivot[f"suma_{valor}"] = pivot[grupo].map(sumas)
        conjuntos[0]["extras"]["pivot"] = pivot.sort_values(
            "filas", ascending=False).reset_index(drop=True)
        conjuntos[0]["informe"].append(
            (f"Resumen pivot por {grupo}", len(pivot)))

    ext_salida = Path(salida).suffix.lower()
    if ext_salida == ".csv":
        if len(conjuntos) != 1:
            sys.exit("Salida CSV con varias hojas: usa .xlsx o --hoja")
        conjuntos[0]["df"].to_csv(salida, index=False)
        pd.DataFrame(conjuntos[0]["informe"],
                     columns=["comprobacion", "valor"]).to_csv(
            salida.replace(".csv", "_informe.csv"), index=False)
    elif ext_salida == ".json":
        if len(conjuntos) != 1:
            sys.exit("Salida JSON con varias hojas: usa .xlsx o --hoja")
        conjuntos[0]["df"].to_json(salida, orient="records",
                                   force_ascii=False, indent=1)
        pd.DataFrame(conjuntos[0]["informe"],
                     columns=["comprobacion", "valor"]).to_csv(
            salida.replace(".json", "_informe.csv"), index=False)
    elif ext_salida in (".xlsx", ".xlsm"):
        escribir_libro(salida, conjuntos)
    else:
        sys.exit(f"Salida no soportada: {ext_salida} (xlsx, csv, json)")
    for conj in conjuntos:
        print(conj["nombre"], "->", salida)
        for linea in conj["extras"]["resumen"]:
            print(" ", linea)

if __name__ == "__main__":
    main()
