#!/usr/bin/env python3
"""Limpieza reutilizable de Excel/CSV para pedidos del gig de Fiverr.

Uso:
    python limpieza_datos.py entrada.csv salida.xlsx
    python limpieza_datos.py entrada.xlsx salida.xlsx --hoja Hoja1

Hace: recorta espacios, unifica mayúsculas en nombres/ciudades, normaliza
emails y teléfonos (prefijo +34 si es español de 9 dígitos), convierte
importes europeos ("1.234,56 €") a número, fechas mixtas a ISO,
elimina duplicados exactos y de email, y genera un informe de cambios
en la hoja INFORME_CAMBIOS. Todo local: ningún dato sale del equipo.
"""
import argparse, re, sys
import pandas as pd

def limpiar_texto(v):
    if pd.isna(v): return v
    return re.sub(r"\s+", " ", str(v)).strip()

def parse_importe(v):
    if pd.isna(v) or isinstance(v, (int, float)): return v
    s = str(v).replace("€", "").replace("$", "").strip()
    if "," in s:  # formato europeo 1.234,56
        s = s.replace(".", "").replace(",", ".")
    try: return float(s)
    except ValueError: return v

def parse_telefono(v):
    if pd.isna(v): return v
    d = re.sub(r"[^\d+]", "", str(v))
    if d.startswith("+"): return d
    if len(d) == 9 and d[0] in "6789": return "+34" + d
    return d

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("entrada"); ap.add_argument("salida")
    ap.add_argument("--hoja", default=0)
    a = ap.parse_args()
    df = (pd.read_csv(a.entrada, dtype=str, keep_default_na=False)
          if a.entrada.lower().endswith(".csv")
          else pd.read_excel(a.entrada, sheet_name=a.hoja, dtype=str))
    df = df.replace("", pd.NA)
    informe = [("Filas entrada", len(df))]
    df.columns = [limpiar_texto(c).lower().replace(" ", "_") for c in df.columns]
    for c in df.columns:
        df[c] = df[c].map(limpiar_texto)
        lc = c.lower()
        if "email" in lc or "correo" in lc:
            df[c] = df[c].str.lower()
        elif "telefono" in lc or "phone" in lc or "movil" in lc:
            df[c] = df[c].map(parse_telefono)
        elif any(k in lc for k in ("importe", "precio", "total", "amount", "price")):
            df[c] = df[c].map(parse_importe)
        elif "fecha" in lc or "date" in lc:
            df[c] = pd.to_datetime(df[c], dayfirst=True, errors="coerce", format="mixed").dt.strftime("%Y-%m-%d")
        elif any(k in lc for k in ("nombre", "name", "ciudad", "city", "proveedor")):
            df[c] = df[c].str.title()
    antes = len(df)
    df = df.drop_duplicates()
    informe.append(("Duplicados exactos eliminados", antes - len(df)))
    for c in df.columns:
        if "email" in c:
            antes = len(df)
            df = df.drop_duplicates(subset=[c], keep="first")
            informe.append((f"Duplicados por {c} eliminados", antes - len(df)))
    informe.append(("Filas salida", len(df)))
    with pd.ExcelWriter(a.salida, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="DATOS_LIMPIOS", index=False)
        pd.DataFrame(informe, columns=["comprobacion", "valor"]).to_excel(
            w, sheet_name="INFORME_CAMBIOS", index=False)
    print(informe)

if __name__ == "__main__":
    main()
