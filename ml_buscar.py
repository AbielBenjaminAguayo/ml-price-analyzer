"""
Busca productos en Mercado Libre México con la API oficial y guarda el análisis en Excel.

Pasos:
  1) Llena config.json con el client_id, client_secret y redirect_uri de tu app
     (developers.mercadolibre.com.mx > Mis aplicaciones).
  2) python ml_buscar.py login
       Te da una liga. Ábrela, autoriza la app y copia el "code" que sale en la barra
       de direcciones (lo que va después de code=). El token se guarda en token.json.
  3) python ml_buscar.py buscar "termo acero" "organizador de cables" --max 200
       o con un archivo de palabras (una por renglón):
     python ml_buscar.py buscar --archivo palabras.txt --max 200

Genera ml_busqueda_AAAAMMDD_HHMM.xlsx con dos hojas:
  Resumen  -> una fila por palabra buscada (competencia, precios, % en Full, etc.)
  Detalle  -> cada publicación encontrada

Requisitos: pip install requests pandas openpyxl
"""

import argparse
import json
import statistics
import sys
import time
from collections import Counter
from datetime import datetime
from pathlib import Path

import requests

CARPETA = Path(__file__).resolve().parent
CONFIG = CARPETA / "config.json"
TOKEN = CARPETA / "token.json"

API = "https://api.mercadolibre.com"
AUTH = "https://auth.mercadolibre.com.mx/authorization"
SITIO = "MLM"
POR_PAGINA = 50
TOPE_OFFSET = 1000  # la búsqueda no deja pasar de 1000 resultados por palabra


# ---------------------------------------------------------------- token

def leer_config():
    if not CONFIG.exists():
        sys.exit("No encontré config.json. Copia config_ejemplo.json como config.json y llénalo.")
    cfg = json.loads(CONFIG.read_text(encoding="utf-8"))
    for campo in ("client_id", "client_secret", "redirect_uri"):
        if not str(cfg.get(campo, "")).strip():
            sys.exit(f"Falta '{campo}' en config.json.")
    return cfg


def guardar_token(datos):
    datos["expira"] = time.time() + int(datos.get("expires_in", 21600)) - 300
    TOKEN.write_text(json.dumps(datos, indent=2), encoding="utf-8")


def pedir_token(cfg, **extra):
    r = requests.post(
        f"{API}/oauth/token",
        headers={"accept": "application/json", "content-type": "application/x-www-form-urlencoded"},
        data={"client_id": cfg["client_id"], "client_secret": cfg["client_secret"], **extra},
        timeout=30,
    )
    if r.status_code != 200:
        sys.exit(f"Mercado Libre no dio el token ({r.status_code}): {r.text}")
    guardar_token(r.json())
    return r.json()["access_token"]


def login():
    cfg = leer_config()
    liga = f"{AUTH}?response_type=code&client_id={cfg['client_id']}&redirect_uri={cfg['redirect_uri']}"
    print("\n1) Abre esta liga, inicia sesión y autoriza la app:\n")
    print("   " + liga + "\n")
    print("2) Te va a mandar a tu redirect_uri. Copia lo que sale después de 'code=' en la barra de direcciones.\n")
    code = input("Pega aquí el code: ").strip()
    if "code=" in code:  # por si pega la URL completa
        code = code.split("code=", 1)[1].split("&", 1)[0]
    pedir_token(cfg, grant_type="authorization_code", code=code, redirect_uri=cfg["redirect_uri"])
    print("\nListo, token guardado en token.json. Ya puedes usar: python ml_buscar.py buscar \"producto\"")


def token_vigente():
    if not TOKEN.exists():
        sys.exit("Primero corre: python ml_buscar.py login")
    datos = json.loads(TOKEN.read_text(encoding="utf-8"))
    if time.time() < datos.get("expira", 0):
        return datos["access_token"]
    if not datos.get("refresh_token"):
        sys.exit("El token ya venció y no hay refresh_token. Corre otra vez: python ml_buscar.py login")
    print("Renovando token...")
    return pedir_token(leer_config(), grant_type="refresh_token", refresh_token=datos["refresh_token"])


# ---------------------------------------------------------------- API

def api_get(ruta, params, token):
    """GET a la API con reintentos básicos. Regresa el JSON."""
    for intento in range(4):
        r = requests.get(f"{API}{ruta}", params=params,
                         headers={"Authorization": f"Bearer {token}"}, timeout=30)
        if r.status_code == 200:
            return r.json()
        if r.status_code == 401 and intento == 0:
            token = token_vigente()
            continue
        if r.status_code == 429:
            time.sleep(5 * (intento + 1))
            continue
        if r.status_code == 403:
            sys.exit("Mercado Libre respondió 403 (sin permiso para este recurso). Revisa que tu app esté "
                     "activa y que la cuenta tenga sus datos validados.\n" + r.text)
        sys.exit(f"Error {r.status_code} en {ruta}: {r.text}")
    sys.exit("Demasiados reintentos; espera unos minutos y vuelve a correrlo.")


def buscar_palabra(palabra, maximo, token):
    filas, total = [], None
    offset = 0
    while offset < min(maximo, TOPE_OFFSET):
        limite = min(POR_PAGINA, maximo - offset)
        data = api_get(f"/sites/{SITIO}/search", {"q": palabra, "offset": offset, "limit": limite}, token)
        if total is None:
            total = data.get("paging", {}).get("total", 0)
        resultados = data.get("results", [])
        if not resultados:
            break
        for pos, it in enumerate(resultados, start=offset + 1):
            envio = it.get("shipping") or {}
            vendedor = it.get("seller") or {}
            filas.append({
                "Palabra": palabra,
                "Posición": pos,
                "ID": it.get("id"),
                "Título": it.get("title"),
                "Precio": it.get("price"),
                "Precio antes": it.get("original_price"),
                "Moneda": it.get("currency_id"),
                "Vendidos (referencia)": it.get("sold_quantity"),
                "Disponibles (referencia)": it.get("available_quantity"),
                "Condición": it.get("condition"),
                "Tipo de publicación": it.get("listing_type_id"),
                "En Full": "SÍ" if envio.get("logistic_type") == "fulfillment" else "NO",
                "Envío gratis": "SÍ" if envio.get("free_shipping") else "NO",
                "Tienda oficial": "SÍ" if it.get("official_store_id") else "NO",
                "En catálogo": "SÍ" if it.get("catalog_product_id") else "NO",
                "ID vendedor": vendedor.get("id"),
                "Vendedor": vendedor.get("nickname"),
                "Categoría": it.get("category_id"),
                "Liga": it.get("permalink"),
            })
        offset += len(resultados)
        time.sleep(0.3)
    return filas, (total or 0)


# ---------------------------------------------------------------- análisis

def pct(n, d):
    return round(n / d, 4) if d else None


def resumir(palabra, filas, total):
    precios = [f["Precio"] for f in filas if isinstance(f["Precio"], (int, float))]
    vendedores = Counter(f["ID vendedor"] for f in filas if f["ID vendedor"] is not None)
    n = len(filas)
    vendidos = [f["Vendidos (referencia)"] for f in filas if isinstance(f["Vendidos (referencia)"], (int, float))]
    return {
        "Palabra": palabra,
        "Publicaciones en ML": total,
        "Publicaciones analizadas": n,
        "Vendedores distintos": len(vendedores),
        "% del vendedor más grande": pct(vendedores.most_common(1)[0][1], n) if vendedores else None,
        "Precio mínimo": min(precios) if precios else None,
        "Precio mediana": statistics.median(precios) if precios else None,
        "Precio promedio": round(statistics.mean(precios), 2) if precios else None,
        "Precio máximo": max(precios) if precios else None,
        "% en Full": pct(sum(f["En Full"] == "SÍ" for f in filas), n),
        "% envío gratis": pct(sum(f["Envío gratis"] == "SÍ" for f in filas), n),
        "% tienda oficial": pct(sum(f["Tienda oficial"] == "SÍ" for f in filas), n),
        "% en catálogo": pct(sum(f["En catálogo"] == "SÍ" for f in filas), n),
        "Vendidos (referencia, suma)": sum(vendidos) if vendidos else None,
    }


def exportar(resumen, detalle, destino):
    import pandas as pd
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    with pd.ExcelWriter(destino, engine="openpyxl") as xw:
        pd.DataFrame(resumen).to_excel(xw, sheet_name="Resumen", index=False)
        pd.DataFrame(detalle).to_excel(xw, sheet_name="Detalle", index=False)
        for ws in xw.book.worksheets:
            ws.freeze_panes = "B2"
            ws.auto_filter.ref = ws.dimensions
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="2F5597")
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.row_dimensions[1].height = 32
            for i, col in enumerate(ws.iter_cols(min_row=1, max_row=1), start=1):
                titulo = str(col[0].value)
                ancho = 60 if titulo in ("Título", "Liga") else max(12, min(28, len(titulo) + 4))
                ws.column_dimensions[get_column_letter(i)].width = ancho
                for celda in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                    c = celda[0]
                    if titulo.startswith("%"):
                        c.number_format = "0.0%"
                    elif titulo.startswith("Precio"):
                        c.number_format = '"$"#,##0.00'
                    elif titulo.startswith(("Publicaciones", "Vendedores", "Vendidos", "Disponibles")):
                        c.number_format = "#,##0"


def buscar(palabras, maximo):
    token = token_vigente()
    resumen, detalle = [], []
    for p in palabras:
        print(f"Buscando: {p} ...", end=" ", flush=True)
        filas, total = buscar_palabra(p, maximo, token)
        detalle.extend(filas)
        resumen.append(resumir(p, filas, total))
        print(f"{len(filas)} publicaciones (de {total:,} en ML)")
    destino = CARPETA / f"ml_busqueda_{datetime.now():%Y%m%d_%H%M}.xlsx"
    exportar(resumen, detalle, destino)
    print(f"\nListo: {destino}")


def main():
    ap = argparse.ArgumentParser(description="Análisis de productos en Mercado Libre México")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("login", help="Autoriza la app y guarda el token")
    b = sub.add_parser("buscar", help="Busca palabras y genera el Excel")
    b.add_argument("palabras", nargs="*", help="Palabras a buscar, entre comillas")
    b.add_argument("--archivo", help="Archivo .txt con una palabra por renglón")
    b.add_argument("--max", type=int, default=200, help="Publicaciones por palabra (máx. 1000)")
    a = ap.parse_args()

    if a.cmd == "login":
        login()
        return
    palabras = list(a.palabras)
    if a.archivo:
        palabras += [l.strip() for l in Path(a.archivo).read_text(encoding="utf-8").splitlines() if l.strip()]
    if not palabras:
        sys.exit('Dime qué buscar, por ejemplo: python ml_buscar.py buscar "termo acero"')
    buscar(palabras, max(1, min(a.max, TOPE_OFFSET)))


if __name__ == "__main__":
    main()
