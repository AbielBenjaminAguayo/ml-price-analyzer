# ML Price Analyzer

Personal Python tool that reads public search results from Mercado Libre México (site MLM) and summarizes price and competition data into an Excel file. It is used with the owner's own account only, to choose products and set prices before selling with Mercado Envíos Full.

Project page: https://abielbenjaminaguayo.github.io/ml-price-analyzer/

## What it does

1. Authorizes the owner's account with OAuth (authorization code flow, scopes `read` and `offline_access`).
2. Queries `GET /sites/MLM/search` for a list of keywords, 50 results per page, with a short pause between pages.
3. Writes an Excel file with two sheets: **Resumen** (one row per keyword: sellers, largest seller share, price range and median, share in Full, free shipping, official stores, catalog) and **Detalle** (one row per listing).

## What it never does

- Create, edit or pause listings, or change prices.
- Read orders, messages, questions or buyer information.
- Act on behalf of other accounts, or share or resell the data.

## Usage

```bash
pip install requests pandas openpyxl
cp config_ejemplo.json config.json   # add your client_id and client_secret
python ml_buscar.py login            # authorize once; the project page shows the code to copy
python ml_buscar.py buscar "termo acero" "organizador de cables" --max 200
python ml_buscar.py buscar --archivo palabras.txt --max 200
```

`config.json`, `token.json` and the generated Excel files are listed in `.gitignore` and are never committed.
