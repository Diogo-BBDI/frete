#!/usr/bin/env python3
"""
Cálculo de Frete via VTEX — processa planilha Excel com URLs, CEPs e Cidades.

Saídas:
  - PROGRESS:{json}  após cada CEP processado
  - BATCH:{json}     a cada BATCH_SIZE CEPs (lote fechado, arquivo independente)
  - {json}           resumo final na última linha

Uso:
    python calcular_frete.py entrada.xlsx saida.xlsx
"""

import sys
import re
import json
import time
import os
from typing import Optional
from urllib.parse import urlparse
from urllib.request import urlopen, Request
from urllib.error import URLError, HTTPError

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

HEADERS = {
    "User-Agent": "Mozilla/5.0 (compatible; FreteCalc/1.0)",
    "Accept": "application/json",
    "Content-Type": "application/json",
}

STATUS_OK     = "OK"
STATUS_GRATIS = "GRÁTIS"
BATCH_SIZE    = 1000


def _emit_progress(done: int, total: int, cep: str, cidade: str, estado: str,
                   url: str, erros: int) -> None:
    print("PROGRESS:" + json.dumps({
        "done": done, "total": total,
        "cep": cep, "cidade": cidade, "estado": estado, "url": url,
        "erros": erros,
        "pct": round(done / total * 100, 1) if total else 0,
    }), flush=True)


def _emit_batch(num: int, path: str, start_row: int, end_row: int) -> None:
    print("BATCH:" + json.dumps({
        "num": num, "path": path,
        "start": start_row, "end": end_row,
        "filename": os.path.basename(path),
    }), flush=True)


def _request_json(url: str, method: str = "GET", body: Optional[bytes] = None) -> dict:
    req = Request(url, data=body, headers=HEADERS, method=method)
    with urlopen(req, timeout=15) as resp:
        return json.loads(resp.read().decode())


def _slug_from_url(url: str) -> tuple:
    parsed = urlparse(url if url.startswith("http") else f"https://{url}")
    domain = parsed.netloc or parsed.path.split("/")[0]
    path   = parsed.path.rstrip("/")
    slug   = path.rstrip("/p").strip("/").split("/")[-1]
    return domain, slug


def get_sku_from_page(domain: str, slug: str) -> Optional[str]:
    # 1) VTEX Legacy
    try:
        url = f"https://{domain}/api/catalog_system/pub/products/search?fq=linkText:{slug}&_quantity=1"
        products = _request_json(url)
        if isinstance(products, list) and products and products[0].get("items"):
            return str(products[0]["items"][0]["itemId"])
    except Exception:
        pass

    # 2) VTEX IO Intelligent Search
    try:
        query = slug.replace("-", "+")
        url = (
            f"https://{domain}/api/io/_v/api/intelligent-search/"
            f"product_search/trade-policy/1?query={query}&count=1&page=1"
        )
        data  = _request_json(url)
        prods = data.get("products", []) if isinstance(data, dict) else []
        if prods:
            items = prods[0].get("items", [])
            if items:
                return str(items[0].get("itemId", prods[0].get("productId", "")))
            return str(prods[0].get("productId", ""))
    except Exception:
        pass

    # 3) Fallback: HTML
    try:
        req = Request(f"https://{domain}/{slug}/p", headers={**HEADERS, "Accept": "text/html"})
        with urlopen(req, timeout=15) as resp:
            html = resp.read().decode("utf-8", errors="ignore")
        for pat in [r'"skuId"\s*:\s*"?(\d+)"?', r'"itemId"\s*:\s*"(\d+)"']:
            m = re.search(pat, html)
            if m:
                return m.group(1)
    except Exception:
        pass

    return None


def simulate_shipping(domain: str, sku_id: str, cep: str) -> list:
    cep_clean = re.sub(r"\D", "", str(cep))
    url  = f"https://{domain}/api/checkout/pub/orderForms/simulation?sc=1"
    body = json.dumps({
        "items": [{"id": sku_id, "quantity": 1, "seller": "1"}],
        "postalCode": cep_clean,
        "country": "BRA",
    }).encode()

    data     = _request_json(url, method="POST", body=body)
    slas     = []
    logistics = data.get("logisticsInfo", [])
    if logistics:
        for sla in logistics[0].get("slas", []):
            price_cents = sla.get("price", 0)
            slas.append({
                "transportadora": sla.get("name", sla.get("id", "?")),
                "prazo":          sla.get("shippingEstimate", ""),
                "valor":          price_cents / 100,
                "gratis":         price_cents == 0,
            })
    return slas


_sku_cache: dict = {}


def processar_planilha(input_path: str, output_dir: str) -> dict:
    os.makedirs(output_dir, exist_ok=True)

    df = pd.read_excel(input_path, dtype=str)
    df.columns = [c.strip() for c in df.columns]

    col_url    = next((c for c in df.columns if "url"    in c.lower()), df.columns[0])
    col_cep    = next((c for c in df.columns if "cep"    in c.lower()), df.columns[1])
    col_cidade = next((c for c in df.columns if "cidade" in c.lower()), None)
    col_estado = next((c for c in df.columns if "estado" in c.lower() or c.lower() == "uf"), None)

    keep = [col_url, col_cep]
    if col_cidade: keep.append(col_cidade)
    if col_estado: keep.append(col_estado)
    df = df[keep].dropna(subset=[col_url, col_cep])

    total     = len(df)
    erros     = 0
    batch_num = 0
    # buffer só do lote atual
    batch_rows = []
    # rastreia intervalo de linhas de entrada do lote
    batch_start = 1

    batch_paths = []   # todos os arquivos gerados

    for i, (_, row) in enumerate(df.iterrows(), 1):
        url    = str(row[col_url]).strip()
        cep    = str(row[col_cep]).strip()
        cidade = str(row[col_cidade]).strip() if col_cidade else ""
        estado = str(row[col_estado]).strip() if col_estado else ""

        def _row_err(msg):
            return {"URL": url, "Cidade": cidade, "Estado": estado, "CEP": cep,
                    "Transportadora": "-", "Prazo": "-", "Valor (R$)": "-", "Status": msg}

        try:
            domain, slug  = _slug_from_url(url)
            cache_key     = (domain, slug)
            if cache_key not in _sku_cache:
                _sku_cache[cache_key] = get_sku_from_page(domain, slug)
            sku_id = _sku_cache[cache_key]

            if not sku_id:
                batch_rows.append(_row_err("SKU não encontrado"))
                erros += 1
            else:
                slas = simulate_shipping(domain, sku_id, cep)
                if not slas:
                    batch_rows.append({"URL": url, "Cidade": cidade, "Estado": estado,
                                       "CEP": cep, "Transportadora": "Sem opções",
                                       "Prazo": "-", "Valor (R$)": 0.0,
                                       "Status": "Sem frete disponível"})
                else:
                    for sla in slas:
                        batch_rows.append({
                            "URL":            url,
                            "Cidade":         cidade,
                            "Estado":         estado,
                            "CEP":            cep,
                            "Transportadora": sla["transportadora"],
                            "Prazo":          sla["prazo"],
                            "Valor (R$)":     0.0 if sla["gratis"] else sla["valor"],
                            "Status":         STATUS_GRATIS if sla["gratis"] else STATUS_OK,
                        })

        except HTTPError as e:
            batch_rows.append(_row_err(f"HTTP {e.code}"))
            erros += 1
        except URLError as e:
            batch_rows.append(_row_err(f"Erro de rede: {e.reason}"))
            erros += 1
        except Exception as e:
            batch_rows.append(_row_err(f"Erro: {e}"))
            erros += 1

        _emit_progress(i, total, cep, cidade, estado, url, erros)

        # ── Fecha lote a cada BATCH_SIZE linhas de entrada ──────────────
        if i % BATCH_SIZE == 0:
            batch_num += 1
            path = os.path.join(output_dir, f"lote_{batch_num:04d}_linhas_{batch_start}-{i}.xlsx")
            _gerar_excel(batch_rows, path, f"Lote {batch_num} (linhas {batch_start}–{i})")
            _emit_batch(batch_num, path, batch_start, i)
            batch_paths.append(path)
            # reinicia buffer
            batch_rows  = []
            batch_start = i + 1

        time.sleep(0.2)

    # ── Lote final (sobra) ───────────────────────────────────────────────
    if batch_rows:
        batch_num += 1
        path = os.path.join(output_dir, f"lote_{batch_num:04d}_linhas_{batch_start}-{total}.xlsx")
        _gerar_excel(batch_rows, path, f"Lote {batch_num} (linhas {batch_start}–{total})")
        _emit_batch(batch_num, path, batch_start, total)
        batch_paths.append(path)

    total_fretes = sum(
        1 for p in batch_paths
        for _ in [None]  # placeholder — contagem real abaixo
    )
    # Conta linhas reais de frete de todos os lotes (aproximação: usamos batch_rows já zerado)
    # Emitimos o total de fretes via summary
    return {
        "total_linhas":  total,
        "total_lotes":   batch_num,
        "lotes":         batch_paths,
        "erros":         erros,
    }


def _gerar_excel(rows: list, output_path: str, sheet_title: str = "Fretes") -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title[:31]  # Excel limita a 31 chars

    BLUE_BG  = PatternFill("solid", start_color="1F4E79")
    GRAY_BG  = PatternFill("solid", start_color="F2F2F2")
    WHITE_BG = PatternFill("solid", start_color="FFFFFF")
    GREEN_BG = PatternFill("solid", start_color="C6EFCE")
    RED_BG   = PatternFill("solid", start_color="FFC7CE")

    thin   = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    cols       = ["URL", "Cidade", "Estado", "CEP", "Transportadora", "Prazo", "Valor (R$)", "Status"]
    col_widths = [55,    20,       12,       14,    28,               12,      14,            24]

    for j, (col, w) in enumerate(zip(cols, col_widths), 1):
        cell           = ws.cell(row=1, column=j, value=col)
        cell.font      = Font(name="Arial", bold=True, color="FFFFFF", size=11)
        cell.fill      = BLUE_BG
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = border
        ws.column_dimensions[get_column_letter(j)].width = w

    ws.row_dimensions[1].height = 24

    prev_key = None
    shade    = False
    for i, row in enumerate(rows, 2):
        key = (row["URL"], row["CEP"])
        if key != prev_key:
            shade    = not shade
            prev_key = key
        fill   = GRAY_BG if shade else WHITE_BG
        status = row["Status"]

        for j, col in enumerate(cols, 1):
            cell           = ws.cell(row=i, column=j, value=row.get(col, ""))
            cell.border    = border
            cell.alignment = Alignment(vertical="center", wrap_text=(j == 1))
            cell.font      = Font(name="Arial", size=10)

            if col == "Status":
                if status == STATUS_GRATIS:
                    cell.fill = GREEN_BG
                    cell.font = Font(name="Arial", size=10, bold=True, color="276221")
                elif status == STATUS_OK:
                    cell.fill = fill
                else:
                    cell.fill = RED_BG
                    cell.font = Font(name="Arial", size=10, color="9C0006")
            elif col == "Valor (R$)" and isinstance(row.get(col), (int, float)):
                cell.number_format = 'R$ #,##0.00;(R$ #,##0.00);"-"'
                cell.fill = fill
            else:
                cell.fill = fill

        ws.row_dimensions[i].height = 18

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}1"
    wb.save(output_path)
    print(f"Excel salvo: {output_path}", flush=True)


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Uso: python calcular_frete.py entrada.xlsx diretorio_saida/")
        sys.exit(1)
    summary = processar_planilha(sys.argv[1], sys.argv[2])
    print(json.dumps(summary))
