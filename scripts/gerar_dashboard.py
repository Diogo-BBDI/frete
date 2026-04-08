#!/usr/bin/env python3
"""
Gera dashboard Excel multi-aba a partir dos lotes de frete.

Abas:
  1. Visão Geral   — KPIs globais + ranking por estado
  2. Por Estado    — detalhamento por UF
  3. Por Cidade    — detalhamento por cidade/UF
  4. Ranking CEPs  — CEPs ordenados por melhor frete
  5. Transportadoras — breakdown por transportadora

Uso:
    python gerar_dashboard.py /caminho/lotes/ dashboard.xlsx
"""

import sys
import os
import re
import json
from glob import glob

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, GradientFill
from openpyxl.utils import get_column_letter
from openpyxl.styles.numbers import FORMAT_NUMBER_COMMA_SEPARATED1

# ── Paleta ────────────────────────────────────────────────────────────────────
C_BLUE_DARK   = "1F4E79"
C_BLUE_MID    = "2E75B6"
C_BLUE_LIGHT  = "BDD7EE"
C_BLUE_PALE   = "DEEAF1"
C_GREEN_BG    = "C6EFCE"
C_GREEN_FG    = "276221"
C_RED_BG      = "FFC7CE"
C_RED_FG      = "9C0006"
C_YELLOW_BG   = "FFEB9C"
C_YELLOW_FG   = "7D6608"
C_GRAY        = "F2F2F2"
C_WHITE       = "FFFFFF"

FMT_BRL       = 'R$ #,##0.00;(R$ #,##0.00);"-"'
FMT_PCT       = '0.0%'
FMT_INT       = '#,##0'

STATUS_OK     = "OK"
STATUS_GRATIS = "GRÁTIS"


# ── Helpers de estilo ─────────────────────────────────────────────────────────
def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", start_color=hex_color)

def _font(bold=False, color=C_BLUE_DARK, size=10, italic=False) -> Font:
    return Font(name="Arial", bold=bold, color=color, size=size, italic=italic)

_thin = Side(style="thin", color="CCCCCC")
_border = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)

def _hdr_cell(ws, row, col, value, width=None, color=C_BLUE_DARK, wrap=False):
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(name="Arial", bold=True, color=C_WHITE, size=11)
    c.fill      = _fill(color)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=wrap)
    c.border    = _border
    if width:
        ws.column_dimensions[get_column_letter(col)].width = width
    return c

def _data_cell(ws, row, col, value, fill_hex=None, bold=False, fmt=None,
               align="center", color=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(name="Arial", bold=bold, size=10,
                       color=color if color else C_BLUE_DARK)
    c.fill      = _fill(fill_hex) if fill_hex else _fill(C_WHITE)
    c.alignment = Alignment(horizontal=align, vertical="center")
    c.border    = _border
    if fmt:
        c.number_format = fmt
    return c

def _section_title(ws, row, col, value, span, bg=C_BLUE_MID):
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(name="Arial", bold=True, color=C_WHITE, size=12)
    c.fill      = _fill(bg)
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.border    = _border
    if span > 1:
        ws.merge_cells(
            start_row=row, start_column=col,
            end_row=row,   end_column=col + span - 1,
        )
    ws.row_dimensions[row].height = 22
    return c

def _kpi_box(ws, row, col, label, value, bg=C_BLUE_PALE, fmt=None):
    """Caixa KPI de 2 linhas: label (cinza) + valor (grande azul)."""
    label_c = ws.cell(row=row,   column=col, value=label)
    value_c = ws.cell(row=row+1, column=col, value=value)

    label_c.font      = Font(name="Arial", size=9, color="555555", italic=True)
    label_c.fill      = _fill(bg)
    label_c.alignment = Alignment(horizontal="center", vertical="bottom")

    value_c.font      = Font(name="Arial", bold=True, size=14, color=C_BLUE_DARK)
    value_c.fill      = _fill(bg)
    value_c.alignment = Alignment(horizontal="center", vertical="top")
    if fmt:
        value_c.number_format = fmt

    for c in (label_c, value_c):
        c.border = _border

    return label_c, value_c


def _parse_prazo(prazo: str) -> float:
    """Extrai número de strings como '5d', '1bd', '2bd'."""
    m = re.match(r"(\d+)", str(prazo))
    return float(m.group(1)) if m else float("nan")


# ── Carregador de dados ────────────────────────────────────────────────────────
def _load_data(output_dir: str) -> pd.DataFrame:
    files = sorted(glob(os.path.join(output_dir, "lote_*.xlsx")))
    if not files:
        raise FileNotFoundError(f"Nenhum lote encontrado em {output_dir}")

    dfs = []
    for f in files:
        try:
            dfs.append(pd.read_excel(f, dtype=str))
        except Exception:
            pass

    df = pd.concat(dfs, ignore_index=True) if dfs else pd.DataFrame()
    df.columns = [c.strip() for c in df.columns]

    # Garantir colunas esperadas
    for col in ["URL", "Cidade", "Estado", "CEP", "Transportadora", "Prazo", "Valor (R$)", "Status"]:
        if col not in df.columns:
            df[col] = ""

    df["Valor (R$)"] = pd.to_numeric(df["Valor (R$)"], errors="coerce")
    df["Prazo_dias"] = df["Prazo"].apply(_parse_prazo)
    df["Gratis"]     = df["Status"] == STATUS_GRATIS

    return df


# ── ABA 1: Visão Geral ─────────────────────────────────────────────────────────
def _aba_visao_geral(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.active
    ws.title = "Visão Geral"
    ws.sheet_view.showGridLines = False

    df_ok = df[df["Status"].isin([STATUS_OK, STATUS_GRATIS])].copy()

    # ── KPIs ─────────────────────────────────────────────────────────────────
    _section_title(ws, 1, 1, "  DASHBOARD DE FRETES — VISÃO GERAL", 8, C_BLUE_DARK)
    ws.row_dimensions[2].height = 5

    kpis_top = [
        ("CEPs únicos",       df["CEP"].nunique(),                FMT_INT),
        ("Estados",           df_ok["Estado"].nunique(),          FMT_INT),
        ("Cidades",           df_ok["Cidade"].nunique(),          FMT_INT),
        ("Transportadoras",   df_ok["Transportadora"].nunique(),  FMT_INT),
    ]
    kpis_bot = [
        ("Total fretes",      len(df_ok),                         FMT_INT),
        ("Fretes grátis",     int(df_ok["Gratis"].sum()),         FMT_INT),
        ("% grátis",          df_ok["Gratis"].mean() if len(df_ok) else 0, FMT_PCT),
        ("Erros de consulta", int((~df["Status"].isin([STATUS_OK, STATUS_GRATIS])).sum()), FMT_INT),
    ]

    for j, (label, val, fmt) in enumerate(kpis_top, 1):
        _kpi_box(ws, 3, j, label, val, C_BLUE_PALE, fmt)
        ws.column_dimensions[get_column_letter(j)].width = 18

    ws.row_dimensions[3].height = 18
    ws.row_dimensions[4].height = 22

    for j, (label, val, fmt) in enumerate(kpis_bot, 1):
        _kpi_box(ws, 6, j, label, val, C_GRAY, fmt)

    ws.row_dimensions[5].height = 6
    ws.row_dimensions[6].height = 18
    ws.row_dimensions[7].height = 22
    ws.row_dimensions[8].height = 8

    # ── Tabela por Estado ─────────────────────────────────────────────────────
    hdrs = ["Estado", "Cidades", "CEPs únicos", "Total Fretes",
            "Grátis", "% Grátis", "Frete Médio", "Frete Mín", "Frete Máx"]
    wids = [14, 12, 14, 14, 10, 10, 14, 12, 12]

    _section_title(ws, 9, 1, "  Resumo por Estado", len(hdrs), C_BLUE_MID)
    for j, (h, w) in enumerate(zip(hdrs, wids), 1):
        _hdr_cell(ws, 10, j, h, w, C_BLUE_DARK)
    ws.row_dimensions[10].height = 20

    agg = (
        df_ok.groupby("Estado", dropna=False)
        .agg(
            Cidades       =("Cidade",        "nunique"),
            CEPs          =("CEP",           "nunique"),
            TotalFretes   =("Transportadora","count"),
            Gratis        =("Gratis",        "sum"),
            ValorMedio    =("Valor (R$)",    "mean"),
            ValorMin      =("Valor (R$)",    "min"),
            ValorMax      =("Valor (R$)",    "max"),
        )
        .reset_index()
        .sort_values("CEPs", ascending=False)
    )
    agg["PctGratis"] = agg["Gratis"] / agg["TotalFretes"]

    for i, r in enumerate(agg.itertuples(), 11):
        bg = C_GRAY if i % 2 == 0 else C_WHITE
        vals = [r.Estado, r.Cidades, r.CEPs, r.TotalFretes,
                int(r.Gratis), r.PctGratis, r.ValorMedio, r.ValorMin, r.ValorMax]
        fmts = [None, FMT_INT, FMT_INT, FMT_INT, FMT_INT, FMT_PCT, FMT_BRL, FMT_BRL, FMT_BRL]
        for j, (v, f) in enumerate(zip(vals, fmts), 1):
            _data_cell(ws, i, j, v, bg, fmt=f, align="center" if j > 1 else "left")
        ws.row_dimensions[i].height = 16

    # Totais
    tot_row = len(agg) + 11
    _data_cell(ws, tot_row, 1, "TOTAL", C_BLUE_PALE, bold=True, align="left")
    total_vals = [
        None,
        df_ok["CEP"].nunique(), len(df_ok), int(df_ok["Gratis"].sum()),
        df_ok["Gratis"].mean() if len(df_ok) else 0,
        df_ok["Valor (R$)"].mean(), df_ok["Valor (R$)"].min(), df_ok["Valor (R$)"].max(),
    ]
    total_fmts = [None, FMT_INT, FMT_INT, FMT_INT, FMT_PCT, FMT_BRL, FMT_BRL, FMT_BRL]
    for j, (v, f) in enumerate(zip(total_vals, total_fmts), 2):
        _data_cell(ws, tot_row, j, v, C_BLUE_PALE, bold=True, fmt=f)
    ws.row_dimensions[tot_row].height = 18

    ws.freeze_panes = "A11"
    ws.auto_filter.ref = f"A10:{get_column_letter(len(hdrs))}10"


# ── ABA 2: Por Estado ──────────────────────────────────────────────────────────
def _aba_por_estado(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("Por Estado")
    ws.sheet_view.showGridLines = False

    df_ok = df[df["Status"].isin([STATUS_OK, STATUS_GRATIS])].copy()

    hdrs = ["Estado", "Transportadora", "CEPs atendidos", "Cidades atendidas",
            "Total Fretes", "Grátis", "% Grátis",
            "Valor Médio", "Valor Mín", "Valor Máx", "Prazo Médio (dias)"]
    wids = [12, 28, 16, 18, 14, 10, 10, 14, 12, 12, 20]

    _section_title(ws, 1, 1, "  Detalhamento por Estado × Transportadora", len(hdrs), C_BLUE_DARK)

    for j, (h, w) in enumerate(zip(hdrs, wids), 1):
        _hdr_cell(ws, 2, j, h, w, C_BLUE_DARK)
    ws.row_dimensions[2].height = 20

    agg = (
        df_ok.groupby(["Estado", "Transportadora"], dropna=False)
        .agg(
            CEPs      =("CEP",         "nunique"),
            Cidades   =("Cidade",      "nunique"),
            Fretes    =("Status",      "count"),
            Gratis    =("Gratis",      "sum"),
            VMedio    =("Valor (R$)",  "mean"),
            VMin      =("Valor (R$)",  "min"),
            VMax      =("Valor (R$)",  "max"),
            Prazo     =("Prazo_dias",  "mean"),
        )
        .reset_index()
        .sort_values(["Estado", "Fretes"], ascending=[True, False])
    )
    agg["PctGratis"] = agg["Gratis"] / agg["Fretes"]

    prev_estado = None
    shade = False
    for i, r in enumerate(agg.itertuples(), 3):
        if r.Estado != prev_estado:
            shade = not shade
            prev_estado = r.Estado
        bg = C_BLUE_PALE if shade else C_GRAY

        vals = [r.Estado, r.Transportadora, r.CEPs, r.Cidades, r.Fretes,
                int(r.Gratis), r.PctGratis, r.VMedio, r.VMin, r.VMax,
                round(r.Prazo, 1) if not pd.isna(r.Prazo) else None]
        fmts = [None,None,FMT_INT,FMT_INT,FMT_INT,FMT_INT,FMT_PCT,FMT_BRL,FMT_BRL,FMT_BRL,"0.0"]
        for j, (v, f) in enumerate(zip(vals, fmts), 1):
            _data_cell(ws, i, j, v, bg, fmt=f, align="left" if j <= 2 else "center")
        ws.row_dimensions[i].height = 16

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(hdrs))}2"


# ── ABA 3: Por Cidade ──────────────────────────────────────────────────────────
def _aba_por_cidade(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("Por Cidade")
    ws.sheet_view.showGridLines = False

    df_ok = df[df["Status"].isin([STATUS_OK, STATUS_GRATIS])].copy()

    hdrs = ["Estado", "Cidade", "CEPs únicos", "Total Fretes",
            "Grátis", "% Grátis", "Valor Médio", "Valor Mín", "Valor Máx", "Melhor Transportadora"]
    wids = [12, 24, 14, 14, 10, 10, 14, 12, 12, 28]

    _section_title(ws, 1, 1, "  Detalhamento por Cidade", len(hdrs), C_BLUE_DARK)
    for j, (h, w) in enumerate(zip(hdrs, wids), 1):
        _hdr_cell(ws, 2, j, h, w, C_BLUE_DARK)
    ws.row_dimensions[2].height = 20

    agg = (
        df_ok.groupby(["Estado", "Cidade"], dropna=False)
        .agg(
            CEPs    =("CEP",         "nunique"),
            Fretes  =("Status",      "count"),
            Gratis  =("Gratis",      "sum"),
            VMedio  =("Valor (R$)",  "mean"),
            VMin    =("Valor (R$)",  "min"),
            VMax    =("Valor (R$)",  "max"),
        )
        .reset_index()
        .sort_values(["Estado", "Cidade"])
    )
    agg["PctGratis"] = agg["Gratis"] / agg["Fretes"]

    # Melhor transportadora por cidade = mais frequente com menor valor médio
    best = (
        df_ok.groupby(["Estado", "Cidade", "Transportadora"], dropna=False)["Valor (R$)"]
        .mean()
        .reset_index()
        .sort_values("Valor (R$)")
        .groupby(["Estado", "Cidade"])
        .first()
        .reset_index()[["Estado", "Cidade", "Transportadora"]]
        .rename(columns={"Transportadora": "MelhorTransp"})
    )
    agg = agg.merge(best, on=["Estado", "Cidade"], how="left")

    prev_estado = None
    shade = False
    for i, r in enumerate(agg.itertuples(), 3):
        if r.Estado != prev_estado:
            shade = not shade
            prev_estado = r.Estado
        bg = C_BLUE_PALE if shade else C_GRAY

        vals = [r.Estado, r.Cidade, r.CEPs, r.Fretes,
                int(r.Gratis), r.PctGratis, r.VMedio, r.VMin, r.VMax,
                getattr(r, "MelhorTransp", "")]
        fmts = [None,None,FMT_INT,FMT_INT,FMT_INT,FMT_PCT,FMT_BRL,FMT_BRL,FMT_BRL,None]
        for j, (v, f) in enumerate(zip(vals, fmts), 1):
            _data_cell(ws, i, j, v, bg, fmt=f, align="left" if j <= 2 else "center")
        ws.row_dimensions[i].height = 16

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(hdrs))}2"


# ── ABA 4: Ranking CEPs ────────────────────────────────────────────────────────
def _aba_ranking_cep(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("Ranking CEPs")
    ws.sheet_view.showGridLines = False

    df_ok = df[df["Status"].isin([STATUS_OK, STATUS_GRATIS])].copy()

    hdrs = ["#", "CEP", "Cidade", "Estado", "Fretes",
            "Grátis?", "Menor Valor", "Transportadora Mais Barata", "Prazo"]
    wids = [6, 12, 24, 12, 10, 10, 14, 30, 12]

    _section_title(ws, 1, 1, "  Ranking de CEPs — Melhor Frete Disponível", len(hdrs), C_BLUE_DARK)
    for j, (h, w) in enumerate(zip(hdrs, wids), 1):
        _hdr_cell(ws, 2, j, h, w, C_BLUE_DARK)
    ws.row_dimensions[2].height = 20

    # Para cada CEP: pega a opção mais barata (excluindo sem-frete)
    df_preco = df_ok[df_ok["Valor (R$)"].notna()].copy()

    best_por_cep = (
        df_preco.sort_values("Valor (R$)")
        .groupby("CEP")
        .first()
        .reset_index()[["CEP", "Cidade", "Estado", "Transportadora", "Valor (R$)", "Prazo", "Gratis"]]
    )
    fretes_por_cep = df_ok.groupby("CEP")["Status"].count().reset_index().rename(columns={"Status": "Fretes"})
    ranking = best_por_cep.merge(fretes_por_cep, on="CEP", how="left")
    ranking = ranking.sort_values("Valor (R$)")

    for i, r in enumerate(ranking.itertuples(), 3):
        tem_gratis = bool(r.Gratis)
        bg = C_GREEN_BG if tem_gratis else (C_GRAY if i % 2 == 0 else C_WHITE)

        vals = [i - 2, r.CEP, r.Cidade, r.Estado, r.Fretes,
                "✓ Grátis" if tem_gratis else "Não",
                0.0 if tem_gratis else r._6,  # Valor (R$)
                r.Transportadora, r.Prazo]
        fmts = [FMT_INT, None, None, None, FMT_INT, None, FMT_BRL, None, None]
        for j, (v, f) in enumerate(zip(vals, fmts), 1):
            bold = tem_gratis and j in (6, 7)
            color = C_GREEN_FG if tem_gratis and j in (6, 7) else None
            _data_cell(ws, i, j, v, bg, bold=bold, fmt=f,
                       align="left" if j in (3, 4, 8) else "center", color=color)
        ws.row_dimensions[i].height = 16

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(hdrs))}2"


# ── ABA 5: Transportadoras ─────────────────────────────────────────────────────
def _aba_transportadoras(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("Transportadoras")
    ws.sheet_view.showGridLines = False

    df_ok = df[df["Status"].isin([STATUS_OK, STATUS_GRATIS])].copy()

    hdrs = ["#", "Transportadora", "Total Fretes", "Estados", "Cidades",
            "CEPs", "Grátis", "% Grátis",
            "Valor Médio", "Valor Mín", "Valor Máx", "Prazo Médio (dias)"]
    wids = [6, 30, 14, 10, 12, 12, 10, 10, 14, 12, 12, 20]

    _section_title(ws, 1, 1, "  Detalhamento por Transportadora", len(hdrs), C_BLUE_DARK)
    for j, (h, w) in enumerate(zip(hdrs, wids), 1):
        _hdr_cell(ws, 2, j, h, w, C_BLUE_DARK)
    ws.row_dimensions[2].height = 20

    agg = (
        df_ok.groupby("Transportadora", dropna=False)
        .agg(
            Fretes  =("Status",      "count"),
            Estados =("Estado",      "nunique"),
            Cidades =("Cidade",      "nunique"),
            CEPs    =("CEP",         "nunique"),
            Gratis  =("Gratis",      "sum"),
            VMedio  =("Valor (R$)",  "mean"),
            VMin    =("Valor (R$)",  "min"),
            VMax    =("Valor (R$)",  "max"),
            Prazo   =("Prazo_dias",  "mean"),
        )
        .reset_index()
        .sort_values("Fretes", ascending=False)
    )
    agg["PctGratis"] = agg["Gratis"] / agg["Fretes"]

    for i, r in enumerate(agg.itertuples(), 3):
        eh_gratis_dominante = r.PctGratis >= 0.5
        bg = C_GREEN_BG if eh_gratis_dominante else (C_GRAY if i % 2 == 0 else C_WHITE)

        vals = [i - 2, r.Transportadora, r.Fretes, r.Estados, r.Cidades, r.CEPs,
                int(r.Gratis), r.PctGratis, r.VMedio, r.VMin, r.VMax,
                round(r.Prazo, 1) if not pd.isna(r.Prazo) else None]
        fmts = [FMT_INT,None,FMT_INT,FMT_INT,FMT_INT,FMT_INT,FMT_INT,FMT_PCT,FMT_BRL,FMT_BRL,FMT_BRL,"0.0"]
        for j, (v, f) in enumerate(zip(vals, fmts), 1):
            _data_cell(ws, i, j, v, bg, fmt=f, align="left" if j == 2 else "center")
        ws.row_dimensions[i].height = 16

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(hdrs))}2"


# ── Entry point ────────────────────────────────────────────────────────────────
def gerar_dashboard(output_dir: str, dashboard_path: str) -> dict:
    print(f"Carregando lotes de: {output_dir}", flush=True)
    df = _load_data(output_dir)

    wb = Workbook()
    print("Gerando Visão Geral...",   flush=True); _aba_visao_geral(wb, df)
    print("Gerando Por Estado...",    flush=True); _aba_por_estado(wb, df)
    print("Gerando Por Cidade...",    flush=True); _aba_por_cidade(wb, df)
    print("Gerando Ranking CEPs...",  flush=True); _aba_ranking_cep(wb, df)
    print("Gerando Transportadoras...", flush=True); _aba_transportadoras(wb, df)

    wb.save(dashboard_path)
    print(f"Dashboard salvo: {dashboard_path}", flush=True)

    df_ok = df[df["Status"].isin([STATUS_OK, STATUS_GRATIS])]
    return {
        "ceps_unicos":      int(df["CEP"].nunique()),
        "estados":          int(df_ok["Estado"].nunique()),
        "cidades":          int(df_ok["Cidade"].nunique()),
        "transportadoras":  int(df_ok["Transportadora"].nunique()),
        "total_fretes":     len(df_ok),
        "gratis":           int(df_ok["Gratis"].sum()),
    }


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Uso: python gerar_dashboard.py lotes_dir/ dashboard.xlsx")
        sys.exit(1)
    result = gerar_dashboard(sys.argv[1], sys.argv[2])
    print(json.dumps(result))
