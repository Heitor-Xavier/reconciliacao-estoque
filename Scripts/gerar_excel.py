"""
gerar_excel.py
--------------
Gera o Excel de resultado com 4 abas formatadas:
  1. Resumo Executivo  -- KPIs e semaforo visual
  2. Comparativo       -- linha a linha com status colorido
  3. Snapshot DHL      -- validacao interna do nosso sistema
  4. Snapshot Cliente  -- validacao interna do sistema do cliente
"""

import os
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.series import DataPoint


# ── Paleta ────────────────────────────────────────────────────
C_AZUL_ESC   = "1F4E79"
C_AZUL_MED   = "2E75B6"
C_AZUL_CLA   = "BDD7EE"
C_VERDE      = "70AD47"
C_VERDE_CLA  = "E2EFDA"
C_LARANJA    = "ED7D31"
C_LARANJA_C  = "FCE4D6"
C_VERMELHO   = "FF0000"
C_VERM_CLA   = "FFCCCC"
C_ROXO       = "7030A0"
C_ROXO_CLA   = "EAD1FB"
C_CINZA      = "F2F2F2"
C_CINZA_MED  = "D9D9D9"
C_BRANCO     = "FFFFFF"
C_PRETO      = "000000"

STATUS_CORES = {
    "OK":          (C_VERDE,    C_VERDE_CLA),
    "DIVERGENTE":  (C_LARANJA,  C_LARANJA_C),
    "SO_DHL":      (C_AZUL_MED, C_AZUL_CLA),
    "SO_CLIENTE":  (C_ROXO,     C_ROXO_CLA),
    "ERRO_SNAPSHOT": (C_VERMELHO, C_VERM_CLA),
}

STATUS_LABEL = {
    "OK":           "OK",
    "DIVERGENTE":   "DIVERGENTE",
    "SO_DHL":       "SOMENTE NO DHL",
    "SO_CLIENTE":   "SOMENTE NO CLIENTE",
    "ERRO_SNAPSHOT":"ERRO SNAPSHOT",
}


# ── Helpers de estilo ─────────────────────────────────────────
def fill(hex_c):
    return PatternFill("solid", fgColor=hex_c)

def font(bold=False, color=C_PRETO, size=11, italic=False):
    return Font(bold=bold, color=color, size=size, name="Calibri", italic=italic)

def border(color=C_CINZA_MED):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def center(wrap=False):
    return Alignment(horizontal="center", vertical="center", wrap_text=wrap)

def left():
    return Alignment(horizontal="left", vertical="center")

def _auto_width(ws, extra=4, max_w=45):
    for col in ws.columns:
        w = max((len(str(c.value or "")) for c in col), default=8)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(w + extra, max_w)

def _header_row(ws, colunas, linha=1, cor=C_AZUL_ESC, altura=22):
    for i, txt in enumerate(colunas, 1):
        c = ws.cell(row=linha, column=i, value=txt)
        c.fill      = fill(cor)
        c.font      = font(bold=True, color=C_BRANCO, size=10)
        c.alignment = center(wrap=True)
        c.border    = border()
    ws.row_dimensions[linha].height = altura

def _titulo_aba(ws, texto, n_cols, subtitulo=""):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
    c = ws.cell(row=1, column=1, value=texto)
    c.fill = fill(C_AZUL_ESC); c.font = font(bold=True, color=C_BRANCO, size=14)
    c.alignment = center()
    ws.row_dimensions[1].height = 32

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_cols)
    c2 = ws.cell(row=2, column=1, value=subtitulo or
                 f"Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}  |  Dados fictícios para portfólio")
    c2.fill = fill(C_AZUL_MED); c2.font = font(color=C_BRANCO, size=9)
    c2.alignment = center()
    ws.row_dimensions[2].height = 16


# ── Aba 1: Resumo Executivo ───────────────────────────────────
def _aba_resumo(wb, resumo: dict):
    ws = wb.create_sheet("Resumo Executivo")
    _titulo_aba(ws, "Reconciliacao de Estoque -- Resumo Executivo", 6)

    # -- Cards de KPI (linha 4-5) --
    cards = [
        ("Total SKUs",        resumo["Total SKUs analisados"],         C_AZUL_MED,  C_BRANCO),
        ("SKUs OK",           resumo["SKUs sem divergencia (OK)"],     C_VERDE,     C_BRANCO),
        ("Divergentes",       resumo["SKUs com divergencia"],          C_LARANJA,   C_BRANCO),
        ("Somente DHL",       resumo["SKUs apenas no DHL"],            C_AZUL_MED,  C_BRANCO),
        ("Somente Cliente",   resumo["SKUs apenas no Cliente"],        C_ROXO,      C_BRANCO),
        ("Acuracia (%)",      f"{resumo['Acuracia (%)']}%",            C_VERDE if resumo["Acuracia (%)"] >= 80 else C_LARANJA, C_BRANCO),
    ]

    ws.row_dimensions[4].height = 18
    ws.row_dimensions[5].height = 32
    for i, (label, valor, bg, fg) in enumerate(cards, 1):
        c_label = ws.cell(row=4, column=i, value=label)
        c_label.fill = fill(bg); c_label.font = font(bold=True, color=fg, size=9)
        c_label.alignment = center()

        c_val = ws.cell(row=5, column=i, value=valor)
        c_val.fill = fill(bg); c_val.font = font(bold=True, color=fg, size=18)
        c_val.alignment = center()

    ws.row_dimensions[6].height = 8   # espaco

    # -- Tabela de indicadores (linha 7+) --
    _header_row(ws, ["Indicador", "Valor", "Referencia", "Situacao"], linha=7, cor=C_AZUL_ESC)
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 20

    indicadores = [
        ("Acuracia geral (%)",              f"{resumo['Acuracia (%)']}%",              ">= 95%",   "OK" if resumo["Acuracia (%)"] >= 95 else "DIVERGENTE"),
        ("SKUs sem divergencia",            resumo["SKUs sem divergencia (OK)"],        "--",       "OK"),
        ("SKUs com divergencia de saldo",   resumo["SKUs com divergencia"],             "0",        "OK" if resumo["SKUs com divergencia"] == 0 else "DIVERGENTE"),
        ("SKUs somente no DHL",             resumo["SKUs apenas no DHL"],               "0",        "OK" if resumo["SKUs apenas no DHL"] == 0 else "SO_DHL"),
        ("SKUs somente no Cliente",         resumo["SKUs apenas no Cliente"],           "0",        "OK" if resumo["SKUs apenas no Cliente"] == 0 else "SO_CLIENTE"),
        ("Diferenca total de Saldo Atual",  resumo["Diferenca total Saldo_Atual"],      "0",        "OK" if resumo["Diferenca total Saldo_Atual"] == 0 else "DIVERGENTE"),
        ("Diferenca total de Entradas",     resumo["Diferenca total Entradas"],         "0",        "OK" if resumo["Diferenca total Entradas"] == 0 else "DIVERGENTE"),
        ("Diferenca total de Saidas",       resumo["Diferenca total Saidas"],           "0",        "OK" if resumo["Diferenca total Saidas"] == 0 else "DIVERGENTE"),
        ("Erros de Snapshot DHL",           resumo["Erros snapshot DHL"],               "0",        "OK" if resumo["Erros snapshot DHL"] == 0 else "DIVERGENTE"),
        ("Erros de Snapshot Cliente",       resumo["Erros snapshot Cliente"],            "0",        "OK" if resumo["Erros snapshot Cliente"] == 0 else "DIVERGENTE"),
    ]

    for r, (ind, val, ref, status) in enumerate(indicadores, start=8):
        bg_txt, bg_lin = STATUS_CORES.get(status, (C_PRETO, C_CINZA))
        zebra = C_CINZA if r % 2 == 0 else C_BRANCO

        def _c(col, v, aln="center"):
            cell = ws.cell(row=r, column=col, value=v)
            cell.border    = border()
            cell.alignment = center() if aln == "center" else left()
            return cell

        c0 = _c(1, ind, "left");  c0.fill = fill(zebra);   c0.font = font(size=10)
        c1 = _c(2, val);           c1.fill = fill(zebra);   c1.font = font(bold=True, size=10)
        c2 = _c(3, ref);           c2.fill = fill(zebra);   c2.font = font(size=10, italic=True, color="888888")
        c3 = _c(4, STATUS_LABEL.get(status, status))
        c3.fill = fill(bg_lin); c3.font = font(bold=True, color=bg_txt, size=10)
        ws.row_dimensions[r].height = 18

    # -- Grafico de pizza (status dos SKUs) --
    dados_grafico = [
        ("OK",             resumo["SKUs sem divergencia (OK)"]),
        ("Divergente",     resumo["SKUs com divergencia"]),
        ("So DHL",         resumo["SKUs apenas no DHL"]),
        ("So Cliente",     resumo["SKUs apenas no Cliente"]),
    ]
    linha_g = len(indicadores) + 10
    ws.cell(row=linha_g, column=1, value="Status")
    ws.cell(row=linha_g, column=2, value="Qtd")
    for i, (lbl, qtd) in enumerate(dados_grafico, 1):
        ws.cell(row=linha_g + i, column=1, value=lbl)
        ws.cell(row=linha_g + i, column=2, value=qtd)

    pie = PieChart()
    pie.title  = "Distribuicao de Status dos SKUs"
    pie.style  = 10
    pie.width  = 14; pie.height = 10
    data  = Reference(ws, min_col=2, min_row=linha_g,     max_row=linha_g + len(dados_grafico))
    cats  = Reference(ws, min_col=1, min_row=linha_g + 1, max_row=linha_g + len(dados_grafico))
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(cats)
    ws.add_chart(pie, "E4")


# ── Aba 2: Comparativo linha a linha ─────────────────────────
def _aba_comparativo(wb, df):
    ws = wb.create_sheet("Comparativo")
    cols = [
        "SKU", "Produto", "Categoria",
        "Saldo_Ini DHL", "Entradas DHL", "Saidas DHL", "Saldo_Atu DHL",
        "Saldo_Ini CLI", "Entradas CLI", "Saidas CLI", "Saldo_Atu CLI",
        "Dif Saldo_Ini", "Dif Entradas", "Dif Saidas", "Dif Saldo_Atu",
        "Status",
    ]
    _titulo_aba(ws, "Comparativo DHL x Cliente -- Linha a Linha", len(cols))
    _header_row(ws, cols, linha=3)
    ws.freeze_panes = "A4"

    mapa_cols = {
        "SKU":           "SKU",
        "Produto":       "Produto",
        "Categoria":     "Categoria",
        "Saldo_Ini DHL": "Saldo_Inicial_DHL",
        "Entradas DHL":  "Entradas_DHL",
        "Saidas DHL":    "Saidas_DHL",
        "Saldo_Atu DHL": "Saldo_Atual_DHL",
        "Saldo_Ini CLI": "Saldo_Inicial_CLI",
        "Entradas CLI":  "Entradas_CLI",
        "Saidas CLI":    "Saidas_CLI",
        "Saldo_Atu CLI": "Saldo_Atual_CLI",
        "Dif Saldo_Ini": "Dif_Saldo_Inicial",
        "Dif Entradas":  "Dif_Entradas",
        "Dif Saidas":    "Dif_Saidas",
        "Dif Saldo_Atu": "Dif_Saldo_Atual",
        "Status":        "Status",
    }

    for r_idx, row in enumerate(df.itertuples(index=False), start=4):
        status = getattr(row, "Status", "OK")
        fg_txt, bg_lin = STATUS_CORES.get(status, (C_PRETO, C_BRANCO))
        zebra = bg_lin if status != "OK" else (C_CINZA if r_idx % 2 == 0 else C_BRANCO)

        for c_idx, col_label in enumerate(cols, 1):
            df_col = mapa_cols[col_label]
            valor  = getattr(row, df_col, "")
            cell   = ws.cell(row=r_idx, column=c_idx, value=valor)
            cell.border    = border()
            cell.alignment = center()
            cell.font      = font(size=10)

            if col_label == "Status":
                cell.fill = fill(bg_lin)
                cell.font = font(bold=True, color=fg_txt, size=10)
            elif col_label.startswith("Dif") and isinstance(valor, (int, float)) and valor != 0:
                cell.fill = fill(C_LARANJA_C)
                cell.font = font(bold=True, color=C_LARANJA, size=10)
            else:
                cell.fill = fill(zebra)

        ws.row_dimensions[r_idx].height = 16

    _auto_width(ws)


# ── Aba 3 e 4: Snapshot ───────────────────────────────────────
def _aba_snapshot(wb, df, nome_aba, sistema):
    ws   = wb.create_sheet(nome_aba)
    cols = ["SKU", "Produto", "Saldo Inicial", "Entradas",
            "Saidas", "Saldo Esperado", "Saldo Real", "Diferenca", "Validacao"]
    _titulo_aba(ws, f"Validacao de Snapshot -- {sistema}", len(cols))
    _header_row(ws, cols, linha=3)
    ws.freeze_panes = "A4"

    mapa = {
        "SKU":            "SKU",
        "Produto":        "Produto",
        "Saldo Inicial":  "Saldo_Inicial",
        "Entradas":       "Entradas",
        "Saidas":         "Saidas",
        "Saldo Esperado": "Saldo_Esperado",
        "Saldo Real":     "Saldo_Real",
        "Diferenca":      "Diferenca",
        "Validacao":      "Validacao",
    }

    for r_idx, row in enumerate(df.itertuples(index=False), start=4):
        status = getattr(row, "Validacao", "OK")
        fg_txt, bg_lin = STATUS_CORES.get(status, (C_PRETO, C_BRANCO))
        zebra = C_CINZA if r_idx % 2 == 0 else C_BRANCO

        for c_idx, col_label in enumerate(cols, 1):
            df_col = mapa[col_label]
            valor  = getattr(row, df_col, "")
            cell   = ws.cell(row=r_idx, column=c_idx, value=valor)
            cell.border    = border()
            cell.alignment = center()

            if col_label == "Validacao":
                cell.fill = fill(bg_lin)
                cell.font = font(bold=True, color=fg_txt, size=10)
            elif col_label == "Diferenca" and isinstance(valor, (int, float)) and valor != 0:
                cell.fill = fill(C_VERM_CLA)
                cell.font = font(bold=True, color=C_VERMELHO, size=10)
            else:
                cell.fill = fill(zebra)
                cell.font = font(size=10)

        ws.row_dimensions[r_idx].height = 16

    _auto_width(ws)


# ── Funcao principal ──────────────────────────────────────────
def gerar_excel(resultado: dict, caminho_saida: str):
    wb = Workbook()
    wb.remove(wb.active)

    _aba_resumo(wb, resultado["resumo"])
    _aba_comparativo(wb, resultado["comparativo"])
    _aba_snapshot(wb, resultado["snapshot_dhl"], "Snapshot DHL",     "Sistema DHL")
    _aba_snapshot(wb, resultado["snapshot_cli"], "Snapshot Cliente",  "Sistema Cliente")

    os.makedirs(os.path.dirname(caminho_saida), exist_ok=True)
    wb.save(caminho_saida)
    print(f"  Excel gerado: {caminho_saida}")
