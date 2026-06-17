"""
gerar_dados.py
--------------
Gera os dois arquivos Excel de entrada com dados fictícios:
  - dados/sistema_dhl.xlsx    (nosso sistema)
  - dados/sistema_cliente.xlsx (sistema do cliente)

Execute uma vez antes de rodar o main.py
"""

import pandas as pd
import random
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

random.seed(7)

SKUS = [
    ("SKU001", "Caixa Papelao P",        "Embalagens"),
    ("SKU002", "Caixa Papelao M",        "Embalagens"),
    ("SKU003", "Caixa Papelao G",        "Embalagens"),
    ("SKU004", "Fita Adesiva 45mm",      "Embalagens"),
    ("SKU005", "Fita Adesiva 75mm",      "Embalagens"),
    ("SKU006", "Plastico Bolha Rolo",    "Protecao"),
    ("SKU007", "Plastico Bolha Folha",   "Protecao"),
    ("SKU008", "Lacre Plastico 20cm",    "Seguranca"),
    ("SKU009", "Lacre Plastico 30cm",    "Seguranca"),
    ("SKU010", "Etiqueta Logistica",     "Identificacao"),
    ("SKU011", "Etiqueta Fragil",        "Identificacao"),
    ("SKU012", "Palete PBR",             "Movimentacao"),
    ("SKU013", "Palete Plastico",        "Movimentacao"),
    ("SKU014", "Strech Film Rolo",       "Embalagens"),
    ("SKU015", "Papel Craft Rolo",       "Protecao"),
    ("SKU016", "Envelope Plastico P",    "Embalagens"),
    ("SKU017", "Envelope Plastico M",    "Embalagens"),
    ("SKU018", "Cinta Polipropileno",    "Seguranca"),
]

def _formatar_header(caminho, cor_hex):
    wb = load_workbook(caminho)
    ws = wb.active
    fill = PatternFill("solid", fgColor=cor_hex)
    for col_idx, cell in enumerate(ws[1], start=1):
        cell.fill      = fill
        cell.font      = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(col_idx)].width = 22
    ws.row_dimensions[1].height = 20
    wb.save(caminho)


def gerar_sistema_dhl():
    linhas = []
    for sku, produto, categoria in SKUS:
        saldo_inicial = random.randint(50, 800)
        entradas      = random.randint(0, 400)
        saidas        = random.randint(0, min(saldo_inicial + entradas, 350))
        saldo_atual   = saldo_inicial + entradas - saidas
        linhas.append({
            "SKU":            sku,
            "Produto":        produto,
            "Categoria":      categoria,
            "Saldo_Inicial":  saldo_inicial,
            "Entradas":       entradas,
            "Saidas":         saidas,
            "Saldo_Atual":    saldo_atual,
            "Unidade":        "UN",
        })
    df = pd.DataFrame(linhas)
    caminho = "dados/sistema_dhl.xlsx"
    df.to_excel(caminho, index=False, sheet_name="Estoque_DHL")
    _formatar_header(caminho, "1F4E79")
    print(f"  Gerado: {caminho} ({len(df)} SKUs)")
    return df


def gerar_sistema_cliente(df_dhl):
    linhas = []
    for _, row in df_dhl.iterrows():
        # 40% dos SKUs ficam identicos (OK), 60% tem alguma divergencia
        if random.random() < 0.40:
            saldo_c   = row["Saldo_Atual"]
            entradas_c = row["Entradas"]
            saidas_c   = row["Saidas"]
        else:
            fator     = random.choice([0.95, 1.05, 0.90, 1.10, 0.80, 1.15])
            saldo_c   = max(0, round(row["Saldo_Atual"] * fator))
            entradas_c = max(0, row["Entradas"] + random.randint(-20, 20))
            saidas_c   = max(0, row["Saidas"]   + random.randint(-15, 15))

        linhas.append({
            "SKU":           row["SKU"],
            "Produto":       row["Produto"],
            "Categoria":     row["Categoria"],
            "Saldo_Inicial": row["Saldo_Inicial"],
            "Entradas":      entradas_c,
            "Saidas":        saidas_c,
            "Saldo_Atual":   saldo_c,
            "Unidade":       "UN",
        })

    # Remove 2 SKUs do cliente
    skus_remover = random.sample([r["SKU"] for r in linhas], 2)
    linhas = [r for r in linhas if r["SKU"] not in skus_remover]

    # Adiciona 1 SKU extra que so o cliente tem
    linhas.append({
        "SKU": "SKU999", "Produto": "Item Nao Mapeado",
        "Categoria": "Desconhecido", "Saldo_Inicial": 10,
        "Entradas": 5, "Saidas": 2, "Saldo_Atual": 13, "Unidade": "UN",
    })

    df = pd.DataFrame(linhas)
    caminho = "dados/sistema_cliente.xlsx"
    df.to_excel(caminho, index=False, sheet_name="Estoque_Cliente")
    _formatar_header(caminho, "375623")
    print(f"  Gerado: {caminho} ({len(df)} SKUs)")
    print(f"  SKUs removidos (cliente nao tem): {skus_remover}")
    return df


if __name__ == "__main__":
    print("\nGerando bases de dados fictícias...\n")
    df_dhl = gerar_sistema_dhl()
    gerar_sistema_cliente(df_dhl)
    print("\nPronto! Execute agora: python main.py\n")
