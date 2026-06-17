"""
reconciliacao.py
----------------
Carrega os dois Excels e executa a reconciliacao completa:
  - Merge por SKU (full outer join)
  - Calculo de divergencias de saldo, entradas e saidas
  - Classificacao de cada SKU (OK, DIVERGENTE, SO_DHL, SO_CLIENTE)
  - Snapshot: valida se  Saldo_Inicial + Entradas - Saidas == Saldo_Atual
"""

import pandas as pd


# Colunas numericas que serao comparadas
COLS_NUM = ["Saldo_Inicial", "Entradas", "Saidas", "Saldo_Atual"]


def carregar_base(caminho: str, aba: str, sistema: str) -> pd.DataFrame:
    df = pd.read_excel(caminho, sheet_name=aba)
    df.columns = df.columns.str.strip()
    df["SKU"] = df["SKU"].str.strip().str.upper()

    colunas_faltando = [c for c in ["SKU", "Produto"] + COLS_NUM if c not in df.columns]
    if colunas_faltando:
        raise ValueError(f"[{sistema}] Colunas ausentes: {colunas_faltando}")

    # Renomeia colunas numericas com sufixo do sistema
    rename = {c: f"{c}_{sistema}" for c in COLS_NUM}
    df = df.rename(columns=rename)
    print(f"  Carregado [{sistema}]: {len(df)} SKUs")
    return df


def reconciliar(caminho_dhl: str, caminho_cliente: str) -> dict:
    """
    Executa o merge e retorna um dict com os DataFrames de resultado.
    """
    df_dhl     = carregar_base(caminho_dhl,     "Estoque_DHL",     "DHL")
    df_cliente = carregar_base(caminho_cliente,  "Estoque_Cliente", "CLI")

    # Full outer join por SKU
    df = pd.merge(
        df_dhl[["SKU", "Produto", "Categoria"] + [f"{c}_DHL" for c in COLS_NUM]],
        df_cliente[["SKU"] + [f"{c}_CLI" for c in COLS_NUM]],
        on="SKU", how="outer", indicator=True
    )

    # Preenche NaN com 0 para calculos
    for col in [f"{c}_DHL" for c in COLS_NUM] + [f"{c}_CLI" for c in COLS_NUM]:
        df[col] = df[col].fillna(0).astype(int)

    # Preenche descricao para SKUs so do cliente
    df["Produto"]   = df["Produto"].fillna("(Sem descricao no DHL)")
    df["Categoria"] = df["Categoria"].fillna("Desconhecido")

    # --- Divergencias ---
    for c in COLS_NUM:
        df[f"Dif_{c}"] = df[f"{c}_DHL"] - df[f"{c}_CLI"]

    # --- Status de cada SKU ---
    def _status(row):
        if row["_merge"] == "left_only":
            return "SO_DHL"
        if row["_merge"] == "right_only":
            return "SO_CLIENTE"
        if row["Dif_Saldo_Atual"] == 0 and row["Dif_Entradas"] == 0 and row["Dif_Saidas"] == 0:
            return "OK"
        return "DIVERGENTE"

    df["Status"] = df.apply(_status, axis=1)
    df = df.drop(columns=["_merge"])

    # --- Validacao de Snapshot (por sistema) ---
    def _snapshot(df_base, sufixo):
        rows = []
        for _, r in df_base.iterrows():
            esperado = r[f"Saldo_Inicial_{sufixo}"] + r[f"Entradas_{sufixo}"] - r[f"Saidas_{sufixo}"]
            real     = r[f"Saldo_Atual_{sufixo}"]
            dif      = real - esperado
            rows.append({
                "SKU":            r["SKU"],
                "Produto":        r.get("Produto", ""),
                "Saldo_Inicial":  r[f"Saldo_Inicial_{sufixo}"],
                "Entradas":       r[f"Entradas_{sufixo}"],
                "Saidas":         r[f"Saidas_{sufixo}"],
                "Saldo_Esperado": esperado,
                "Saldo_Real":     real,
                "Diferenca":      dif,
                "Validacao":      "OK" if dif == 0 else "ERRO_SNAPSHOT",
            })
        return pd.DataFrame(rows)

    df_snap_dhl = _snapshot(
        df_dhl.rename(columns={"Produto": "Produto", "Categoria": "Categoria"}),
        "DHL"
    )
    df_snap_cli = _snapshot(
        df_cliente.merge(
            df_dhl[["SKU", "Produto", "Categoria"]], on="SKU", how="left"
        ).fillna("(Sem descricao no DHL)"),
        "CLI"
    )

    # --- Resumo executivo ---
    total       = len(df)
    ok          = (df["Status"] == "OK").sum()
    divergentes = (df["Status"] == "DIVERGENTE").sum()
    so_dhl      = (df["Status"] == "SO_DHL").sum()
    so_cliente  = (df["Status"] == "SO_CLIENTE").sum()

    resumo = {
        "Total SKUs analisados":          total,
        "SKUs sem divergencia (OK)":      int(ok),
        "SKUs com divergencia":           int(divergentes),
        "SKUs apenas no DHL":             int(so_dhl),
        "SKUs apenas no Cliente":         int(so_cliente),
        "Acuracia (%)":                   round(ok / total * 100, 1),
        "Diferenca total Saldo_Atual":    int(df["Dif_Saldo_Atual"].sum()),
        "Diferenca total Entradas":       int(df["Dif_Entradas"].sum()),
        "Diferenca total Saidas":         int(df["Dif_Saidas"].sum()),
        "Erros snapshot DHL":             int((df_snap_dhl["Validacao"] == "ERRO_SNAPSHOT").sum()),
        "Erros snapshot Cliente":         int((df_snap_cli["Validacao"] == "ERRO_SNAPSHOT").sum()),
    }

    print(f"\n  Resultado: {ok}/{total} SKUs OK | Acuracia: {resumo['Acuracia (%)']}%")

    return {
        "comparativo":   df,
        "snapshot_dhl":  df_snap_dhl,
        "snapshot_cli":  df_snap_cli,
        "resumo":        resumo,
    }
