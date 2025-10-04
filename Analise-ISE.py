# -*- coding: utf-8 -*-

import numpy as np
import pandas as pd
from pathlib import Path

# ============================
#       CONFIGURAÇÕES
# ============================

# Caminhos dos arquivos
ARQ_DESP = "Filtrados/Desp-estado-analise.xlsx"
ARQ_REND = "Filtrados/Rend-estado-analise.xlsx"

# Nome da aba a ser lida nas duas planilhas
SHEET_TIDY = "Dados Tidy"

# Labels (exatamente como aparecem na planilha Tidy)
LABEL_DESPESA_TOTAL = "Despesa total"
LABEL_RENDA_TOTAL = "Rendimento total e variação patrimonial"

# Faixas de classificação (com teto de 100%)
CLASS_BANDS = [
    ("Muito saudável", 0,   50),
    ("Saudável",       50,  70),
    ("Médio",          70,  85),
    ("Arriscado",      85,  95),
    ("Problemático",   95, 100),
    # "Perigoso": exatamente 100% (quando despesa >= renda após cap)
]

# Nome do arquivo de saída
ARQ_SAIDA = "Filtrados/ISE_resumo_estadual.xlsx"


# ============================
#       FUNÇÕES AUXILIARES
# ============================

def _pct(num, den):
    if pd.isna(num) or pd.isna(den) or den == 0:
        return np.nan
    return (num / den) * 100.0

def _classificar(p):
    if pd.isna(p):
        return "Sem dados"
    if np.isclose(p, 100.0, rtol=0, atol=1e-9) or p > 100.0:
        return "Perigoso"
    for nome, lo, hi in CLASS_BANDS:
        if lo <= p < hi:
            return nome
    return "Sem dados"

def _safe_lower(s):
    return str(s).strip().lower() if pd.notna(s) else ""


# ============================
#           CARGA
# ============================

for f in [ARQ_DESP, ARQ_REND]:
    if not Path(f).exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {f}")

df_desp = pd.read_excel(ARQ_DESP, sheet_name=SHEET_TIDY)
df_rend = pd.read_excel(ARQ_REND, sheet_name=SHEET_TIDY)

desp_total = (
    df_desp.loc[
        df_desp["Label"].str.fullmatch(LABEL_DESPESA_TOTAL, case=False, na=False),
        ["Estados", "Valor"]
    ]
    .rename(columns={"Valor": "DespesaTotal"})
)

rend_total = (
    df_rend.loc[
        df_rend["Label"].str.fullmatch(LABEL_RENDA_TOTAL, case=False, na=False),
        ["Estados", "Valor"]
    ]
    .rename(columns={"Valor": "RendaTotal"})
)

base = pd.merge(rend_total, desp_total, on="Estados", how="outer")


# ============================
#         CÁLCULOS
# ============================

base["PercRendaGasto"] = base.apply(lambda r: _pct(r["DespesaTotal"], r["RendaTotal"]), axis=1)
base["PercRendaGasto"] = base["PercRendaGasto"].clip(upper=100)
base["PercRendaQueSobra"] = 100 - base["PercRendaGasto"]

br = base.loc[base["Estados"].str.fullmatch("Brasil", case=False, na=False)]
if not br.empty:
    renda_br = float(br["RendaTotal"].iloc[0]) if pd.notna(br["RendaTotal"].iloc[0]) else np.nan
    desp_br  = float(br["DespesaTotal"].iloc[0]) if pd.notna(br["DespesaTotal"].iloc[0]) else np.nan
    perc_br  = float(br["PercRendaGasto"].iloc[0]) if pd.notna(br["PercRendaGasto"].iloc[0]) else np.nan
else:
    renda_br = desp_br = perc_br = np.nan

base["Renda_vs_Brasil_%"] = base["RendaTotal"].apply(lambda v: _pct(v, renda_br))
base["Gasto_vs_Brasil_%"] = base["DespesaTotal"].apply(lambda v: _pct(v, desp_br))
base["Perc_vs_Brasil_%"]  = base["PercRendaGasto"].apply(lambda v: _pct(v, perc_br))

base["ClasseISE"] = base["PercRendaGasto"].apply(_classificar)


# ============================
#         ORDENAÇÃO
# ============================

if not br.empty:
    brasil_row = base.loc[base["Estados"].str.fullmatch("Brasil", case=False, na=False)]
    outros = base.loc[~base["Estados"].str.fullmatch("Brasil", case=False, na=False)].copy()
    outros = outros.sort_values(by="PercRendaGasto", ascending=False, na_position="last")
    final = pd.concat([brasil_row, outros], ignore_index=True)
else:
    final = base.sort_values(by="PercRendaGasto", ascending=False, na_position="last").reset_index(drop=True)


# ============================
#          SAÍDA
# ============================

export_cols = [
    "Estados",
    "RendaTotal",
    "DespesaTotal",
    "PercRendaGasto",
    "PercRendaQueSobra",
    "Renda_vs_Brasil_%",
    "Gasto_vs_Brasil_%",
    "Perc_vs_Brasil_%",
    "ClasseISE",
]

final_export = final[export_cols].copy()

with pd.ExcelWriter(ARQ_SAIDA, engine="xlsxwriter") as writer:
    final_export.to_excel(writer, sheet_name="Resumo", index=False)

print(f"OK! Arquivo gerado: {ARQ_SAIDA}")
