from pathlib import Path
import pandas as pd
import unicodedata as unicodec

# ----------------------------
# Config paths
# ----------------------------
ENTRADA = Path("Dados/Rend-estado.xlsx")         # <<< ajuste o nome se necessário
SAIDA   = Path("Filtrados/Rend-estado-analise.xlsx")

# ----------------------------
# Helpers
# ----------------------------
def norm(s: str) -> str:
    """Normaliza para comparação (lower, sem acento, strip, colapsa espaços)."""
    s = str(s).strip().lower()
    s = ''.join(c for c in unicodec.normalize("NFD", s) if not unicodec.combining(c))
    s = ' '.join(s.split())
    return s

def parent_of(code: str):
    return code.rsplit(".", 1)[0] if "." in code else None

def level_of(code: str) -> int:
    return code.count(".") + 1

def num_key(s: str):
    return [int(x) for x in s.split(".")]

# ----------------------------
# 1) Ler planilha e salvar "Dados Brutos"
# ----------------------------
df = pd.read_excel(ENTRADA, sheet_name=0, header=5, engine="openpyxl")
first_col = df.columns[0]
df = df.rename(columns={first_col: "Estados"})

with pd.ExcelWriter(SAIDA, engine="openpyxl") as ew:
    df.to_excel(ew, sheet_name="Dados Brutos", index=False)

# ----------------------------
# 2) Definir o dicionário de códigos/rótulos/parentes
#    (mapeia os rótulos que aparecem na sua planilha)
# ----------------------------
HIER = [
    ("1",     "Rendimento total e variacao patrimonial",                None),
    ("1.1",   "Rendimento total",                                       "1"),
    ("1.2",   "Rendimento do trabalho",                                 "1"),
    ("1.2.1", "Rendimento do trabalho - empregado",                     "1.2"),
    ("1.2.2", "Rendimento do trabalho - empregador",                    "1.2"),
    ("1.2.3", "Rendimento do trabalho - conta propria",                 "1.2"),
    ("1.3",   "Transferencia",                                          "1"),
    ("1.3.1", "Transferencia - aposentadoria, pensao do inss",          "1.3"),
    ("1.3.2", "Transferencia - aposentadoria, pensao da previdencia publica", "1.3"),
    ("1.3.3", "Transferencia - aposentadoria, pensao da previdencia privada", "1.3"),
    ("1.3.4", "Transferencia - programas sociais federais",             "1.3"),
    ("1.3.5", "Transferencia - pensao alimenticia, mesada ou doacao",   "1.3"),
    ("1.3.6", "Transferencia - outras transferencias",                  "1.3"),
    ("1.4",   "Rendimento de aluguel",                                  "1"),
    ("1.5",   "Outras rendas",                                          "1"),
    ("1.6",   "Rendimento nao monetario",                               "1"),
    ("1.7",   "Variacao do ativo",                                      "1"),
]

# rótulos exatamente como aparecem (com acentos), para renomear colunas
LABELS_ORIGINAIS = [
    "Rendimento total e variação patrimonial",
    "Rendimento total",
    "Rendimento do trabalho",
    "Rendimento do trabalho - empregado",
    "Rendimento do trabalho - empregador",
    "Rendimento do trabalho - conta própria",
    "Transferência",
    "Transferência - aposentadoria, pensão do INSS",
    "Transferência - aposentadoria, pensão da previdência pública",
    "Transferência - aposentadoria, pensão da previdência privada",
    "Transferência - programas sociais federais",
    "Transferência - pensão alimentícia, mesada ou doação",
    "Transferência - outras transferências",
    "Rendimento de aluguel",
    "Outras rendas",
    "Rendimento não monetário",
    "Variação do ativo",
]

# mapa normalizado -> código
labelnorm_to_code = {norm(lbl): code for code, lbl, _ in HIER}
# mapa código -> label “bonito” (com acentos)
code_to_label_bonito = {}
for code, lbl_norm, _ in HIER:
    # tente achar a versão com acento em LABELS_ORIGINAIS; se não achar, usa lbl_norm
    candidato = next((l for l in LABELS_ORIGINAIS if norm(l) == norm(lbl_norm)), lbl_norm)
    code_to_label_bonito[code] = candidato

# ----------------------------
# 3) Renomear colunas da planilha para seus códigos
# ----------------------------
rename_map = {}
colunas_existentes = list(df.columns)[1:]
faltando = []
for c in colunas_existentes:
    key = norm(c)
    code = labelnorm_to_code.get(key)
    if code is None:
        faltando.append(c)
    else:
        rename_map[c] = code

if faltando:
    print("Atenção: estas colunas não foram reconhecidas no dicionário e foram ignoradas:")
    for c in faltando:
        print(" -", c)

df_codes = df.rename(columns=rename_map)

# ----------------------------
# 4) Montar DataFrame do dicionário (ID, ID_Pai, Nivel, Codigo, Label)
# ----------------------------
rows = []
for code, lbl_norm, pai in HIER:
    rows.append({
        "Codigo": code,
        "Label": code_to_label_bonito.get(code, lbl_norm),
        "Nivel": level_of(code),
        "PaiCodigo": pai
    })

rows = sorted(rows, key=lambda r: num_key(r["Codigo"]))
code_to_id = {r["Codigo"]: i+1 for i, r in enumerate(rows)}

df_dic = pd.DataFrame([{
    "ID": code_to_id[r["Codigo"]],
    "ID_Pai": code_to_id.get(r["PaiCodigo"], 0) if r["PaiCodigo"] else 0,
    "Nivel": r["Nivel"],
    "Codigo": r["Codigo"],
    "Label": r["Label"],
} for r in rows], columns=["ID","ID_Pai","Nivel","Codigo","Label"])

with pd.ExcelWriter(SAIDA, engine="openpyxl", mode="a", if_sheet_exists="replace") as ew:
    df_dic.to_excel(ew, sheet_name="Dicionario", index=False)

print("OK! Aba 'Dicionario' criada.")

# ----------------------------
# 5) Criar “Dados Tidy” (UF x Dicionário)
# ----------------------------
df_long = df_codes.melt(id_vars=["Estados"], var_name="Codigo", value_name="Valor")

# anexa info do dicionário
info = df_dic.set_index("Codigo")[["ID","ID_Pai","Nivel","Label"]]
df_long = df_long.join(info, on="Codigo")

# reordena
df_long = df_long[["Estados","ID","ID_Pai","Nivel","Codigo","Label","Valor"]]

with pd.ExcelWriter(SAIDA, engine="openpyxl", mode="a", if_sheet_exists="replace") as ew:
    df_long.to_excel(ew, sheet_name="Dados Tidy", index=False)

print("✅ Pronto! Abas 'Dicionario' e 'Dados Tidy' geradas para rendimentos.")
