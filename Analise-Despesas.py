from pathlib import Path
import re
import pandas as pd

# ===========================
# Configuração de caminhos
# ===========================
# Caminho do arquivo de entrada (planilha original de despesas por estado)
ENTRADA = Path("Dados/Desp-estado.xlsx")
# Caminho do arquivo de saída (planilha processada com abas auxiliares)
SAIDA   = Path("Filtrados/Desp-estado-analise.xlsx")

# ============================================================
# 1) Ler a planilha e limpar (remover as 5 linhas superiores)
# ============================================================
# header=5 indica que o cabeçalho (nomes das colunas) está na 6ª linha (0-based),
# efetivamente “pulando” 5 linhas iniciais que costumam ter títulos/observações.
df = pd.read_excel(ENTRADA, sheet_name=0, header=5, engine="openpyxl")

# Renomeia a primeira coluna (que contém os nomes dos estados) para "Estados".
# Isso padroniza o nome e facilita os próximos passos.
first_col = df.columns[0]
df = df.rename(columns={first_col: "Estados"})

# Salva imediatamente a aba "Dados Brutos" no arquivo de saída para referência.
# Aqui usamos um ExcelWriter para criar/abrir o arquivo e escrever sem índice.
with pd.ExcelWriter(SAIDA, engine="openpyxl") as ew:
    df.to_excel(ew, sheet_name="Dados Brutos", index=False)

# ============================================================
# 2) Extrair códigos e rótulos (labels) das colunas de contas
# ============================================================
# Muitas colunas vêm no formato "1", "2.3", "2.3.1" seguidas de um texto.
# O regex abaixo captura:
#  - code: a parte numérica hierárquica (ex.: 2.3.1)
#  - label: o texto após o código (ex.: "Despesas correntes")
pat = re.compile(r"^(?P<code>\d+(?:\.\d+)*)\s*(?P<label>.*)$")

# Mapeamento de código -> melhor label encontrado
# (se uma mesma chave aparecer com labels diferentes, fica o mais longo/explicativo)
code_to_label = {}
for c in list(df.columns)[1:]:  # ignora a coluna "Estados"
    m = pat.match(str(c).strip())
    if not m:
        # Se a coluna não bate com o padrão, ignora (pode ser coluna auxiliar)
        continue
    code  = m.group("code").strip()
    # Se "label" vier vazio, tenta remover números do início da string original
    # para obter um texto; em seguida, trim.
    label = (m.group("label") or re.sub(r"^[0-9.]+", "", str(c))).strip()
    # Mantém o label mais informativo (maior comprimento) por código
    if (code not in code_to_label) or (len(label) > len(code_to_label[code])):
        code_to_label[code] = label

# =====================================
# 3) Helpers para lidar com hierarquia
# =====================================
def parent_of(code: str):
    """Retorna o código do nível imediatamente acima (pai).
    Ex.: '2.3.1' -> '2.3' ; '2' -> None"""
    return code.rsplit(".", 1)[0] if "." in code else None

def level_of(code: str) -> int:
    """Nível hierárquico do código.
    Conta pontos + 1. Ex.: '2' -> 1 ; '2.3' -> 2 ; '2.3.1' -> 3"""
    return code.count(".") + 1

def num_key(s: str):
    """Converte '2.10.3' em [2, 10, 3] para ordenação numérica correta."""
    return [int(x) for x in s.split(".")]

# Ordena todos os códigos respeitando a hierarquia numérica (não lexicográfica)
all_codes = sorted(code_to_label.keys(), key=num_key)

# ============================================================
# 4) Montar estrutura: ID, ID_Pai, Nivel, Codigo, Label
# ============================================================
rows_tmp = []
for code in all_codes:
    rows_tmp.append({
        "Codigo": code,
        "Label": code_to_label[code],
        "Nivel": level_of(code),
        "PaiCodigo": parent_of(code)
    })

# Atribui IDs sequenciais de acordo com a ordem hierárquica
rows_tmp = sorted(rows_tmp, key=lambda r: num_key(r["Codigo"]))
code_to_id = {r["Codigo"]: i+1 for i, r in enumerate(rows_tmp)}  # IDs 1..N

# Constrói linhas finais substituindo PaiCodigo pelo respectivo ID_Pai (ou 0 se não houver)
rows_final = []
for r in rows_tmp:
    codigo = r["Codigo"]
    id_    = code_to_id[codigo]
    id_pai = code_to_id.get(r["PaiCodigo"], 0) if r["PaiCodigo"] else 0
    rows_final.append({
        "ID": id_,
        "ID_Pai": id_pai,
        "Nivel": r["Nivel"],
        "Codigo": codigo,
        "Label": r["Label"],
    })

# DataFrame dicionário: estrutura hierárquica dos códigos
df_dic = pd.DataFrame(rows_final, columns=["ID","ID_Pai","Nivel","Codigo","Label"])

# ============================================================
# 5) Escrever a aba "Dicionario" (A1) no arquivo de saída
# ============================================================
# mode="a" abre o arquivo existente para anexar/alterar,
# if_sheet_exists="replace" substitui a aba se ela já existir.
with pd.ExcelWriter(SAIDA, engine="openpyxl", mode="a", if_sheet_exists="replace") as ew:
    df_dic.to_excel(ew, sheet_name="Dicionario", index=False)

print("OK! Aba 'Dicionario' criada com ID, ID_Pai, Nivel, Codigo, Label.")

# ============================================================
# 6) Criar a aba "Dados Tidy" (formato longo: UF x Dicionário)
# ============================================================
# Prepara um dicionário rápido: Codigo -> (Label, ID, ID_Pai, Nivel)
map_info = {
    str(row["Codigo"]): (row["Label"], row["ID"], row["ID_Pai"], row["Nivel"])
    for _, row in df_dic.iterrows()
}

# Vamos renomear as colunas da planilha bruta para que contenham apenas o "Codigo"
# (ex.: "2.3 Despesas correntes" -> "2.3"). Isso simplifica o melt.
rename_map = {}
for c in list(df.columns)[1:]:  # ignora "Estados"
    m = pat.match(str(c))
    if m:
        code = m.group("code").strip()
        rename_map[c] = code

# Aplica o renomeio mantendo "Estados" intacto
df_codes = df.rename(columns=rename_map)

# Transformação para formato longo (tidy):
#   - id_vars: colunas que permanecem fixas (Estados)
#   - var_name: coluna que receberá os nomes das variáveis (Codigo)
#   - value_name: coluna com os valores numéricos (Valor)
df_long = df_codes.melt(id_vars=["Estados"], var_name="Codigo", value_name="Valor")

# Enriquecimento com metadados do dicionário (Label, IDs e Nível hierárquico)
df_long["Label"] = df_long["Codigo"].map(lambda c: map_info.get(c, ("",None,None,None))[0])
df_long["ID"]    = df_long["Codigo"].map(lambda c: map_info.get(c, ("",None,None,None))[1])
df_long["ID_Pai"]= df_long["Codigo"].map(lambda c: map_info.get(c, ("",None,None,None))[2])
df_long["Nivel"] = df_long["Codigo"].map(lambda c: map_info.get(c, ("",None,None,None))[3])

# Reordena as colunas para uma leitura consistente
df_long = df_long[["Estados","ID","ID_Pai","Nivel","Codigo","Label","Valor"]]

# Escreve/atualiza a aba "Dados Tidy" no mesmo arquivo de saída
with pd.ExcelWriter(SAIDA, engine="openpyxl", mode="a", if_sheet_exists="replace") as ew:
    df_long.to_excel(ew, sheet_name="Dados Tidy", index=False)

print("Aba 'Dados Tidy' criada com dados por UF conforme dicionário.")
