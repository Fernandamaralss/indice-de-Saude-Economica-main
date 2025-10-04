from flask import render_template, request, jsonify, Flask, send_from_directory
import pandas as pd
import numpy as np
import unicodedata
from functools import lru_cache

app = Flask(__name__)

# ============================
# Config / Constantes
# ============================
ARQUIVO_ISE   = "Filtrados/ISE_resumo_estadual.xlsx"
ARQ_DESP_TIDY = "Filtrados/Desp-estado-analise.xlsx"
ARQ_REND_TIDY = "Filtrados/Rend-estado-analise.xlsx"
SHEET_HIER    = "Dados Tidy"

UF_MAP = {
    "acre":"AC","alagoas":"AL","amapa":"AP","amapá":"AP","amazonas":"AM","bahia":"BA","ceara":"CE","ceará":"CE",
    "distrito federal":"DF","espirito santo":"ES","espírito santo":"ES","goias":"GO","goiás":"GO","maranhao":"MA","maranhão":"MA",
    "mato grosso":"MT","mato grosso do sul":"MS","minas gerais":"MG","para":"PA","pará":"PA","paraiba":"PB","paraíba":"PB",
    "parana":"PR","paraná":"PR","pernambuco":"PE","piaui":"PI","piauí":"PI","rio de janeiro":"RJ","rio grande do norte":"RN",
    "rio grande do sul":"RS","rondonia":"RO","rondônia":"RO","roraima":"RR","santa catarina":"SC","sao paulo":"SP","são paulo":"SP",
    "sergipe":"SE","tocantins":"TO"
}

# ============================
# Utils
# ============================
def _norm(s):
    if s is None: return ""
    s = unicodedata.normalize("NFKD", str(s))
    return "".join(c for c in s if not unicodedata.combining(c)).strip().lower()

def _pick_col(df: pd.DataFrame, *cands):
    cols_norm = {_norm(c): c for c in df.columns}
    for c in cands:
        if c in df.columns: return c
    for c in cands:
        k = _norm(c)
        if k in cols_norm: return cols_norm[k]
    return None

def _to_num(v):
    if pd.isna(v): return np.nan
    s = str(v).strip()
    if not s or s in {"-", "—"}: return np.nan
    try: return float(s.replace(",", ""))             # EN: 1,234.56
    except: pass
    try: return float(s.replace(".", "").replace(",", "."))  # BR: 1.234,56
    except: return np.nan

def _pct(x, ref):
    if pd.isna(x) or pd.isna(ref) or ref == 0: return np.nan
    return (x / ref) * 100.0

def _classe(p):
    try: p = float(p)
    except: return "Sem dados"
    if pd.isna(p): return "Sem dados"
    if np.isclose(p, 100.0) or p > 100: return "Perigoso"
    if   0 <= p < 50:  return "Muito saudável"
    if  50 <= p < 70:  return "Saudável"
    if  70 <= p < 85:  return "Médio"
    if  85 <= p < 95:  return "Arriscado"
    if  95 <= p < 100: return "Problemático"
    return "Sem dados"

# ============================
# Loaders (com cache)
# ============================
@lru_cache(maxsize=1)
def load_df_ise() -> pd.DataFrame:
    xls = pd.ExcelFile(ARQUIJO:=ARQUIVO_ISE)  # evita reabrir depois
    # Escolhe aba: "Resumo" > contém "resumo" e ("ise" ou "estadual") > primeira
    sheet = next((nm for nm in xls.sheet_names if _norm(nm) == "resumo"), None)
    if sheet is None:
        sheet = next((nm for nm in xls.sheet_names
                      if "resumo" in _norm(nm) and ("ise" in _norm(nm) or "estadual" in _norm(nm))), xls.sheet_names[0])
    raw = pd.read_excel(ARQUIJO, sheet_name=sheet)

    c_estado = _pick_col(raw, "Estados", "Estado", "UF")
    if not c_estado:
        raise ValueError("Coluna de Estados/Estado/UF não encontrada no ISE_resumo_estadual.xlsx.")
    c_renda  = _pick_col(raw, "RendaTotal", "Renda Total")
    c_desp   = _pick_col(raw, "DespesaTotal", "Despesa Total")
    c_perc   = _pick_col(raw, "PercRendaGasto", "% Renda Gasta", "Perc Renda Gasta")
    c_class  = _pick_col(raw, "ClasseISE", "Classe ISE", "Classe")

    df = pd.DataFrame({
        "Estados":        raw[c_estado],
        "RendaTotal":     raw[c_renda]  if c_renda  else pd.NA,
        "DespesaTotal":   raw[c_desp]   if c_desp   else pd.NA,
        "PercRendaGasto": raw[c_perc]   if c_perc   else pd.NA,
        "ClasseISE":      raw[c_class]  if c_class  else None,
    })

    with pd.option_context("mode.use_inf_as_na", True):
        df["PercRendaGasto"] = pd.to_numeric(df["PercRendaGasto"], errors="coerce").clip(0, 100)
    df["PercRendaQueSobra"] = 100 - df["PercRendaGasto"]

    br = df.loc[df["Estados"].astype(str).str.fullmatch("Brasil", case=False, na=False)]
    renda_ref = float(br["RendaTotal"].iloc[0]) if not br.empty and pd.notna(br["RendaTotal"].iloc[0]) else np.nan
    desp_ref  = float(br["DespesaTotal"].iloc[0]) if not br.empty and pd.notna(br["DespesaTotal"].iloc[0]) else np.nan
    perc_ref  = float(br["PercRendaGasto"].iloc[0]) if not br.empty and pd.notna(br["PercRendaGasto"].iloc[0]) else np.nan

    df["Renda_vs_Brasil_%"] = df["RendaTotal"].apply(lambda v: _pct(v, renda_ref))
    df["Gasto_vs_Brasil_%"] = df["DespesaTotal"].apply(lambda v: _pct(v, desp_ref))
    df["Perc_vs_Brasil_%"]  = df["PercRendaGasto"].apply(lambda v: _pct(v, perc_ref))
    df["Estado_sigla"]      = df["Estados"].apply(lambda x: UF_MAP.get(_norm(x)))
    df["ClasseISE"]         = df["PercRendaGasto"].apply(_classe)

    if not br.empty:
        outros = df.loc[~df["Estados"].astype(str).str.fullmatch("Brasil", case=False, na=False)].copy()
        df = pd.concat([br, outros.sort_values("PercRendaGasto", ascending=False, na_position="last")], ignore_index=True)
    else:
        df = df.sort_values("PercRendaGasto", ascending=False, na_position="last").reset_index(drop=True)
    return df

def _load_hier_df(path_xlsx: str):
    xls = pd.ExcelFile(path_xlsx)
    target = next((nm for nm in xls.sheet_names if _norm(nm) == _norm(SHEET_HIER)), xls.sheet_names[0])
    raw = pd.read_excel(path_xlsx, sheet_name=target)

    c_estado = _pick_col(raw, "Estados", "Estado", "UF")
    c_codigo = _pick_col(raw, "Codigo", "Código", "Cod", "Code")
    c_label  = _pick_col(raw, "Label", "Descrição", "Descricao", "Item", "Título")
    c_val    = _pick_col(raw, "Valor", "Total", "Montante", "Quantia")
    c_nivel  = _pick_col(raw, "Nivel", "Nível")

    if not (c_estado and c_codigo and c_label and c_val):
        raise ValueError(f"{path_xlsx} (aba '{target}'): esperava colunas 'Estados', 'Codigo', 'Label', 'Valor'. Encontradas: {list(raw.columns)}")

    df = raw[[c_estado, c_codigo, c_label, c_val] + ([c_nivel] if c_nivel else [])].copy()
    df.columns = ["Estados", "Codigo", "Descricao", "Valor"] + (["Nivel"] if c_nivel else [])
    df["Codigo"]   = df["Codigo"].astype(str).str.strip()
    df["Descricao"]= df["Descricao"].astype(str).str.strip()
    df["Valor"]    = df["Valor"].apply(_to_num)
    df["Depth"]    = pd.to_numeric(df["Nivel"], errors="coerce") if "Nivel" in df.columns else df["Codigo"].str.count(r"\.") + 1
    df["UF_key"]   = df["Estados"].apply(lambda x: UF_MAP.get(_norm(x)))
    df["Estado_key"]= df["Estados"].apply(lambda x: _norm(x))
    return df

@lru_cache(maxsize=1)
def load_df_desp():
    return _load_hier_df(ARQ_DESP_TIDY)

@lru_cache(maxsize=1)
def load_df_rend():
    return _load_hier_df(ARQ_REND_TIDY)

# ============================
# Agregações
# ============================
def _agg_hier_por_estado(df, uf=None, estado=None, cat_depth=2, sub_depth=3):
    """
    Agrega SOMENTE folhas (códigos sem filhos) e devolve 3 níveis:
      categoria (cat_depth) -> subcategoria (sub_depth) -> componentes (sub_depth+1)
    Para Despesas use (3, 4)  => componentes no nível 5 (ex.: 2.1.2.3.1 Energia elétrica)
    Para Renda    use (2, 3)  => componentes no nível 4
    """
    uf = (uf or "").strip().upper()
    estado_key = _norm(estado or "")

    # 1) filtra estado/UF
    if uf:
        base = df.loc[df["UF_key"] == uf].copy()
    elif estado_key:
        base = df.loc[(df["Estado_key"] == estado_key) | (df["UF_key"] == UF_MAP.get(estado_key))].copy()
    else:
        return {"total": 0.0, "categorias": []}
    if base.empty:
        return {"total": 0.0, "categorias": []}

    # 2) identifica folhas
    base["Codigo"] = base["Codigo"].astype(str).str.strip()
    codes = base["Codigo"].dropna().astype(str).tolist()
    parent_set = set()
    for code in codes:
        parts = code.split(".")
        for i in range(1, len(parts)):
            parent_set.add(".".join(parts[:i]))
    base["is_leaf"] = ~base["Codigo"].isin(parent_set)
    leaves = base.loc[base["is_leaf"]].copy()
    if leaves.empty:
        return {"total": 0.0, "categorias": []}

    # 3) nomes por nível
    cat_names = (
        base.loc[base["Depth"] == cat_depth]
        .dropna(subset=["Codigo"]).drop_duplicates("Codigo")
        .set_index("Codigo")["Descricao"].to_dict()
    )
    sub_names = (
        base.loc[base["Depth"] == sub_depth]
        .dropna(subset=["Codigo"]).drop_duplicates("Codigo")
        .set_index("Codigo")["Descricao"].to_dict()
    )
    comp_depth = sub_depth + 1
    comp_names = (
        base.loc[base["Depth"] == comp_depth]
        .dropna(subset=["Codigo"]).drop_duplicates("Codigo")
        .set_index("Codigo")["Descricao"].to_dict()
    )

    def _prefix(code, n):
        parts = str(code).split(".")
        return ".".join(parts[:n]) if n > 0 else str(code)

    # 4) chaves de agregação
    leaves["cat_key"]  = leaves["Codigo"].apply(lambda c: _prefix(c, cat_depth))
    leaves["sub_key"]  = leaves["Codigo"].apply(lambda c: _prefix(c, sub_depth))
    leaves["comp_key"] = leaves["Codigo"].apply(lambda c: _prefix(c, comp_depth))

    # totais por nível
    cat_tot  = leaves.groupby("cat_key", dropna=False)["Valor"].sum(min_count=1).dropna().sort_values(ascending=False)
    sub_tot  = leaves.groupby(["cat_key", "sub_key"], dropna=False)["Valor"].sum(min_count=1).dropna()
    comp_tot = leaves.groupby(["sub_key", "comp_key"], dropna=False)["Valor"].sum(min_count=1).dropna()

    # 5) monta saída 3 níveis
    out_cats = []
    for cat_key, cat_val in cat_tot.items():
        # subcategorias da categoria
        try:
            sub_series = sub_tot.loc[cat_key]
        except KeyError:
            sub_series = pd.Series(dtype=float)
        subs_out = []
        if isinstance(sub_series, pd.Series):
            sub_series = sub_series.sort_values(ascending=False)
            for sub_key, sub_val in sub_series.items():
                # componentes da subcategoria
                try:
                    comp_series = comp_tot.loc[sub_key]
                except KeyError:
                    comp_series = pd.Series(dtype=float)
                comps_out = []
                if isinstance(comp_series, pd.Series):
                    comp_series = comp_series.sort_values(ascending=False)
                    for comp_key, comp_val in comp_series.items():
                        comps_out.append({
                            "nome": str(comp_names.get(comp_key, comp_key)),
                            "valor": float(comp_val),
                        })
                subs_out.append({
                    "subcategoria": str(sub_names.get(sub_key, sub_key)),
                    "valor": float(sub_val),
                    "subcategorias": comps_out,  # <-- terceiro nível
                })

        out_cats.append({
            "categoria": str(cat_names.get(cat_key, cat_key)),
            "valor": float(cat_val),
            "subcategorias": subs_out
        })

    total = float(leaves["Valor"].sum(skipna=True))
    return {"total": total, "categorias": out_cats}

def _tops_all_uf(df, cat_depth, sub_depth):
    out = {}
    for uf in sorted(u for u in df["UF_key"].dropna().unique()):
        agg = _agg_hier_por_estado(df, uf=uf, cat_depth=cat_depth, sub_depth=sub_depth)
        cats = agg.get("categorias") or []
        if not cats:
            out[uf] = {"cat": None, "cat_val": None, "sub": None, "sub_val": None}; continue
        topcat = max(cats, key=lambda c: c.get("valor") or 0)
        subs = topcat.get("subcategorias") or []
        topsub = max(subs, key=lambda s: s.get("valor") or 0) if subs else {"subcategoria": None, "valor": None}
        out[uf] = {"cat": topcat["categoria"], "cat_val": float(topcat["valor"]), "sub": topsub["subcategoria"], "sub_val": (float(topsub["valor"]) if topsub["valor"] is not None else None)}
    return out

# ============================
# Rotas
# ============================
@app.route("/")
def index():
    return render_template("index.html")

@app.route("/ise")
def ise_page():
    return render_template("ISE.html")

@app.route('/Filtrados/<path:filename>')
def serve_filtrados(filename):
    return send_from_directory('Filtrados', filename)

# ---------- APIs ISE ----------
@app.route("/ise/api/resumo")
def ise_resumo():
    df = load_df_ise()
    def _safe_top(col):
        s = pd.to_numeric(df[col], errors="coerce")
        if not s.notna().any(): return (None, None)
        row = df.loc[s.idxmax()]
        return (str(row["Estados"]), float(row[col]) if pd.notna(row[col]) else None)
    est_pct, val_pct = _safe_top("PercRendaGasto")
    est_ren, val_ren = _safe_top("RendaTotal")
    est_desp, val_desp = _safe_top("DespesaTotal")

    return jsonify({
        "maior_pct_estado": est_pct,
        "maior_pct_valor":  val_pct,
        "media_pct":        float(pd.to_numeric(df["PercRendaGasto"], errors="coerce").mean(skipna=True)),
        "maior_renda_estado": est_ren,
        "maior_renda_valor":  val_ren,
        "maior_desp_estado":  est_desp,
        "maior_desp_valor":   val_desp,
    })

@app.route("/ise/api/rows")
def ise_rows():
    df = load_df_ise()
    cols = ["Estados","Estado_sigla","RendaTotal","DespesaTotal","PercRendaGasto","PercRendaQueSobra","Renda_vs_Brasil_%","Gasto_vs_Brasil_%","Perc_vs_Brasil_%","ClasseISE"]
    for c in cols:
        if c not in df.columns: df[c] = pd.NA
    return jsonify(df[cols].where(pd.notna(df[cols]), None).to_dict(orient="records"))

@app.route("/ise/api/heatmap")
def ise_heatmap():
    df = load_df_ise()[["Estados","Estado_sigla","ClasseISE","PercRendaGasto","RendaTotal","DespesaTotal"]].copy()
    modo = request.args.get("mode", "classe")
    if   modo == "classe": df["valor"] = None
    elif modo in {"PercRendaGasto","RendaTotal","DespesaTotal"}: df = df.rename(columns={modo: "valor"})
    else: df["valor"] = None
    return jsonify(df[["Estados","Estado_sigla","ClasseISE","valor"]].where(pd.notna(df), None).to_dict(orient="records"))

@app.route("/ise/api/detalhes")
def ise_detalhes_por_estado():
    uf     = request.args.get("uf") or request.args.get("sigla")
    estado = request.args.get("estado") or request.args.get("nome")
    try:
        despesas = _agg_hier_por_estado(load_df_desp(), uf=uf, estado=estado, cat_depth=3, sub_depth=4)
    except Exception as e:
        despesas = {"total": None, "categorias": [], "erro": str(e)}
    try:
        renda = _agg_hier_por_estado(load_df_rend(), uf=uf, estado=estado, cat_depth=2, sub_depth=3)
    except Exception as e:
        renda = {"total": None, "categorias": [], "erro": str(e)}
    return jsonify({"ok": True, "uf": uf, "estado": estado, "despesas": despesas, "renda": renda})

@app.route("/ise/api/tops")
def ise_tops():
    only = (request.args.get("only") or "").strip().lower()
    resp = {}
    if only in ("", "despesa", "despesas"):
        resp["despesa"] = _tops_all_uf(load_df_desp(), 3, 4)
    if only in ("", "renda", "rendimentos"):
        resp["renda"]   = _tops_all_uf(load_df_rend(), 2, 3)
    return jsonify(resp)

# --- Calculadora ISE (Web) ---
from flask import render_template, request

def _to_float_br(s: str) -> float:
    """
    Converte entrada textual 'pt-BR' em float.
    Aceita '1.234,56', '1234,56', '1234.56' ou '1234'.
    Vazio ou inválido => 0.0
    """
    if s is None:
        return 0.0
    s = str(s).strip()
    if not s:
        return 0.0
    # remove separador de milhar e padroniza decimal para ponto
    s = s.replace(".", "").replace(",", ".")
    try:
        v = float(s)
        return v if v >= 0 else 0.0
    except ValueError:
        return 0.0

def _fmt_brl(v: float) -> str:
    """Formata número como BRL (pt-BR) simples, sem locale do SO."""
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

@app.route("/calculadora-web", methods=["GET", "POST"])
def calculadora_web():
    ctx = {
        "val": {},         # valores retornados ao form
        "res": None,       # resultados calculados
        "erros": [],       # mensagens de erro de validação
    }

    if request.method == "POST":
        campos = [
            "custo_moradia", "custo_alimentacao", "custo_imposto", "custo_saude",
            "custo_contas", "custo_roupas", "custo_educacao", "custo_transporte",
            "custo_dividas", "receita_media_bruta",
            "gasto_invest", "gasto_lazer", "gasto_tech", "gasto_luxo"
        ]
        # coleta e converte
        for k in campos:
            ctx["val"][k] = request.form.get(k, "").strip()

        # floats
        m  = _to_float_br(ctx["val"]["custo_moradia"])
        a  = _to_float_br(ctx["val"]["custo_alimentacao"])
        im = _to_float_br(ctx["val"]["custo_imposto"])
        s  = _to_float_br(ctx["val"]["custo_saude"])
        c  = _to_float_br(ctx["val"]["custo_contas"])
        r  = _to_float_br(ctx["val"]["custo_roupas"])
        e  = _to_float_br(ctx["val"]["custo_educacao"])
        t  = _to_float_br(ctx["val"]["custo_transporte"])
        d  = _to_float_br(ctx["val"]["custo_dividas"])

        receita = _to_float_br(ctx["val"]["receita_media_bruta"])

        inv = _to_float_br(ctx["val"]["gasto_invest"])
        laz = _to_float_br(ctx["val"]["gasto_lazer"])
        tec = _to_float_br(ctx["val"]["gasto_tech"])
        lux = _to_float_br(ctx["val"]["gasto_luxo"])

        # validações mínimas
        if receita <= 0:
            ctx["erros"].append("A Receita Média Bruta deve ser maior que zero.")

        # se sem erro, calcula
        if not ctx["erros"]:
            gasto_base = m + a + im + s + r + e + t + d + c
            pct_base_sobre_receita = (gasto_base * 100.0) / receita if receita else 0.0

            # classificação (mesma regra da CLI)
            if 0 <= pct_base_sobre_receita <= 20:
                classe = "Muito economicamente saudável"
            elif 20 < pct_base_sobre_receita <= 40:
                classe = "Economicamente saudável"
            elif 40 < pct_base_sobre_receita <= 60:
                classe = "Economicamente médio"
            elif 60 < pct_base_sobre_receita <= 80:
                classe = "Economicamente arriscado"
            elif 80 < pct_base_sobre_receita <= 100:
                classe = "Economicamente problemático"
            else:
                classe = "Economicamente perigoso"

            gasto_discr = inv + laz + tec + lux
            pct_discr_sobre_receita = (gasto_discr * 100.0) / receita if receita else 0.0
            liquido = receita - (gasto_base + gasto_discr)

            def pct(parte, total):
                return 0.0 if total == 0 else (parte * 100.0) / total

            # distribuição dentro do gasto base
            dist_base = {
                "Moradia": pct(m, gasto_base),
                "Alimentação": pct(a, gasto_base),
                "Impostos": pct(im, gasto_base),
                "Saúde": pct(s, gasto_base),
                "Educação": pct(e, gasto_base),
                "Contas (luz/água/internet)": pct(c, gasto_base),
                "Dívidas": pct(d, gasto_base),
                "Transporte": pct(t, gasto_base),
                "Roupas": pct(r, gasto_base),
            }

            # % de cada item básico sobre a receita
            def pr(x):  # percentual sobre a receita
                return (x * 100.0) / receita if receita else 0.0

            sobre_receita = {
                "Moradia": pr(m),
                "Alimentação": pr(a),
                "Impostos": pr(im),
                "Saúde": pr(s),
                "Educação": pr(e),
                "Contas": pr(c),
                "Dívidas": pr(d),
                "Transporte": pr(t),
                "Roupas": pr(r),
            }

            # alertas (mesmas regras)
            alertas = []
            rm = sobre_receita["Moradia"]
            if rm <= 20:
                alertas.append("✓ Moradia dentro do ideal (≤ 20% da renda).")
            elif rm <= 35:
                alertas.append("• Moradia aceitável (20%–35% da renda).")
            else:
                alertas.append("! Moradia preocupante (> 35% da renda).")

            rt = sobre_receita["Transporte"]
            if rt <= 10:
                alertas.append("✓ Transporte dentro do ideal (≤ 10% da renda).")
            elif rt < 20:
                alertas.append("• Transporte aceitável (10%–20% da renda).")
            else:
                alertas.append("! Transporte preocupante (≥ 20% da renda).")

            ral = sobre_receita["Alimentação"]
            if ral < 10:
                alertas.append("✓ Alimentação dentro do ideal (< 10% da renda).")
            elif ral <= 17:
                alertas.append("• Alimentação aceitável (10%–17% da renda).")
            else:
                alertas.append("! Alimentação preocupante (> 17% da renda).")

            rd = sobre_receita["Dívidas"]
            if rd > 10:
                alertas.append("! Dívidas acima de 10% da renda — atenção.")
            else:
                alertas.append("✓ Dívidas em patamar saudável (≤ 10% da renda).")

            ctx["res"] = {
                "gasto_base": gasto_base,
                "gasto_discr": gasto_discr,
                "receita": receita,
                "liquido": liquido,
                "pct_base_sobre_receita": pct_base_sobre_receita,
                "pct_discr_sobre_receita": pct_discr_sobre_receita,
                "classe": classe,
                "dist_base": dist_base,
                "sobre_receita": sobre_receita,
                "fmt": _fmt_brl,
                "alertas": alertas,
            }

    return render_template("calculadora_web.html", **ctx)

# ============================
# Main
# ============================
if __name__ == "__main__":
    app.run(debug=True)
