"""
atualizar_barcellos.py
=======================
Lê a planilha Resumo_Barcellos.xlsx (abas "Saidas" e "Entradas") e gera os
arquivos de dados do dashboard da Casa de Carne Barcellos.

Uso:
    python atualizar_barcellos.py

Requer (instale uma vez):
    pip install pandas openpyxl gitpython

Planilha esperada (Resumo_Barcellos.xlsx), abas "Saidas" e "Entradas", com
as colunas:
    Periodo, data_ent, entrada, produto, descricao_produto, cfop,
    quantidade, valor_liq, base_icms, aliq_icms, valor_icms, cst_icms,
    ncm_produto, base_pis, aliq_pis, valor_pis, base_cofins, aliq_cofins,
    valor_cofins, cst_pis, cst_cofins

Diferente do dashboard da Polo e Polo (farmácia), este script NÃO aplica
nenhuma regra de PIS/Cofins monofásico nem tabela de NCM de medicamentos -
a Barcellos é uma casa de carne, então todo produto usa o regime fiscal
normal informado na própria planilha.
"""

# ── CONFIGURAÇÃO ──────────────────────────────────────────────────────────────
PLANILHA    = "Resumo_Barcellos.xlsx"   # planilha atualizada
GIT_PUSH    = True                      # False = só gera os dados, sem git push
COMMIT_MSG  = "auto: atualiza dados Barcellos"
GIT_BRANCH  = "main"                    # branch que o Vercel publica
# ─────────────────────────────────────────────────────────────────────────────

import json
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import pandas as pd

print("Lendo planilha...")
df_s = pd.read_excel(PLANILHA, sheet_name="Saidas")
df_e = pd.read_excel(PLANILHA, sheet_name="Entradas")

# ── NORMALIZAÇÃO ──────────────────────────────────────────────────────────────
for df in (df_s, df_e):
    df["data_ent"] = pd.to_datetime(df["data_ent"])
    df["Periodo"] = pd.to_datetime(df["Periodo"]).dt.to_period("M").astype(str)
    # NCM tem sempre 8 dígitos. Se a coluna foi lançada/lida como número no Excel
    # (comum quando a coluna não está formatada como Texto), o zero à esquerda dos
    # capítulos 01-09 (carnes = capítulo 02) se perde - reconstituímos aqui para
    # não quebrar o cruzamento com a tabela oficial da Reforma Tributária.
    df["ncm_produto"] = (
        df["ncm_produto"].astype(str).str.strip()
        .str.replace(r"\.0$", "", regex=True)
        .str.zfill(8)
    )
    df["produto"] = df["produto"].astype(str).str.strip()

# ── HELPERS ───────────────────────────────────────────────────────────────────

def dominant(grp, col):
    """Valor dominante (maior soma de valor_liq) de uma coluna."""
    agg = grp.groupby(col)["valor_liq"].sum()
    return str(agg.idxmax()) if not agg.empty else ""

def fmt_cst(val, width=2):
    try:
        return str(int(float(val))).zfill(width)
    except Exception:
        return str(val).strip()

def fmt_date(ts):
    return ts.strftime("%Y-%m-%d") if pd.notna(ts) else ""

def build_prods(df):
    """Lista de produtos agrupados por produto+cfop (totais - o navegador agrega
    a série diária em tempo real a partir de DETAIL_S/DETAIL_E, o que já respeita
    os filtros de período/CFOP/NCM aplicados no dashboard)."""
    prods_out = []
    for (prod_id, cfop_val), grp in df.groupby(["produto", "cfop"]):
        liq = round(float(grp["valor_liq"].sum()), 2)
        qty = round(float(grp["quantidade"].sum()), 2)
        base_icms = round(float(grp["base_icms"].sum()), 2)
        icms = round(float(grp["valor_icms"].sum()), 2)
        base_pis = round(float(grp["base_pis"].sum()), 2)
        val_pis = round(float(grp["valor_pis"].sum()), 2)
        base_cofins = round(float(grp["base_cofins"].sum()), 2)
        val_cofins = round(float(grp["valor_cofins"].sum()), 2)
        aliq_icms = float(dominant(grp, "aliq_icms") or 0)
        _pis_nz = grp[grp["aliq_pis"] > 0]
        aliq_pis = float(_pis_nz["aliq_pis"].mode()[0]) if not _pis_nz.empty else float(dominant(grp, "aliq_pis") or 0)
        _cof_nz = grp[grp["aliq_cofins"] > 0]
        aliq_cofins = float(_cof_nz["aliq_cofins"].mode()[0]) if not _cof_nz.empty else float(dominant(grp, "aliq_cofins") or 0)
        cfop = int(float(cfop_val or 0))
        ncm = str(grp["ncm_produto"].mode()[0]) if not grp["ncm_produto"].empty else ""
        cod = str(grp["produto"].iloc[0])
        nome = str(grp["descricao_produto"].iloc[0]) if "descricao_produto" in grp.columns else str(prod_id)

        prods_out.append({
            "p": nome, "cod": cod, "ncm": ncm, "cfop": cfop,
            "liq": liq, "qty": qty,
            "base_icms": base_icms, "icms": icms, "aliq_icms": aliq_icms,
            "cst_icms": fmt_cst(dominant(grp, "cst_icms"), 3),
            "base_pis": base_pis, "val_pis": val_pis, "aliq_pis": aliq_pis,
            "cst_pis": fmt_cst(dominant(grp, "cst_pis"), 2),
            "base_cofins": base_cofins, "val_cofins": val_cofins, "aliq_cofins": aliq_cofins,
            "cst_cofins": fmt_cst(dominant(grp, "cst_cofins"), 2),
        })
    prods_out.sort(key=lambda x: -x["liq"])
    return prods_out

def build_detail(df):
    """Tabela única de detalhamento: usada tanto na visão comercial quanto na fiscal (ICMS e PIS/Cofins)."""
    rows = []
    for _, r in df.iterrows():
        rows.append([
            fmt_date(r["data_ent"]), str(r["entrada"]), str(r["produto"]),
            str(r["descricao_produto"]), int(r["cfop"]), str(r["ncm_produto"]),
            round(float(r["quantidade"] or 0), 2), round(float(r["valor_liq"] or 0), 2),
            round(float(r["base_icms"] or 0), 2), round(float(r["aliq_icms"] or 0), 2),
            round(float(r["valor_icms"] or 0), 2), fmt_cst(r["cst_icms"], 3),
            round(float(r["base_pis"] or 0), 2), round(float(r["aliq_pis"] or 0), 2),
            round(float(r["valor_pis"] or 0), 2), fmt_cst(r["cst_pis"], 2),
            round(float(r["base_cofins"] or 0), 2), round(float(r["aliq_cofins"] or 0), 2),
            round(float(r["valor_cofins"] or 0), 2), fmt_cst(r["cst_cofins"], 2),
        ])
    return rows

def build_seq_vendas(df):
    """Detecta quebras de sequência no número do documento das vendas."""
    col = "num_doc" if "num_doc" in df.columns else ("entrada" if "entrada" in df.columns else None)
    if col is None:
        return None
    by_num = {}
    for _, r in df.iterrows():
        try:
            n = int(float(r[col]))
        except (TypeError, ValueError):
            continue
        d = r["data_ent"]
        if pd.isna(d):
            continue
        if n not in by_num or d < by_num[n][0]:
            by_num[n] = (d, str(r["Periodo"]))
    if not by_num:
        return None
    nums = sorted(by_num.keys())
    gaps = []
    for i in range(1, len(nums)):
        prev, curr = nums[i - 1], nums[i]
        if curr - prev > 1:
            prev_date, _ = by_num[prev]
            curr_date, curr_period = by_num[curr]
            gaps.append({
                "start": prev + 1, "end": curr - 1, "count": curr - prev - 1,
                "prev_doc": prev, "prev_date": fmt_date(prev_date),
                "next_doc": curr, "next_date": fmt_date(curr_date),
                "period": curr_period,
            })
    by_period = {}
    for n, (_, p) in by_num.items():
        by_period.setdefault(p, {"nums": []})["nums"].append(n)
    for p, bp in by_period.items():
        pnums = sorted(bp["nums"])
        pgaps = [g for g in gaps if g["period"] == p]
        by_period[p] = {
            "total_docs": len(pnums), "min": pnums[0], "max": pnums[-1],
            "expected_total": pnums[-1] - pnums[0] + 1,
            "missing_total": sum(g["count"] for g in pgaps),
        }
    return {
        "total_docs": len(nums), "min": nums[0], "max": nums[-1],
        "expected_total": nums[-1] - nums[0] + 1,
        "missing_total": sum(g["count"] for g in gaps),
        "gaps": gaps, "by_period": by_period,
    }

def build_conferencia(df):
    """Confere consistência interna: mesmo NCM não deveria ter mais de uma
    combinação de CST/alíquota ICMS e PIS/Cofins ao longo das vendas. Como a
    Barcellos não tem uma tabela de regras fiscais oficial por NCM (isso é
    algo específico de medicamentos), a conferência aqui é feita comparando
    os próprios lançamentos entre si - útil para achar erros de digitação ou
    de classificação fiscal."""
    by_ncm = defaultdict(lambda: {"nome": "", "combos": defaultdict(lambda: {"qtd": 0, "valor": 0.0})})
    for _, r in df.iterrows():
        ncm = str(r["ncm_produto"]).strip()
        if not ncm or ncm == "nan":
            continue
        combo = (
            fmt_cst(r["cst_icms"], 3), round(float(r["aliq_icms"] or 0), 2),
            fmt_cst(r["cst_pis"], 2), round(float(r["aliq_pis"] or 0), 2),
            fmt_cst(r["cst_cofins"], 2), round(float(r["aliq_cofins"] or 0), 2),
        )
        entry = by_ncm[ncm]
        if not entry["nome"]:
            entry["nome"] = str(r["descricao_produto"])
        c = entry["combos"][combo]
        c["qtd"] += 1
        c["valor"] += float(r["valor_liq"] or 0)

    inconsistencias = []
    for ncm, data in by_ncm.items():
        if len(data["combos"]) > 1:
            combos_out = []
            for combo, stats in data["combos"].items():
                combos_out.append({
                    "cst_icms": combo[0], "aliq_icms": combo[1],
                    "cst_pis": combo[2], "aliq_pis": combo[3],
                    "cst_cofins": combo[4], "aliq_cofins": combo[5],
                    "qtd": stats["qtd"], "valor": round(stats["valor"], 2),
                })
            combos_out.sort(key=lambda x: -x["valor"])
            inconsistencias.append({"ncm": ncm, "nome": data["nome"], "combos": combos_out})
    inconsistencias.sort(key=lambda x: -sum(c["valor"] for c in x["combos"]))
    return inconsistencias

# ── PROCESSAR SAÍDAS ───────────────────────────────────────────────────────────
# (listas de filtro - período, CFOP, alíquota, NCM - e a série diária dos
# gráficos são derivadas no navegador a partir de DETAIL_S/DETAIL_E, então já
# respeitam qualquer combinação de filtros aplicada no dashboard)
print("Processando saidas...")
PRODS = build_prods(df_s)
DETAIL_S = build_detail(df_s)
SEQ_VENDAS = build_seq_vendas(df_s)
CONF_S = build_conferencia(df_s)
if SEQ_VENDAS is None:
    print("Aviso: colunas 'num_doc'/'entrada' nao encontradas na aba Saidas - sequencia ficara vazia")
else:
    print(f"Sequencia de notas: {SEQ_VENDAS['total_docs']} documentos, {len(SEQ_VENDAS['gaps'])} quebra(s), {SEQ_VENDAS['missing_total']} faltante(s)")

# ── PROCESSAR ENTRADAS ─────────────────────────────────────────────────────────
print("Processando entradas...")
PRODS_E = build_prods(df_e)
DETAIL_E = build_detail(df_e)

# ── RESUMO POR PERIODO (vendas/compras/ICMS/PIS/COFINS a recolher) ────────────
print("Calculando resumo por periodo...")
periods_all = sorted(set(list(df_s["Periodo"].unique()) + list(df_e["Periodo"].unique())))
mes_map = {"01": "Jan", "02": "Fev", "03": "Mar", "04": "Abr", "05": "Mai", "06": "Jun",
           "07": "Jul", "08": "Ago", "09": "Set", "10": "Out", "11": "Nov", "12": "Dez"}
by_period = {}
for p in periods_all:
    ds = df_s[df_s["Periodo"] == p]
    de = df_e[df_e["Periodo"] == p]
    icms_deb, icms_cred = float(ds["valor_icms"].sum()), float(de["valor_icms"].sum())
    pis_deb, pis_cred = float(ds["valor_pis"].sum()), float(de["valor_pis"].sum())
    cof_deb, cof_cred = float(ds["valor_cofins"].sum()), float(de["valor_cofins"].sum())
    vendas, compras = float(ds["valor_liq"].sum()), float(de["valor_liq"].sum())
    by_period[p] = {
        "vendas": round(vendas, 2), "compras": round(compras, 2),
        "margem": round(vendas - compras, 2),
        "icms_debito": round(icms_deb, 2), "icms_credito": round(icms_cred, 2),
        "icms_a_recolher": round(max(0, icms_deb - icms_cred), 2),
        "pis_debito": round(pis_deb, 2), "pis_credito": round(pis_cred, 2),
        "pis_a_recolher": round(max(0, pis_deb - pis_cred), 2),
        "cofins_debito": round(cof_deb, 2), "cofins_credito": round(cof_cred, 2),
        "cofins_a_recolher": round(max(0, cof_deb - cof_cred), 2),
    }
labels_periods = [mes_map.get(p.split("-")[1], p) for p in periods_all]
totais_keys = ["vendas", "compras", "margem", "icms_debito", "icms_credito", "icms_a_recolher",
               "pis_debito", "pis_credito", "pis_a_recolher",
               "cofins_debito", "cofins_credito", "cofins_a_recolher"]
totais = {k: round(sum(by_period[p].get(k, 0) for p in periods_all), 2) for k in totais_keys}

RESUMO_DATA = {
    "periods": periods_all, "labels": labels_periods,
    "all": totais, "by_period": by_period,
    "generated_at": datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
}

# ── SERIALIZAR ────────────────────────────────────────────────────────────────
def j(obj):
    return json.dumps(obj, ensure_ascii=False, separators=(",", ":"))

DADOS_DIR = Path("dados")
DADOS_DIR.mkdir(exist_ok=True)

print("Gravando dados/dashboard_dados.js...")
# DETAIL_S / DETAIL_E - cada linha:
# [data, doc, produto, descricao, cfop, ncm, qty, valor_liq,
#  base_icms, aliq_icms, valor_icms, cst_icms,
#  base_pis, aliq_pis, valor_pis, cst_pis,
#  base_cofins, aliq_cofins, valor_cofins, cst_cofins]
data_lines = [
    "// Dashboard Casa de Carne Barcellos - dados separados",
    "// Gerado automaticamente pelo atualizar_barcellos.py. Nao edite manualmente.",
    "// Usa 'var' (nao 'const') de proposito: assim as variaveis viram propriedades",
    "// de window e ficam acessiveis para o restante do dashboard (index.html).",
    "",
    f"var PRODS={j(PRODS)};",
    f"var DETAIL_S={j(DETAIL_S)};",
    "",
    f"var PRODS_E={j(PRODS_E)};",
    f"var DETAIL_E={j(DETAIL_E)};",
    "",
    f"var SEQ_VENDAS={j(SEQ_VENDAS)};",
    f"var CONF_S={j(CONF_S)};",
    "",
]
(DADOS_DIR / "dashboard_dados.js").write_text("\n".join(data_lines) + "\n", encoding="utf-8")

print("Gravando dados/resumo_dados.js...")
resumo_js = "// Resumo leve - gerado automaticamente pelo atualizar_barcellos.py\n"
resumo_js += "var RESUMO_DATA=" + j(RESUMO_DATA) + ";\n"
(DADOS_DIR / "resumo_dados.js").write_text(resumo_js, encoding="utf-8")

print("Dados salvos em dados/dashboard_dados.js e dados/resumo_dados.js")

# ── GIT PUSH ──────────────────────────────────────────────────────────────────
if GIT_PUSH:
    try:
        import git
        repo = git.Repo(".")
        add_files = ["dados/dashboard_dados.js", "dados/resumo_dados.js"]
        repo.index.add(add_files)
        try:
            repo.index.commit(COMMIT_MSG)
        except Exception as cex:
            print(f"Commit nao criado ou sem alteracoes: {cex}")
        origin = repo.remote(name="origin")
        push_info = origin.push(f"HEAD:{GIT_BRANCH}")
        push_error = any(info.flags & info.ERROR for info in push_info)
        if push_error:
            print(f"Aviso no push - confira se os dados chegaram na branch '{GIT_BRANCH}' do GitHub.")
        else:
            print(f"Push realizado com sucesso para a branch '{GIT_BRANCH}'!")
    except ImportError:
        print("gitpython nao instalado. Instale com: pip install gitpython")
        print("Rode manualmente: git add dados/dashboard_dados.js dados/resumo_dados.js && git commit -m 'atualiza dados' && git push")
    except Exception as ex:
        print(f"Erro no git push: {ex}")
        print("Rode manualmente: git add dados/dashboard_dados.js dados/resumo_dados.js && git commit -m 'atualiza dados' && git push")

print("\nConcluido!")
