"""
Grava um mês a partir dos relatórios "ANALÍTICO" (CSV) — APLICADOS ANALÍTICO e REQUISIÇÃO ANALÍTICO:
equipamentos.js (cartões, mapa, ranking), material.js (aplicado por tecnologia) e conversao.js (requisições).

Uso:
    python atualizar_analitico.py --regiao ne APLICADOS_NE.csv --regiao ss APLICADOS_SS.csv --regiao no APLICADOS_NO.csv
        --requisicoes REQUISICAO_NE.csv REQUISICAO_SS.csv REQUISITADOS_NORTE.csv
        --cidades EXTRATO1.xlsx [EXTRATO2.xlsx ...]

Regras:
  - Aplicados: só serializados de operação (contrato OP…); condição NOVO / REAPROVEITADO; categoria tecnológica
    da própria planilha; OBSOLETO aplicado fica à parte (não conta como novo nem reaproveitado).
  - Esses CSVs não têm a cidade: ela vem do N° de série em extratos SINAPSE do mesmo período (--cidades, com
    "Município" e "N° Serie"); sem a série, a cidade-sede do almoxarifado do projeto.
  - O relatório não traz retirados: o mês fica marcado com semRetirados (o painel mostra "sem dados").
  - Requisições: equipamentos entregues (quantidade_executada) por região, unidade "equipamentos";
    o relatório não tem número de documento nem devoluções (DM).
"""
import importlib.util, json, re, sys
from pathlib import Path
import pandas as pd

RAIZ = Path(__file__).resolve().parent
def _mod(nome, arq):
    spec = importlib.util.spec_from_file_location(nome, RAIZ / arq); m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m); return m
ae = _mod("ae", "atualizar_equipamentos.py"); am = _mod("am", "atualizar_material.py"); rm = _mod("rm", "atualizar_rmdm.py")
MESES_EXT = am.MESES_EXT
VAZIO = {"", "-", "NAN", "NONE"}

def ler_csv(f):
    return pd.read_csv(f, dtype=str, encoding="utf-8-sig", keep_default_na=False)

def cidades_por_serie(arquivos, mes):
    """N° de série -> (Município, Natureza), preferindo lançamentos do mês."""
    partes = []
    for f in arquivos:
        df, _ = ae.ler(f) if _tem_contrato(f) else (_ler_sem_contrato(f), "")
        if "Município" not in df or "N° Serie" not in df: continue
        x = df[["Município", "N° Serie", "Data Aplicação"] + (["Natureza"] if "Natureza" in df else [])].copy()
        x["ser"] = x["N° Serie"].astype(str).str.strip().str.upper()
        x = x[~x["ser"].isin(VAZIO) & x["Município"].astype(str).str.strip().ne("")]
        x["noMes"] = pd.to_datetime(x["Data Aplicação"], format="%d/%m/%Y", errors="coerce").dt.to_period("M").eq(mes)
        partes.append(x)
    t = pd.concat(partes, ignore_index=True).sort_values("noMes")           # do mês por último: vence no drop
    t = t.drop_duplicates("ser", keep="last").set_index("ser")
    return t["Município"].to_dict(), (t["Natureza"].fillna("").to_dict() if "Natureza" in t else {})

def _tem_contrato(f):
    topo = pd.read_excel(f, header=None, nrows=12, dtype=str)
    return any(str(v).strip() == "Contrato" for v in topo.iloc[:, 0])

def _ler_sem_contrato(f):   # extratos já filtrados (sem a coluna Contrato): cabeçalho na 3ª linha
    df = pd.read_excel(f, header=2, dtype=str); df.columns = [str(c).strip() for c in df.columns]; return df

def main(aplicados, requisicoes, cidades):
    cob = ae.carregar_js("cobertura.js")
    uf_de = ae.montar_uf_de(cob)
    # cidade-sede de cada almoxarifado (linha com menor distância até a sede)
    sede = {}
    for r in sorted(cob["rows"], key=lambda r: r["d"]):
        sede.setdefault(r["h"], (r["c"], r["uf"]))
    hubs = sorted(((rm.fold(h["nome"]), h["id"]) for h in cob["hubs"]), key=lambda x: -len(x[0]))
    def hub_do_projeto(p):
        p = rm.fold(p)
        for de, para in rm.APELIDOS.items(): p = re.sub(rf"\b{de}\b", para, p)
        return next((hid for nome, hid in hubs if re.search(rf"\b{re.escape(nome)}\b", p)), None)

    partes = []
    for reg, f in aplicados:
        d = ler_csv(f); d["reg"] = reg; partes.append(d)
        print(f"   {Path(f).name}: {len(d)} linhas ({reg})")
    a = pd.concat(partes, ignore_index=True)
    a = a[a["contrato"].str.upper().str.startswith("OP") & a["serializado"].eq("SERIALIZADO")].copy()
    a["dt"] = pd.to_datetime(a["baixa_protocolo_data"], errors="coerce")
    mes = a["dt"].dt.to_period("M").mode().iloc[0]
    chave, periodo = f"{mes.year}-{mes.month:02d}", f"{ae.MESES[mes.month - 1]}/{mes.year}"
    a["q"] = pd.to_numeric(a["quantidade"], errors="coerce").fillna(0)
    a["ser"] = a["numero_serie"].str.strip().str.upper()
    a["Cat"] = a["categoria_tecnologia"].replace("", "SEM INFORMACAO").map(lambda c: ae.ANTIGAS.get(c, c))
    a["T"] = a["condicao"].map({"NOVO": "NOVO", "REAPROVEITADO": "REAP"}).fillna("NOVO")
    a.loc[a["Cat"].eq("OBSOLETO"), "T"] = "OBS"

    mun, nat = cidades_por_serie(cidades, mes)
    a["Município"] = a["ser"].map(mun)
    a["Natureza"] = a["ser"].map(nat).replace("", None).fillna("SEM NATUREZA")
    achou = a["Município"].notna()
    sem = ~achou
    a.loc[sem, "Município"] = a.loc[sem, "projeto"].map(lambda p: (sede.get(hub_do_projeto(p)) or ("", ""))[0])
    print(f"   cidade pela série: {achou.mean():.1%} · pela sede do almoxarifado: {(sem & a['Município'].ne('')).mean():.1%}"
          f" · sem cidade: {a['Município'].eq('').mean():.1%}")
    a["UF"] = a.rename(columns={"projeto": "Projeto", "contrato": "Contrato"}).apply(uf_de, axis=1)
    a["k"] = a["Município"].map(ae.fold) + "|" + a["UF"].fillna("??")

    # ---- equipamentos.js (mesma estrutura do atualizar_equipamentos.py; t = 0: o relatório não traz retirados)
    cid = {}
    for k, g in a.groupby("k"):
        v = {"n": int(g.loc[g["T"] == "NOVO", "q"].sum()), "r": int(g.loc[g["T"] == "REAP", "q"].sum()), "t": 0,
             "o": int(g.loc[g["T"] == "OBS", "q"].sum()), "os": 0, "nat": {}, "cat": {}}
        for (nt, t), q in g[g["T"] != "OBS"].groupby(["Natureza", "T"])["q"].sum().items():
            v["nat"].setdefault(nt, [0, 0, 0])[0 if t == "NOVO" else 1] += int(q)
        for (ct, t), q in g[g["T"] != "OBS"].groupby(["Cat", "T"])["q"].sum().items():
            v["cat"].setdefault(ct, [0, 0, 0])[0 if t == "NOVO" else 1] += int(q)
        if not v["o"]: v.pop("o")
        cid[k] = v
    mapa = {f"{ae.fold(r['c'])}|{r['uf']}" for r in cob["rows"]}
    reg = lambda k: ae.regiao_uf(k.split("|")[-1])
    soma = lambda vs: {"cid": len(vs), "n": sum(v["n"] for v in vs), "r": sum(v["r"] for v in vs), "t": 0, "o": sum(v.get("o", 0) for v in vs)}
    def soma_cat(vs):
        out = {}
        for v in vs:
            for ct, x in v.get("cat", {}).items():
                o = out.setdefault(ct, [0, 0, 0]); o[0] += x[0]; o[1] += x[1]
        return out
    fora = {k: v for k, v in cid.items() if k not in mapa}
    tot = lambda t: int(a.loc[a["T"] == t, "q"].sum())
    eq = {"meta": {"periodo": periodo, "semRetirados": True,
                   "fonte": f"SINAPSE · APLICADOS ANALÍTICO ({a['dt'].min():%d/%m} a {a['dt'].max():%d/%m/%Y}) · {len(aplicados)} relatório(s)",
                   "tot": {"n": tot("NOVO"), "r": tot("REAP"), "t": 0, "o": tot("OBS")},
                   "fora": soma(list(fora.values())),
                   "foraReg": {g: soma([v for k, v in fora.items() if reg(k) == g]) for g in ("no", "ne", "ss")},
                   "foraCat": {g: soma_cat([v for k, v in fora.items() if reg(k) == g]) for g in ("no", "ne", "ss")},
                   "categorias": sorted(a.loc[a["T"] != "OBS", "Cat"].unique().tolist(), key=lambda c: (c in ("SEM INFORMACAO", "OBSOLETO"), c))},
          "c": {k: v for k, v in cid.items() if k in mapa}}
    ordem = ae.gravar_mes("equipamentos.js", "DADOS_EQUIPAMENTOS", chave, eq)

    # ---- material.js (aplicado por tecnologia; sem retirado neste relatório)
    a["regm"] = a["k"].map(reg)
    blocos = {}
    for g in ("ne", "ss", "no"):
        x = a[(a["regm"] == g) & (a["q"] > 0)]
        if x.empty: continue
        dd = {ct: ([0, 0, int(y["q"].sum())] if ct == "OBSOLETO" else
                   [int(y.loc[y["T"] == "NOVO", "q"].sum()), int(y.loc[y["T"] == "REAP", "q"].sum())]) for ct, y in x.groupby("Cat")}
        mods = {ct: [[n, int(q)] for n, q in y.groupby("descricao_material")["q"].sum().sort_values(ascending=False).items()] for ct, y in x.groupby("Cat")}
        blocos[g] = {"t": am.REG_T[g], "tipo": "aplicado", "cats": am.ordenar_cats(set(x["Cat"])),
                     "meses": [{"k": chave, "t": MESES_EXT[mes.month - 1], "d": dd}], "mod": {chave: mods}}
    mat = am.mesclar(blocos)

    # ---- requisições (conversao.js -> docsMes)
    docs = {}
    if requisicoes:
        r = pd.concat([ler_csv(f) for f in requisicoes], ignore_index=True)
        r = r[r["contrato"].str.upper().str.startswith("OP")]
        r["reg"] = r["base"].map(lambda b: "no" if "NORTE" in b.upper() else "ss" if "SUL" in b.upper() else "ne")
        r["q"] = pd.to_numeric(r["quantidade_executada"], errors="coerce").fillna(0)
        rd = pd.to_datetime(r["data_movimentacao_rmdm"], errors="coerce")
        docs = {g: {"RM": int(x["q"].sum())} for g, x in r.groupby("reg")}
        conv = ae.carregar_js("conversao.js")
        conv.setdefault("docsMes", {})[chave] = {"docs": docs, "meta": {
            "periodo": periodo, "de": f"{rd.min():%d/%m/%Y}", "ate": f"{rd.max():%d/%m/%Y}", "unidade": "equipamentos",
            "fonte": "SINAPSE · REQUISIÇÃO ANALÍTICO · equipamentos serializados entregues (sem documento nem DM)"}}
        (RAIZ / "conversao.js").write_text("/* gerado automaticamente — não editar à mão */\nwindow.DADOS_CONVERSAO = "
                                           + json.dumps(conv, ensure_ascii=False, separators=(",", ":")) + ";\n", encoding="utf-8")

    t = eq["meta"]["tot"]
    print(f"OK · {periodo}: {t['n']} novos, {t['r']} reaproveitados, {t['o']} obsoletos aplicados · requisitados {docs}")
    print(f"   meses em equipamentos.js: {', '.join(ordem)} · em material.js: {', '.join(mat['meta']['meses'])}")
    for g in ("ne", "ss", "no"):
        x = a[a["regm"] == g]
        print(f"   {am.REG_T[g]:<12} novos {int(x.loc[x['T']=='NOVO','q'].sum()):>5} · reaprov. {int(x.loc[x['T']=='REAP','q'].sum()):>5} · obsoletos {int(x.loc[x['T']=='OBS','q'].sum()):>4}")

if __name__ == "__main__":
    args = sys.argv[1:]; aplicados, requisicoes, cidades, modo = [], [], [], None
    i = 0
    while i < len(args):
        x = args[i]
        if x == "--regiao": aplicados.append((args[i + 1], args[i + 2])); i += 3; continue
        if x in ("--requisicoes", "--cidades"): modo = x; i += 1; continue
        (requisicoes if modo == "--requisicoes" else cidades).append(x); i += 1
    if not aplicados:
        sys.exit(__doc__)
    main(aplicados, requisicoes, cidades)
