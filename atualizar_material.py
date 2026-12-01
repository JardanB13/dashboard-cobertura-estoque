"""
Gera material.js (gráficos "Material aplicado" e "Material retirado", por região e tecnologia)
a partir dos mesmos relatórios SINAPSE de Materiais Aplicados/Retirados do atualizar_equipamentos.py.

Uso:
    python atualizar_material.py planilha1.xlsx [planilha2.xlsx ...] --categorias DE_PARA.xlsx

Regras (iguais às do atualizar_equipamentos.py, para os totais baterem com os cartões):
  - Só projetos de operação ("OP-") e só itens com N° de Série.
  - Região pela UF da cidade (Norte = estados do Norte + CE, PI, MA; Sul/Sudeste = SP, PR, MG; resto = Nordeste).
  - Aplicado: "REAP-" = reaproveitado, sem prefixo = novo; aparelho OBSOLETO aplicado vai à parte (3ª posição).
  - Retirado: "RET-", pela quantidade removida.
  - Categoria tecnológica pela planilha DE PARA (código, depois nome); sem regra = SEM INFORMACAO.
  - Um mês por planilha de dados (mês mais frequente nas datas de aplicação); com várias meses, um por coluna.
Vão para o site apenas totais por região, tecnologia e modelo (nenhum dado de cliente).
"""
import importlib.util, json, sys
from pathlib import Path
import pandas as pd

RAIZ = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location("ae", RAIZ / "atualizar_equipamentos.py")
ae = importlib.util.module_from_spec(spec); spec.loader.exec_module(ae)

MESES_EXT = "Janeiro Fevereiro Março Abril Maio Junho Julho Agosto Setembro Outubro Novembro Dezembro".split()
# ordem de empilhamento (de baixo para cima)
ORDEM = ["OBSOLETO", "SEM INFORMACAO", "CHIP MOVEL", "RADIO", "ROTEADOR WIFI 5", "ROTEADOR WIFI 6", "ONU", "ONT WIFI 5", "ONT WIFI 6"]
REG_T = {"ne": "Nordeste", "ss": "Sul/Sudeste", "no": "Norte"}

def ordenar_cats(cats):
    return [c for c in ORDEM if c in cats] + sorted(set(cats) - set(ORDEM))

def mesclar(novos):
    """Junta blocos {ne: {t, tipo, cats, meses: [{k, t, d}], mod: {k: ...}}, ...} ao material.js existente:
    o mês (k = "AAAA-MM") que vier em `novos` substitui o mesmo mês do arquivo; os outros meses ficam."""
    js = RAIZ / "material.js"; tudo = {}
    if js.exists():
        txt = js.read_text(encoding="utf-8"); tudo = json.loads(txt[txt.index("=") + 1:].strip().rstrip(";"))
    tudo.pop("meta", None)
    for k, b in novos.items():
        if k == "meta": continue
        alvo = tudo.setdefault(k, {"t": b["t"], "tipo": b["tipo"], "cats": [], "meses": [], "mod": {}})
        ks = {m["k"] for m in b["meses"]}
        alvo["meses"] = sorted([m for m in alvo["meses"] if m["k"] not in ks] + b["meses"], key=lambda m: m["k"])
        alvo["mod"] = {**{m: v for m, v in alvo.get("mod", {}).items() if m not in ks}, **b.get("mod", {})}
        alvo["cats"] = ordenar_cats(set(alvo["cats"]) | set(b["cats"]))
    meses = sorted({(m["k"], m["t"]) for b in tudo.values() for m in b["meses"]})
    saida = {"meta": {"meses": [t for _, t in meses], "chaves": [k for k, _ in meses],
                      "fonte": "SINAPSE · Materiais Aplicados/Retirados · só operação, só serializados"},
             **{k: tudo[k] for k in ("ne", "ss", "no", "neRet", "ssRet", "noRet") if k in tudo}}
    js.write_text("/* gerado automaticamente — não editar à mão */\nwindow.DADOS_MATERIAL = "
                  + json.dumps(saida, ensure_ascii=False, separators=(",", ":")) + ";\n", encoding="utf-8")
    return saida

def main(arquivos, cat_xlsx):
    ref = ae.ler_categorias(cat_xlsx)
    uf_de = ae.montar_uf_de(ae.carregar_js("cobertura.js"))
    partes = []
    for xlsx in arquivos:
        df, _ = ae.ler(xlsx)
        df = df[df["Projeto"].astype(str).str.upper().str.startswith("OP-")].copy()
        df = df[~df["N° Serie"].astype(str).str.strip().isin(["-", "", "nan"])].copy()
        df["reg"] = df.apply(uf_de, axis=1).map(lambda uf: ae.regiao_uf(uf) if isinstance(uf, str) else "ne")
        partes.append(df)
    df = pd.concat(partes, ignore_index=True)
    for c in ["Qtde. Aplic.", "Qtde. Remov."]:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    df["T"] = df["Material"].astype(str).str.extract(r"^(REAP|RET)-")[0].fillna("NOVO")
    df["Cat"] = [ae.categoria_por_nome(m, ref, c) for m, c in zip(df["Material"], df["Cód. Material"])]
    df["mes"] = pd.to_datetime(df["Data Aplicação"], format="%d/%m/%Y", errors="coerce").dt.to_period("M")
    mes_mais = df["mes"].mode().iloc[0]
    df["mes"] = df["mes"].fillna(mes_mais)
    meses = sorted(df["mes"].unique())
    # mês com poucas linhas (sobra de outro período) não vira coluna: entra no mês principal
    principais = [m for m in meses if (df["mes"] == m).sum() >= 0.05 * len(df)]
    df.loc[~df["mes"].isin(principais), "mes"] = mes_mais

    apl = df[df["T"].isin(["NOVO", "REAP"])].copy(); apl["q"] = apl["Qtde. Aplic."]
    ret = df[df["T"] == "RET"].copy(); ret["q"] = ret["Qtde. Remov."]

    def bloco(x, reg, tipo):
        x = x[(x["reg"] == reg) & (x["q"] > 0)]
        if x.empty: return None
        cats = ordenar_cats(set(x["Cat"]))
        col = []
        for m in principais:
            xm = x[x["mes"] == m]; d = {}
            for ct, g in xm.groupby("Cat"):
                if tipo == "retirado" or ct == "OBSOLETO": d[ct] = [0, 0, int(g["q"].sum())]
                else: d[ct] = [int(g.loc[g["T"] == "NOVO", "q"].sum()), int(g.loc[g["T"] == "REAP", "q"].sum())]
            mods = {ct: [[n, int(q)] for n, q in g.groupby("Material")["q"].sum().sort_values(ascending=False).items()]
                    for ct, g in xm.groupby("Cat")}
            col.append({"k": str(m), "t": MESES_EXT[m.month - 1], "d": d, "mods": mods})
        return {"t": REG_T[reg], "tipo": tipo, "cats": cats,
                "meses": [{k: v for k, v in c.items() if k != "mods"} for c in col],
                "mod": {c["k"]: c["mods"] for c in col}}

    saida = {"meta": {"meses": [MESES_EXT[m.month - 1] for m in principais], "periodo": f"{MESES_EXT[mes_mais.month - 1]} {mes_mais.year}",
                      "fonte": "SINAPSE · Materiais Aplicados/Retirados · só operação, só serializados"}}
    for reg in ("ne", "ss", "no"):
        for tipo, x, k in (("aplicado", apl, reg), ("retirado", ret, reg + "Ret")):
            b = bloco(x, reg, tipo)
            if b: saida[k] = b
    novos = saida
    saida = mesclar(novos)
    print(f"OK · {novos['meta']['periodo']} gravado · meses no arquivo: {', '.join(saida['meta']['meses'])}")
    for k, b in novos.items():
        if k == "meta": continue
        tot = sum(sum(v) for m in b["meses"] for v in m["d"].values())
        print(f"   {b['tipo']:<9} {b['t']:<12} {tot:>6}  " + ", ".join(f"{c} {sum(sum(v) for m in b['meses'] for cc, v in m['d'].items() if cc == c)}" for c in reversed(b["cats"])))

if __name__ == "__main__":
    args, cat = sys.argv[1:], None
    if "--categorias" in args:
        i = args.index("--categorias"); cat = args[i + 1]; args = args[:i] + args[i + 2:]
    if not args or not cat:
        sys.exit("Uso: python atualizar_material.py planilha1.xlsx [planilha2.xlsx ...] --categorias DE_PARA.xlsx")
    main(args, cat)
