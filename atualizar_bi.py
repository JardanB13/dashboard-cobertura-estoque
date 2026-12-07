"""
Deixa o painel com os mesmos números do Power BI, a partir dos relatórios ANALÍTICO exportados do BI
(APLICADOS ANALÍTICO e RETIRADOS ANALÍTICO, CSV, um arquivo por região; vários meses por arquivo).

Uso:
    python atualizar_bi.py --aplicados ne Aplicado3M-Nordeste.csv --aplicados ss APLICADOS_SSL3.csv --aplicados no APLICADOS_NORTE.csv
                           --retirados ne RETIRADOS_NORDESTE.csv --retirados ss RETIRADOS_SSL3.csv
                           [--corte ne=2026-11-09 --corte ss=2026-11-04 --corte no=2026-11-04]

Filtros (iguais aos do BI): todas as linhas do arquivo (o BI já vem só com serializados; nos retirados entra
INVENTARIO-CLIENTES), mês pela data de baixa do protocolo, quantidade (aplicados) / quantidade_removida (retirados),
tecnologia pela coluna categoria_tecnologia; condição NOVO / REAPROVEITADO; OBSOLETO aplicado fica à parte.

Cada mês que o arquivo do BI cobre SUBSTITUI o mesmo mês do painel (região e tipo do arquivo), exceto o mês de um
--corte: nele o painel já tem os dados a partir da data do corte (planilha SINAPSE enviada antes), então entram
só as linhas do BI ANTERIORES ao corte, somadas ao que já está (junção, sem contar o mesmo dia duas vezes).

Grava:
  - material.js: gráficos de material aplicado e retirado (região × tecnologia × modelo).
  - equipamentos.js: os cartões da visão geral (Aplicados, Novos, Reaproveitados, Retirados e categorias) passam a
    bater com o BI. O BI não traz a cidade, então o mapa e os filtros por almoxarifado continuam com o detalhe por
    cidade do SINAPSE, e a diferença para o BI entra no grupo "fora do mapa" da região (campo ajusteBI no meta).
Vão para o site apenas totais (nenhum dado de cliente).
"""
import importlib.util, json, sys
from pathlib import Path
import pandas as pd

RAIZ = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location("am", RAIZ / "atualizar_material.py")
am = importlib.util.module_from_spec(spec); spec.loader.exec_module(am)
REGS = ("ne", "ss", "no")
N_UF = {"AC", "AM", "AP", "PA", "RO", "RR", "TO", "CE", "PI", "MA"}
reg_da_chave = lambda k: "ss" if k.split("|")[-1] in ("SP", "PR", "MG") else "no" if k.split("|")[-1] in N_UF else "ne"


def ler(reg, tipo, csv):
    d = pd.read_csv(csv, dtype=str, encoding="utf-8-sig", keep_default_na=False)
    col = "quantidade" if tipo == "apl" else "quantidade_removida"
    d["q"] = pd.to_numeric(d[col].str.replace(",", "."), errors="coerce").fillna(0)
    d["dt"] = pd.to_datetime(d["baixa_protocolo_data"], errors="coerce")
    d = d.dropna(subset=["dt"])
    d["mes"] = d["dt"].dt.to_period("M").astype(str)
    d["Cat"] = d["categoria_tecnologia"].str.strip().replace("", "SEM INFORMACAO")
    if tipo == "apl":
        d["T"] = d["condicao"].map({"NOVO": "NOVO", "REAPROVEITADO": "REAP"}).fillna("NOVO")
        d.loc[d["Cat"] == "OBSOLETO", "T"] = "OBS"
    else:
        d["T"] = "RET"
    d["reg"], d["tipo"] = reg, tipo
    return d[["reg", "tipo", "mes", "dt", "Cat", "T", "q", "descricao_material"]]


def carregar_js(nome, var):
    t = (RAIZ / nome).read_text(encoding="utf-8")
    return json.loads(t[t.index("=") + 1:].strip().rstrip(";"))


def gravar_js(nome, var, dados, cab):
    (RAIZ / nome).write_text(f"/* {cab} */\nwindow.{var} = " + json.dumps(dados, ensure_ascii=False, separators=(",", ":")) + ";\n",
                             encoding="utf-8")


def main(aplicados, retirados, cortes):
    bi = pd.concat([ler(r, "apl", f) for r, f in aplicados] + [ler(r, "ret", f) for r, f in retirados], ignore_index=True)
    corte = {r: pd.Timestamp(d) for r, d in cortes.items()}
    mes_corte = {r: str(d.to_period("M")) for r, d in corte.items()}
    # linhas que valem: mês inteiro, ou só antes do corte no mês do corte
    fora_corte = pd.Series(False, index=bi.index)
    for r, d in corte.items():
        fora_corte |= bi["reg"].eq(r) & bi["mes"].eq(mes_corte[r]) & (bi["dt"] >= d)
    bi = bi[~fora_corte]
    cobre = {(r, t, m) for r, t, m in bi[["reg", "tipo", "mes"]].drop_duplicates().itertuples(index=False)}
    junta = lambda r, m: mes_corte.get(r) == m          # mês de junção (soma ao que já existe)

    # ---------------- material.js ----------------
    mat = carregar_js("material.js", "DADOS_MATERIAL"); mat.pop("meta", None)
    for (r, tipo, m), g in bi.groupby(["reg", "tipo", "mes"]):
        k = r if tipo == "apl" else r + "Ret"
        bloco = mat.setdefault(k, {"t": am.REG_T[r], "tipo": "aplicado" if tipo == "apl" else "retirado", "cats": [], "meses": [], "mod": {}})
        mm = next((x for x in bloco["meses"] if x["k"] == m), None)
        if mm is None:
            mm = {"k": m, "t": am.MESES_EXT[int(m[5:]) - 1], "d": {}}; bloco["meses"].append(mm)
        if not junta(r, m):
            mm["d"] = {}; bloco["mod"][m] = {}
        mm.pop("semRetirados", None)
        for ct, gc in g.groupby("Cat"):
            if tipo == "ret" or ct == "OBSOLETO":
                v = mm["d"].setdefault(ct, [0, 0, 0])
                if len(v) < 3: v += [0] * (3 - len(v))
                v[2] += int(round(gc["q"].sum()))
            else:
                v = mm["d"].setdefault(ct, [0, 0])
                v[0] += int(round(gc.loc[gc["T"] == "NOVO", "q"].sum())); v[1] += int(round(gc.loc[gc["T"] == "REAP", "q"].sum()))
            mods = dict((n, q) for n, q in bloco["mod"].setdefault(m, {}).get(ct, []))
            for n, q in gc.groupby("descricao_material")["q"].sum().items():
                mods[n] = mods.get(n, 0) + int(round(q))
            bloco["mod"][m][ct] = [[n, q] for n, q in sorted(mods.items(), key=lambda x: -x[1]) if q]
        bloco["meses"].sort(key=lambda x: x["k"])
        bloco["cats"] = am.ordenar_cats({c for x in bloco["meses"] for c in x["d"]})
    meses = sorted({(x["k"], x["t"]) for b in mat.values() for x in b["meses"]})
    mat = {"meta": {"meses": [t for _, t in meses], "chaves": [k for k, _ in meses],
                    "fonte": "Power BI · APLICADOS/RETIRADOS ANALÍTICO (+ SINAPSE na junção de novembro) · só serializados"},
           **{k: mat[k] for k in ("ne", "ss", "no", "neRet", "ssRet", "noRet") if k in mat}}
    gravar_js("material.js", "DADOS_MATERIAL", mat, "gerado automaticamente — não editar à mão")

    # ---------------- equipamentos.js (totais da visão geral) ----------------
    eq = carregar_js("equipamentos.js", "DADOS_EQUIPAMENTOS")
    for m, M in eq["meses"].items():
        meta = M["meta"]
        atual = {r: {"n": 0, "r": 0, "t": 0, "o": 0, "cat": {}} for r in REGS}
        def soma(r, v, cat):
            a = atual[r]
            for c in "nrto": a[c] += v.get(c, 0)
            for ct, x in (cat or {}).items():
                y = a["cat"].setdefault(ct, [0, 0, 0])
                for j in range(3): y[j] += x[j]
        for k, v in M["c"].items(): soma(reg_da_chave(k), v, v.get("cat"))
        for r in REGS: soma(r, meta.get("foraReg", {}).get(r, {}), meta.get("foraCat", {}).get(r, {}))
        alvo = json.loads(json.dumps(atual))
        for r in REGS:
            for tipo, campos in (("apl", "nro"), ("ret", "t")):
                if (r, tipo, m) not in cobre:
                    continue
                g = bi[(bi["reg"] == r) & (bi["tipo"] == tipo) & (bi["mes"] == m)]
                a = alvo[r]
                if not junta(r, m):                       # mês inteiro do BI: zera o que veio de outra fonte
                    for c in campos: a[c] = 0
                    for y in a["cat"].values():
                        if tipo == "apl": y[0] = y[1] = 0
                        else: y[2] = 0
                for (ct, t), q in g.groupby(["Cat", "T"])["q"].sum().items():
                    q = int(round(q))
                    if t == "OBS": a["o"] += q; continue
                    j = {"NOVO": 0, "REAP": 1, "RET": 2}[t]
                    a["nrt"[j]] += q; a["cat"].setdefault(ct, [0, 0, 0])[j] += q
        # mês sem retirados no SINAPSE (outubro): o Norte usa o RETIRADOS ANALÍTICO que já está no material.js
        if meta.get("semRetirados") and not meta.get("retBI"):   # retBI: já somados numa rodada anterior
            for r in REGS:
                if (r, "ret", m) in cobre: continue
                mm = next((x for x in mat.get(r + "Ret", {}).get("meses", []) if x["k"] == m), None)
                if not mm: continue
                for ct, v in mm["d"].items():
                    alvo[r]["t"] += v[2]; alvo[r]["cat"].setdefault(ct, [0, 0, 0])[2] += v[2]
        aj = {}
        for r in REGS:
            d = {c: alvo[r][c] - atual[r][c] for c in "nrto"}
            dc = {ct: [alvo[r]["cat"].get(ct, [0, 0, 0])[j] - atual[r]["cat"].get(ct, [0, 0, 0])[j] for j in range(3)]
                  for ct in set(alvo[r]["cat"]) | set(atual[r]["cat"])}
            dc = {ct: v for ct, v in dc.items() if any(v)}
            if not any(d.values()) and not dc: continue
            aj[r] = {**d, "cat": dc}
            fr = meta.setdefault("foraReg", {}).setdefault(r, {"cid": 0, "n": 0, "r": 0, "t": 0, "o": 0})
            fo = meta.setdefault("fora", {"cid": 0, "n": 0, "r": 0, "t": 0, "o": 0})
            for c in "nrto": fr[c] = fr.get(c, 0) + d[c]; fo[c] = fo.get(c, 0) + d[c]
            fc = meta.setdefault("foraCat", {}).setdefault(r, {})
            for ct, v in dc.items():
                y = fc.setdefault(ct, [0, 0, 0])
                for j in range(3): y[j] += v[j]
            if ct_novas := [ct for ct in dc if ct not in meta.get("categorias", [])]:
                meta["categorias"] = sorted(set(meta.get("categorias", [])) | set(ct_novas), key=lambda c: (c in ("SEM INFORMACAO", "OBSOLETO"), c))
        if not aj: continue
        meta["tot"] = {c: sum(alvo[r][c] for r in REGS) for c in "nrto"}
        if meta.get("semRetirados") and meta["tot"]["t"]:
            meta["retBI"] = True                         # visão geral com os retirados reais do BI; filtros seguem estimados
        meta["ajusteBI"] = aj
        if "Power BI" not in meta.get("fonte", ""):
            meta["fonte"] = meta.get("fonte", "") + " · totais conforme Power BI (ANALÍTICO)"
        print(f"{m}: " + " | ".join(f"{am.REG_T[r]} apl {alvo[r]['n'] + alvo[r]['r']:,} (novo {alvo[r]['n']:,}, reap {alvo[r]['r']:,}, obs {alvo[r]['o']:,}) ret {alvo[r]['t']:,}"
                                     for r in REGS if any(alvo[r][c] for c in 'nrto')).replace(",", "."))
    gravar_js("equipamentos.js", "DADOS_EQUIPAMENTOS", eq, "gerado automaticamente — não editar à mão")


if __name__ == "__main__":
    a, apl, ret, cortes = sys.argv[1:], [], [], {}
    while a:
        if a[0] in ("--aplicados", "--retirados") and len(a) >= 3 and a[1] in REGS:
            (apl if a[0] == "--aplicados" else ret).append((a[1], a[2])); a = a[3:]
        elif a[0] == "--corte" and len(a) >= 2 and "=" in a[1]:
            r, d = a[1].split("=", 1); cortes[r] = d; a = a[2:]
        else:
            sys.exit(__doc__)
    if not apl and not ret: sys.exit(__doc__)
    main(apl, ret, cortes)
