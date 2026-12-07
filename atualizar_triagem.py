"""
Grava em conversao.js (chave "triagem") a triagem dos equipamentos retirados, a partir do relatório
SINAPSE "CONVERSÃO ANALÍTICO" (CSV), um ou mais arquivos por região; cada mês dos arquivos substitui o mesmo mês.

Uso:
    python atualizar_triagem.py --regiao ne CONVERSAO_NORDESTE.csv --regiao ss CONVERSAO_SUL.csv --regiao no CONVERSAO_NORTE.csv

Regras:
  - Testado = equipamento retirado (material de origem "RET-") convertido pelo almoxarifado no mês (data_conversao).
  - Cada N° de série conta uma vez por mês, pelo destino final (última conversão do mês).
  - Destino pelo prefixo do material convertido: REAP (aprovado como reaproveitado; "REA-" conta como REAP),
    SUC (sucata/desuso), DET e DEF (defeito). Categoria de origem OBSOLETO vai à parte (OBS), como no cartão antigo.
  - Reaproveitado reprovado no reteste = material de origem "REAP-" convertido para SUC, DET ou DEF.
  - Almoxarifado pelo nome do projeto (ex.: CAMPINA-GRANDE-PB, OP-OSASCO, ALM-VARJOTA); sem almoxarifado
    no cadastro (ex.: OP-SANTA-RITA) entra só no total da região do arquivo.
  --bi: conta como o Power BI (toda conversão do mês, de qualquer origem, uma por linha; destino pela
    condicao_convertida: REAPROVEITADO, DESUSO, DEFEITO). Usado a partir de novembro/2026.
Vão para o site apenas totais por almoxarifado e tecnologia (nenhuma série ou nome de funcionário).
"""
import json, re, sys, unicodedata
from pathlib import Path
import pandas as pd

RAIZ = Path(__file__).resolve().parent
DEST = ["REAP", "SUC", "DET", "DEF", "OBS"]
REGS = ("ne", "ss", "no")
APELIDOS = {"sj rio do peixe": "sjrp", "sto ant platina": "sap", "ourofino": "ouro fino"}
fold = lambda x: re.sub(r"[^a-z0-9]+", " ", unicodedata.normalize("NFD", str(x)).encode("ascii", "ignore").decode().lower()).strip()
prefixo = lambda s: s.fillna("").str.upper().str.extract(r"^\s*([A-Z]+)\s*-")[0].fillna("NOVO")

def carregar_js(nome, var):
    p = RAIZ / nome
    if not p.exists(): return {}
    txt = p.read_text(encoding="utf-8"); return json.loads(txt[txt.index("=") + 1:].strip().rstrip(";"))

def mapa_hubs():
    hubs = {fold(h["nome"]): h["id"] for h in carregar_js("cobertura.js", "DADOS_COBERTURA")["hubs"]}
    def hub_de(projeto):
        p = re.sub(r"^(op inst vt|op|alm) ", "", fold(projeto))
        p = re.sub(r" (pb|rn|pe|ba|sp|pr|mg|ce|pa|pi|ma)$", "", p)
        return hubs.get(APELIDOS.get(p, p))
    return hub_de

def main(pares):
    hub_de = mapa_hubs()
    partes = []
    for reg, csv in pares:
        d = pd.read_csv(csv, encoding="utf-8-sig", dtype=str, sep=None, engine="python")
        d["reg"] = reg; partes.append(d)
    d = pd.concat(partes, ignore_index=True)
    d["dt"] = pd.to_datetime(d["data_conversao"], errors="coerce")
    d["mes"] = d["dt"].dt.strftime("%Y-%m")
    d["de"] = prefixo(d["descricao_material_original"])
    d["para"] = prefixo(d["descricao_material_convertido"]).replace({"REA": "REAP"})
    d["hub"] = d["projeto"].map(hub_de)
    d["cat"] = d["categoria_tecnologia_original"].fillna("SEM INFORMACAO").str.strip().replace("", "SEM INFORMACAO")
    sem_hub = sorted(d.loc[d["hub"].isna(), "projeto"].dropna().unique())

    tri = carregar_js("conversao.js", "DADOS_CONVERSAO")
    T = tri.setdefault("triagem", {"meses": {}})
    T["meta"] = {"destinos": DEST, "fonte": "SINAPSE · Conversão analítico · retirados (RET-) convertidos no almoxarifado, por N° de série"}
    for mes, m in d.groupby("mes"):
        if BI:   # regra do Power BI: toda conversão do mês (qualquer origem, cada linha), destino pela condição convertida
            r = m.copy()
            r["para"] = r["condicao_convertida"].str.strip().str.upper().map({"REAPROVEITADO": "REAP", "DESUSO": "SUC", "DEFEITO": "DET"})
        else:
            r = m[m["de"] == "RET"].sort_values("dt", kind="stable").drop_duplicates(["numero_serie_convertido"], keep="last").copy()
        r["dest"] = r["para"].where(r["cat"] != "OBSOLETO", "OBS")
        r = r[r["dest"].isin(DEST)]
        rr = m[(m["de"] == "REAP") & m["para"].isin(["SUC", "DET", "DEF"])].drop_duplicates("numero_serie_convertido", keep="last")
        out = {"ate": m["dt"].max().strftime("%d/%m/%Y"), "de": m["dt"].min().strftime("%d/%m/%Y"),
               "regs": sorted(m["reg"].unique()), "hubs": {}, "sem": {}}
        def bloco(x, y):
            return {"d": [int((x["dest"] == k).sum()) for k in DEST],
                    "c": {c: [int((g["dest"] == k).sum()) for k in DEST] for c, g in x.groupby("cat")},
                    "rr": int(len(y))}
        for h, x in r[r["hub"].notna()].groupby("hub"):
            out["hubs"][h] = bloco(x, rr[rr["hub"] == h])
        for h in rr.loc[rr["hub"].notna(), "hub"].unique():
            out["hubs"].setdefault(h, bloco(r.iloc[0:0], rr[rr["hub"] == h]))
        for g, x in r[r["hub"].isna()].groupby("reg"):
            out["sem"][g] = bloco(x, rr[rr["hub"].isna() & (rr["reg"] == g)])
        T["meses"][mes] = out
        tot = [sum(v["d"][i] for v in list(out["hubs"].values()) + list(out["sem"].values())) for i in range(len(DEST))]
        n = sum(tot)
        print(f"   {mes} ({out['de']} a {out['ate']}, regiões {', '.join(out['regs'])}): {n} testados · "
              + " · ".join(f"{k} {q}" for k, q in zip(DEST, tot)) + f" · {tot[0] / n:.1%} aprovados" if n else f"   {mes}: sem RET")
    T["meses"] = dict(sorted(T["meses"].items()))
    (RAIZ / "conversao.js").write_text("/* gerado automaticamente — não editar à mão */\nwindow.DADOS_CONVERSAO = "
                                       + json.dumps(tri, ensure_ascii=False, separators=(",", ":")) + ";\n", encoding="utf-8")
    if sem_hub: print("   Projetos sem almoxarifado no cadastro (só no total da região):", ", ".join(sem_hub))
    print(f"OK · conversao.js · triagem: {', '.join(T['meses'])}")

if __name__ == "__main__":
    a, pares = sys.argv[1:], []
    BI = "--bi" in a
    if BI: a.remove("--bi")
    while a[:1] == ["--regiao"] and len(a) >= 3:
        if a[1] not in REGS: sys.exit(f"Região inválida: {a[1]} (use ne, ss ou no)")
        pares.append((a[1], a[2])); a = a[3:]
    if not pares or a:
        sys.exit("Uso: python atualizar_triagem.py --regiao ne NORDESTE.csv --regiao ss SUL.csv --regiao no NORTE.csv")
    main(pares)
