"""
Atualiza os documentos de RM (requisição) e DM (devolução) do painel, por região, a partir do
relatório SINAPSE "SALDO DE SAÍDAS RM/DM - Analítico" (uma ou mais planilhas do mesmo mês).

Uso:
    python atualizar_rmdm.py RM-DM_NORDESTE.xlsx [RM-DM_SUL_NORTE.xlsx ...]

Regras:
  - Só operação: contrato começando com "OP" (OP01, OP02...). Ficam fora Redes (RD), ferramentas (FER),
    estrutura (100, 200...), inventário (1001), administrativo (AD) e expansão (EX).
  - Conta documentos distintos ("Nº. Documento") por tipo: "Requisição de Material" = RM,
    "Devolução de Material" = DM — todos os materiais, como no mês anterior.
  - Região pelo projeto: almoxarifado do mapa (cobertura.js) contido no nome do projeto; senão pela lista
    de projetos do Norte/Sul abaixo; o resto é Nordeste. Os projetos resolvidos pelo padrão são listados.
  - Grava em conversao.js, em "docsMes" -> "AAAA-MM": {docs (por região), meta}; os outros meses e o resto do arquivo não mudam.
"""
import json, re, sys, unicodedata
from pathlib import Path
import pandas as pd

RAIZ = Path(__file__).resolve().parent
MESES = "jan fev mar abr mai jun jul ago set out nov dez".split()
TIPO = {"requisicao de material": "RM", "devolucao de material": "DM"}
SS_UF, NO_UF = {"SP", "PR", "MG"}, {"AC", "AM", "AP", "PA", "RO", "RR", "TO", "CE", "PI", "MA"}
# projetos que não são almoxarifado no mapa (mesma lista de UF_PROJETO do atualizar_equipamentos.py)
NORTE = ["marituba", "abaetetuba", "tucurui", "cabanos", "chapadinha", "piripiri", "camocim", "guaraciaba", "ipueiras", "boa viagem", "boaviagem"]
SUL = ["santa rita", "pouso alegre"]
# grafias do SINAPSE -> nome do almoxarifado no mapa
APELIDOS = {"campgrand": "campina grande", "sjrpeixe": "sjrp", "sj rio do peixe": "sjrp", "stluzia": "santa luzia",
            "santacruz": "santa cruz", "ourofino": "ouro fino", "sto ant platina": "sap", "sto ant plat": "sap",
            "laranj paulista": "laranjal"}

fold = lambda x: re.sub(r"[^a-z0-9]+", " ", unicodedata.normalize("NFD", str(x)).encode("ascii", "ignore").decode().lower()).strip()

def carregar_js(nome):
    txt = (RAIZ / nome).read_text(encoding="utf-8")
    return json.loads(txt[txt.index("=") + 1:].strip().rstrip(";"))

def ler(xlsx):
    topo = pd.read_excel(xlsx, header=None, nrows=12, dtype=str)
    lin = next(i for i in range(len(topo)) if str(topo.iloc[i, 0]).strip() == "Contrato")
    df = pd.read_excel(xlsx, header=lin, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    return df

def main(arquivos):
    hubs = sorted(((fold(h["nome"]), h["uf"]) for h in carregar_js("cobertura.js")["hubs"]), key=lambda x: -len(x[0]))
    def regiao(projeto):
        p = fold(projeto)
        for de, para in APELIDOS.items(): p = re.sub(rf"\b{de}\b", para, p)
        for nome, uf in hubs:
            if re.search(rf"\b{re.escape(nome)}\b", p): return ("ss" if uf in SS_UF else "no" if uf in NO_UF else "ne"), True
        if any(n in p for n in NORTE): return "no", True
        if any(n in p for n in SUL): return "ss", True
        return "ne", False

    partes = []
    for xlsx in arquivos:
        df = ler(xlsx)
        df = df[df["Contrato"].astype(str).str.strip().str.upper().str.startswith("OP")].copy()   # só operação
        df["tm"] = df["Tipo Movimento"].map(lambda t: TIPO.get(fold(t)))
        df = df[df["tm"].notna() & df["Nº. Documento"].notna()]
        df["dt"] = pd.to_datetime(df["data Movimentação"], format="%d/%m/%Y", errors="coerce")
        partes.append(df)
        print(f"   {Path(xlsx).name}: {len(df)} linhas de operação, {df['dt'].min():%d/%m} a {df['dt'].max():%d/%m}")
    df = pd.concat(partes, ignore_index=True)
    rg = {p: regiao(p) for p in df["Projeto"].dropna().unique()}
    df["reg"] = df["Projeto"].map(lambda p: rg.get(p, ("ne", False))[0])
    padrao = sorted(p for p, (_, ok) in rg.items() if not ok)
    if padrao: print("   projetos sem almoxarifado no nome (contados no Nordeste):", ", ".join(padrao))

    docs = {g: {k: int(x.loc[x["tm"] == k, "Nº. Documento"].nunique()) for k in ("RM", "DM")} for g, x in df.groupby("reg")}
    mes = df["dt"].dropna().dt.to_period("M").mode().iloc[0]
    conv_txt = (RAIZ / "conversao.js").read_text(encoding="utf-8")
    conv = json.loads(conv_txt[conv_txt.index("=") + 1:].strip().rstrip(";"))
    meta = {"periodo": f"{MESES[mes.month - 1]}/{mes.year}", "de": f"{df['dt'].min():%d/%m/%Y}", "ate": f"{df['dt'].max():%d/%m/%Y}",
            "unidade": "documentos", "fonte": "SINAPSE · Saldo de saídas RM/DM (analítico) · só contratos de operação"}
    conv.setdefault("docsMes", {})[f"{mes.year}-{mes.month:02d}"] = {"docs": docs, "meta": meta}
    conv.pop("docs", None); conv.pop("docsMeta", None)
    (RAIZ / "conversao.js").write_text("/* gerado automaticamente — não editar à mão */\nwindow.DADOS_CONVERSAO = "
                                       + json.dumps(conv, ensure_ascii=False, separators=(",", ":")) + ";\n", encoding="utf-8")
    print(f"OK · {meta['periodo']} ({meta['de']} a {meta['ate']}):",
          {g: docs[g] for g in ("ne", "ss", "no") if g in docs})

if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit("Uso: python atualizar_rmdm.py RM-DM.xlsx [RM-DM2.xlsx ...]")
    main(sys.argv[1:])
