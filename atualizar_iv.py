"""
Gera iv.js (aba "Análise - IV Colaborador": inventário de colaborador desligado).

Uso:
    python atualizar_iv.py "C:\\caminho\\Analise - IV colaborador.xlsx" [--meses 3]

Entrada: a planilha "Analise - IV colaborador.xlsx" (tabela com Colaborador, FL, Cidade, Função,
Desligamento, Inventário, Pendências, Valores Pendentes, NFS...). Usa os últimos N meses de
desligamento que existem na planilha (padrão: 3).

Vão para o site apenas totais por mês, UF, cidade, função e nível de criticidade
(nenhum nome, e-mail ou linha individual de colaborador).
"""
import argparse, json, re
from datetime import datetime
from pathlib import Path
import numpy as np
import pandas as pd

RAIZ = Path(__file__).resolve().parent
MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro",
         "Outubro", "Novembro", "Dezembro"]
UFS = {"AC", "AL", "AP", "AM", "BA", "CE", "DF", "ES", "GO", "MA", "MT", "MS", "MG", "PA", "PB", "PR", "PE",
       "PI", "RJ", "RN", "RS", "RO", "RR", "SC", "SP", "SE", "TO"}
# Níveis de criticidade do valor pendente (por colaborador com pendência)
NIVEIS = [("Leves", "Até R$ 200,00", 200.0), ("Médias", "R$ 200,01 a R$ 800,00", 800.0),
          ("Graves", "Acima de R$ 800,00", float("inf"))]
COLUNAS = ["FL", "Cidade", "Função", "Desligamento", "Pendências", "Valores Pendentes"]


def ler(xlsx: Path) -> pd.DataFrame:
    folhas = pd.read_excel(xlsx, sheet_name=None, header=None)
    for folha in folhas.values():
        for linha in range(min(10, len(folha))):
            cab = folha.iloc[linha].astype(str).str.strip().tolist()
            if {"Colaborador", "Desligamento", "Valores Pendentes"} <= set(cab):
                break
        else:
            continue
        break
    else:
        raise SystemExit("Nenhuma aba com as colunas Colaborador, Desligamento e Valores Pendentes.")

    pos = {}
    for i, nome in enumerate(cab):
        pos.setdefault(nome, i)
    faltando = [c for c in COLUNAS if c not in pos]
    if faltando:
        raise SystemExit(f"Colunas ausentes na planilha: {faltando}")
    corpo = folha.iloc[linha + 1:]
    corpo = corpo[corpo.iloc[:, pos["Colaborador"]].notna()]
    df = pd.DataFrame({c: corpo.iloc[:, pos[c]].to_numpy() for c in COLUNAS})

    # Cidade é um PROCX pela filial (FL); sem valor salvo, usa a tabela FILIAL/CIDADE ao lado da base
    texto = folha.astype(str).apply(lambda c: c.str.strip().str.upper()).to_numpy()
    achado = np.argwhere(texto == "FILIAL")
    cidade = df["Cidade"].astype(str).str.strip()
    vazia = cidade.isin(["", "nan", "None", "Verificar"])
    if len(achado) and vazia.any():
        r, c = achado[0]
        aux = folha.iloc[r + 1:, [c, c + 1]].dropna()
        filiais = {str(k).split(".")[0]: str(v).strip() for k, v in aux.itertuples(index=False)}
        cidade[vazia] = df.loc[vazia, "FL"].astype(str).str.split(".").str[0].map(filiais)
    df["Cidade"] = cidade.fillna("NÃO INFORMADO").replace({"": "NÃO INFORMADO", "nan": "NÃO INFORMADO"})
    uf = df["Cidade"].str.extract(r"([A-Z]{2})\s*$", expand=False)
    df["UF"] = uf.where(uf.isin(UFS), "NI")

    df["Desligamento"] = pd.to_datetime(df["Desligamento"], errors="coerce")
    df = df.dropna(subset=["Desligamento"])
    df["Valor"] = pd.to_numeric(df["Valores Pendentes"], errors="coerce").fillna(0.0)
    df["Função"] = df["Função"].fillna("").astype(str).str.strip().replace("", "NÃO INFORMADO")
    df["Pend"] = df["Pendências"].astype(str).str.strip().str.lower().eq("sim")
    limites = [-np.inf] + [lim for _, _, lim in NIVEIS]
    df["Nível"] = pd.cut(df["Valor"], bins=limites, labels=[n for n, _, _ in NIVEIS]).astype(str)
    df["Mês"] = df["Desligamento"].dt.to_period("M")
    return df


def por(g: pd.DataFrame, col: str) -> dict:
    """{valor da coluna: [desligamentos, valor pendente]}"""
    agg = g.groupby(col).agg(n=("Valor", "size"), v=("Valor", "sum"))
    return {str(k): [int(n), round(float(v), 2)] for k, (n, v) in agg.iterrows()}


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("planilha", type=Path)
    ap.add_argument("--meses", type=int, default=3, help="quantos meses (os mais recentes) vão para o site")
    a = ap.parse_args()

    df = ler(a.planilha)
    meses = sorted(df["Mês"].unique())[-a.meses:]
    saida = []
    for m in meses:
        g = df[df["Mês"].eq(m)]
        p = g[g["Pend"]]
        saida.append({
            "k": str(m), "t": f"{MESES[m.month - 1]}", "a": m.year,
            "n": int(len(g)), "pend": int(len(p)), "valor": round(float(g["Valor"].sum()), 2),
            "uf": por(g, "UF"), "ufp": por(p, "UF"), "funcao": por(g, "Função"), "cidade": por(g, "Cidade"),
            "niveis": {n: [int((p["Nível"] == n).sum()), round(float(p.loc[p["Nível"] == n, "Valor"].sum()), 2)]
                       for n, _, _ in NIVEIS},
        })
    dados = {
        "meta": {"titulo": "Inventário de desligamento Zaaz Proxxima", "fonte": a.planilha.name,
                 "geradoEm": datetime.now().strftime("%d/%m/%Y %H:%M"),
                 "niveis": [{"k": n, "t": t} for n, t, _ in NIVEIS]},
        "meses": saida,
    }
    destino = RAIZ / "iv.js"
    destino.write_text("/* gerado automaticamente — não editar à mão (atualizar_iv.py) */\nwindow.DADOS_IV = "
                       + json.dumps(dados, ensure_ascii=False, separators=(",", ":")) + ";\n", encoding="utf-8")
    for x in saida:
        print(f"{x['t']}/{x['a']}: {x['n']} desligamentos · {x['pend']} com pendência · R$ {x['valor']:,.2f}")
    print(f"Gravado {destino.name}")


if __name__ == "__main__":
    main()
