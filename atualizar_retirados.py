"""
Grava em material.js o "Material retirado" de um mês a partir do relatório SINAPSE "RETIRADOS ANALÍTICO" (CSV),
um arquivo por região (a região vem do argumento, porque o CSV não traz cidade).

Uso:
    python atualizar_retirados.py --regiao ne RETIRADOS_NORDESTE.csv --regiao ss RETIRADOS_SUL.csv --regiao no RETIRADOS_NORTE.csv

Regras (as mesmas de setembro, que veio deste relatório e bate com o Power BI):
  - Todas as linhas do arquivo, inclusive INVENTARIO-CLIENTES (contrato 1001) no Sul/Sudeste.
  - Mês pela data de baixa do protocolo (baixa_protocolo_data); quantidade = quantidade_removida.
  - Tecnologia pela coluna categoria_tecnologia do próprio relatório (vazia = SEM INFORMACAO).
  - O mês gravado substitui só o mesmo mês dos blocos neRet/ssRet/noRet; os outros meses e os aplicados ficam.
Vão para o site apenas totais por região, tecnologia e modelo (nenhum dado de cliente).
"""
import importlib.util, sys
from pathlib import Path
import pandas as pd

RAIZ = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location("am", RAIZ / "atualizar_material.py")
am = importlib.util.module_from_spec(spec); spec.loader.exec_module(am)

def ler(csv):
    df = pd.read_csv(csv, encoding="utf-8-sig", dtype=str, sep=None, engine="python")
    df["q"] = pd.to_numeric(df["quantidade_removida"].str.replace(",", "."), errors="coerce").fillna(0)
    df["Cat"] = df["categoria_tecnologia"].fillna("SEM INFORMACAO").str.strip().replace("", "SEM INFORMACAO")
    df["mes"] = pd.to_datetime(df["baixa_protocolo_data"], errors="coerce").dt.to_period("M")
    return df

def main(pares):
    novos = {}
    for reg, csv in pares:
        df = ler(csv)
        mes = df["mes"].mode().iloc[0]
        fora = (df["mes"] != mes).sum()
        df = df[df["mes"] == mes]
        d = {ct: [0, 0, int(round(g["q"].sum()))] for ct, g in df.groupby("Cat")}
        mods = {ct: [[n, int(round(q))] for n, q in g.groupby("descricao_material")["q"].sum().sort_values(ascending=False).items() if round(q)]
                for ct, g in df.groupby("Cat")}
        k = str(mes)
        novos[reg + "Ret"] = {"t": am.REG_T[reg], "tipo": "retirado", "cats": am.ordenar_cats(set(d)),
                              "meses": [{"k": k, "t": am.MESES_EXT[mes.month - 1], "d": d}], "mod": {k: mods}}
        print(f"   {am.REG_T[reg]:<12} {k}: {sum(v[2] for v in d.values()):>6} retirados"
              + (f" ({fora} linha(s) de outro mês ignorada(s))" if fora else ""))
    saida = am.mesclar(novos)
    print(f"OK · material.js · meses no arquivo: {', '.join(saida['meta']['meses'])}")

if __name__ == "__main__":
    a, pares = sys.argv[1:], []
    while a[:1] == ["--regiao"] and len(a) >= 3:
        if a[1] not in am.REG_T: sys.exit(f"Região inválida: {a[1]} (use ne, ss ou no)")
        pares.append((a[1], a[2])); a = a[3:]
    if not pares or a:
        sys.exit("Uso: python atualizar_retirados.py --regiao ne NORDESTE.csv --regiao ss SUL.csv --regiao no NORTE.csv")
    main(pares)
