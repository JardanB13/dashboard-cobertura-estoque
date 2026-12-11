"""
Gera cronograma.js (aba "Cronograma": contagem de estoque) a partir da planilha do cronograma.

Uso:
    python atualizar_cronograma.py "C:\\caminho\\Cronograma_contagem_de_estoque.xlsx"

A planilha precisa das colunas: Regional, Estoque, Data de início, Data de fim (uma linha por estoque).
"""
import json, sys
from datetime import datetime
from pathlib import Path
import pandas as pd

RAIZ = Path(__file__).resolve().parent
COLS = {"Regional": "r", "Estoque": "e", "Data de início": "i", "Data de fim": "f"}


def main(arq: str) -> None:
    df = pd.read_excel(arq, dtype={"Regional": str, "Estoque": str})
    df.columns = [str(c).strip() for c in df.columns]
    faltando = [c for c in COLS if c not in df.columns]
    if faltando:
        sys.exit(f"Colunas não encontradas: {', '.join(faltando)}")
    df = df[list(COLS)].dropna(subset=["Estoque"]).rename(columns=COLS)
    for c in ("i", "f"):
        df[c] = pd.to_datetime(df[c], dayfirst=True, errors="coerce").dt.strftime("%Y-%m-%d")
    df = df.dropna(subset=["i", "f"])
    df["r"] = df["r"].fillna("").str.strip().str.upper()
    df["e"] = df["e"].str.strip()
    itens = df.to_dict("records")
    dados = {"meta": {"fonte": Path(arq).name, "geradoEm": datetime.now().strftime("%d/%m/%Y %H:%M")}, "itens": itens}
    js = "/* gerado automaticamente — não editar à mão (atualizar_cronograma.py) */\nwindow.DADOS_CRONO = " + \
         json.dumps(dados, ensure_ascii=False, separators=(",", ":")) + ";\n"
    (RAIZ / "cronograma.js").write_text(js, encoding="utf-8")
    print(f"cronograma.js: {len(itens)} estoques, {df['i'].min()} a {df['f'].max()}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    main(sys.argv[1])
