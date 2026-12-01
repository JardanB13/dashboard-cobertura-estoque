"""
Gera conversao.js (painel "Triagem dos retirados") rastreando cada equipamento pelo N° de Série.

Uso (pares movimentação + aplicados/retirados do mesmo mês, uma ou mais operações):
    python atualizar_conversao.py MOV_NORDESTE.xlsx APLIC_NORDESTE.xlsx [MOV_SUL.xlsx APLIC_SUL.xlsx ...] [--categorias CATEGORIAS.xlsx]

Entradas (SINAPSE):
  1. Conferência / movimentação de materiais: "Cod.Compl." (N° de Série), "Tipo Movimento"
     (RM = entrega ao técnico, DM = devolução, CM = conversão), "Entrada", "Saída".
  2. Materiais Aplicados/Retirados (completo), só projetos de operação ("OP-").

Saída por almoxarifado (coluna "Projeto"):
  hubs   = RET convertidos no mês, pelo destino final de cada série (última conversão, por data+hora):
           [REAP, SUC, DET, DEF] (+ OBS com --categorias)
  status = cada RET convertido em REAP no mês: [instalado, com o técnico, no almoxarifado]
  ret    = cada equipamento RETIRADO no mês (pela série), situação no fim do mês:
           [REAP, SUC, DET, DEF, estornado, devolvido aguardando triagem, não devolvido]
           (só conta conversão feita depois da data da retirada)
Vão para o site apenas totais por almoxarifado (nenhuma série, cliente ou técnico).
"""
import json, re, sys, unicodedata
from datetime import datetime
from pathlib import Path
import pandas as pd

RAIZ = Path(__file__).resolve().parent
MESES = "jan fev mar abr mai jun jul ago set out nov dez".split()
DESTINOS = ["REAP", "SUC", "DET", "DEF"]
STATUS = ["instalado", "tecnico", "almox"]
RET_K = ["REAP", "SUC", "DET", "DEF", "estorno", "aguardando", "naodev"]
APELIDOS = {"sj rio do peixe": "sjrp", "inst vt picui": "picui", "sto ant platina": "sap", "sto ant": "sap",
            "ourofino": "ouro fino", "laranj paulista": "laranjal"}

fold = lambda x: re.sub(r"[^a-z0-9]+", " ", unicodedata.normalize("NFD", str(x)).encode("ascii", "ignore").decode().lower()).strip()
num = lambda s: pd.to_numeric(s.astype(str).str.replace(".", "", regex=False).str.replace(",", ".", regex=False), errors="coerce").fillna(0)
serie = lambda s: s.astype(str).str.strip().str.upper()
VAZIO = {"-", "NAN", ""}

def hora(s):
    """'Hora Criação' -> timedelta. Aceita '9:05:00', '09:05', '1900-01-01 09:05:00' e fração do dia do Excel
    (0.378...). Comparar como texto ordenava '10:00' antes de '9:00'; vazio/inválido vira NaT."""
    txt = s.astype(str).str.strip()
    hms = txt.str.extract(r"(\d{1,2}):(\d{2})(?::(\d{2}))?")
    td = pd.to_timedelta(pd.to_numeric(hms[0], errors="coerce") * 3600 + pd.to_numeric(hms[1], errors="coerce") * 60
                         + pd.to_numeric(hms[2], errors="coerce").fillna(0), unit="s")
    frac = pd.to_numeric(txt, errors="coerce")
    return td.where(td.notna(), pd.to_timedelta(frac.where((frac >= 0) & (frac < 1)), unit="D"))

def depois(t, t_ref, tem_hora, ref_tem_hora, estrito=True):
    """t aconteceu depois de t_ref? Com hora nos dois, compara data+hora; sem hora, só a data (mesmo dia conta)."""
    if pd.isna(t) or pd.isna(t_ref): return False
    if tem_hora and ref_tem_hora: return t > t_ref if estrito else t >= t_ref
    return t.normalize() >= t_ref.normalize()

def carregar_js(nome):
    txt = (RAIZ / nome).read_text(encoding="utf-8")
    return json.loads(txt[txt.index("=") + 1:].strip().rstrip(";"))

def ler(xlsx):
    topo = pd.read_excel(xlsx, header=None, nrows=12)
    lin = next(i for i in range(len(topo)) if str(topo.iloc[i, 0]).strip() == "Contrato")
    df = pd.read_excel(xlsx, header=lin, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    return df

def processar(mov_xlsx, apl_xlsx, hub_de, hub_cid):
    m = ler(mov_xlsx)
    tipo = m["Tipo Movimento"].fillna("").str.strip()   # documentos RM/DM (todos os materiais)
    docs = {k: int(m.loc[tipo.eq(k), "Nº. Doc"].dropna().nunique()) for k in ("RM", "DM")}
    m["ser"] = serie(m["Cod.Compl."]); m = m[~m["ser"].isin(VAZIO)].copy()
    m["E"], m["S"] = num(m["Entrada"]), num(m["Saída"])
    m["tm"] = m["Tipo Movimento"].fillna("").str.strip()
    m["tp"] = m["Descrição Material"].str.extract(r"^\s*([A-Z]+)\s*-")[0].fillna("NOVO")
    m["dt"] = pd.to_datetime(m["Data Movimento"], format="%d/%m/%Y", errors="coerce")
    m["h"] = hora(m["Hora Criação"]) if "Hora Criação" in m.columns else pd.NaT
    m["ts"] = m["dt"] + m["h"].fillna(pd.Timedelta(0)); m["temH"] = m["h"].notna()

    a = ler(apl_xlsx)
    a = a[a["Projeto"].astype(str).str.upper().str.startswith("OP-")].copy()   # só operações
    a["ser"] = serie(a["N° Serie"]); a = a[~a["ser"].isin(VAZIO)].copy()
    a["dt"] = pd.to_datetime(a["Data Aplicação"], format="%d/%m/%Y", errors="coerce")
    inst = a[pd.to_numeric(a["Qtde. Aplic."], errors="coerce").fillna(0) > 0].groupby("ser")["dt"].max()
    retir = a[a["Material"].astype(str).str.startswith("RET-")].sort_values("dt").drop_duplicates("ser", keep="last")

    # eventos de conversão (um por documento CM e série): de -> para
    cm = m[m["tm"] == "CM"]
    sai = cm[cm["S"] > 0].groupby(["Nº. Doc", "ser"]).agg(de=("tp", "first"), dt=("dt", "min"), proj=("Projeto", "first"),
                                                          hora=("h", "min"), mat=("Descrição Material", "first"),
                                                          cmat=("Cod.Mat.", "first"))
    ent = cm[cm["E"] > 0].groupby(["Nº. Doc", "ser"]).agg(para=("tp", "first"))
    ev = sai.join(ent, how="left").reset_index().sort_values(["dt", "hora", "Nº. Doc"])
    ev["para"] = ev["para"].fillna("OUTRO")
    ev["ts"] = ev["dt"] + ev["hora"].fillna(pd.Timedelta(0)); ev["temH"] = ev["hora"].notna()

    # última entrega ao técnico (RM) por série, com data+hora quando houver
    rm = m[m["tm"] == "RM"].sort_values("ts").groupby("ser")[["ts", "temH"]].last()
    dm_all = m[m["tm"] == "DM"][["ser", "dt", "ts", "temH"]]

    # 1) RET convertidos no mês: uma linha por série, a última conversão (destino final)
    cv = ev[ev["de"] == "RET"].drop_duplicates("ser", keep="last").copy()
    cv["hub"] = cv["proj"].map(hub_de)
    def st_reap(r):
        s, d = r["ser"], r["dt"]
        # aplicação no cliente: o relatório de aplicados só tem a data, então a do mesmo dia da conversão conta
        # (converter de manhã e instalar à tarde é o fluxo normal; com ">" esses casos virariam "almox")
        if s in inst and pd.notna(inst[s]) and pd.notna(d) and inst[s] >= d: return "instalado"
        if s in rm.index:
            t_rm, h_rm = rm.at[s, "ts"], rm.at[s, "temH"]
            if depois(t_rm, r["ts"], h_rm, r["temH"]):   # RM depois da conversão (com hora: estritamente depois)
                dm_s = dm_all[dm_all["ser"] == s]
                devolvido = any(depois(t, t_rm, h, h_rm, estrito=False) for t, h in zip(dm_s["ts"], dm_s["temH"]))
                if not devolvido: return "tecnico"
        return "almox"
    reap = cv[cv["para"] == "REAP"].copy(); reap["st"] = reap.apply(st_reap, axis=1)

    # 2) retirados do mês: situação por série
    rows = []
    for _, x in retir.iterrows():
        s, d = x["ser"], x["dt"]
        e = ev[(ev["ser"] == s) & (ev["dt"] >= d)]
        fin = e["para"].iloc[-1] if len(e) else None
        if fin in DESTINOS: k = fin
        elif fin is not None: k = "estorno"
        elif len(dm_all[(dm_all["ser"] == s) & (dm_all["dt"] >= d)]): k = "aguardando"
        else: k = "naodev"
        rows.append((hub_de(x["Projeto"]) or hub_cid(x["Município"]), k))
    rt = pd.DataFrame(rows, columns=["hub", "k"])
    return cv, reap, rt, m["dt"].min(), m["dt"].max(), docs

def main(args):
    cat_ref = None
    categoria = lambda m, c=None: None   # sem --categorias não é usada; definida para o código ficar à prova de mudanças
    if "--categorias" in args:
        i = args.index("--categorias"); cat_ref = args[i + 1]; args = args[:i] + args[i + 2:]
    if cat_ref:
        import importlib.util
        spec = importlib.util.spec_from_file_location("ae", RAIZ / "atualizar_equipamentos.py")
        ae = importlib.util.module_from_spec(spec); spec.loader.exec_module(ae)
        ref = ae.ler_categorias(cat_ref)
        categoria = lambda m, c=None: ae.categoria_por_nome(m, ref, c)
    if len(args) < 2 or len(args) % 2:
        sys.exit("Uso: python atualizar_conversao.py MOV.xlsx APLIC.xlsx [MOV2.xlsx APLIC2.xlsx ...]")
    HUBS = carregar_js("cobertura.js")["hubs"]
    hubs = {fold(h["nome"]): h["id"] for h in HUBS}
    regiao = {h["id"]: ("ss" if h["uf"] in ("SP", "PR", "MG") else
                        "no" if h["uf"] in ("AC", "AM", "AP", "PA", "RO", "RR", "TO", "CE", "PI", "MA") else "ne")
              for h in HUBS}  # Norte operacional inclui Varjota (CE)
    def hub_de(projeto):
        p = fold(projeto)
        p = re.sub(r"^(op|lab|fer|estrut) ", "", p)
        p = re.sub(r" (pb|rn|pe|ba|ce|sp|mg|pr|pa)$", "", p)
        return hubs.get(APELIDOS.get(p, p))
    cid = {}
    for r in carregar_js("cobertura.js")["rows"]:
        cid.setdefault(fold(r["c"]), set()).add(r["h"])
    def hub_cid(municipio):  # cidade atendida por um único almoxarifado
        hs = cid.get(fold(municipio), set())
        return next(iter(hs)) if len(hs) == 1 else None

    cvs, reaps, rts, d0s, d1s, docs_reg = [], [], [], [], [], {}
    for i in range(0, len(args), 2):
        cv, reap, rt, d0, d1, docs = processar(args[i], args[i + 1], hub_de, hub_cid)
        reg = rt["hub"].dropna().map(regiao).mode()
        rt["reg"] = reg.iloc[0] if len(reg) else "ne"
        for k, n in docs.items():   # RM/DM do arquivo de movimentação, na região dele
            docs_reg.setdefault(rt["reg"].iloc[0] if len(rt) else "ne", {}).setdefault(k, 0)
            docs_reg[rt["reg"].iloc[0] if len(rt) else "ne"][k] += n
        cvs.append(cv); reaps.append(reap); rts.append(rt); d0s.append(d0); d1s.append(d1)
        print(f"   {Path(args[i]).name}: {len(cv)} RET convertidos · {len(rt)} retirados rastreados ({rt['hub'].isna().sum()} sem almoxarifado)")
    cv, reap, rt = pd.concat(cvs), pd.concat(reaps), pd.concat(rts)
    destinos = DESTINOS
    if cat_ref:   # categoria de cada conversão; obsoleto não é reaproveitado (destino próprio "OBS")
        cv["cat"] = [categoria(m, c) for m, c in zip(cv["mat"], cv["cmat"])]
        cv.loc[(cv["para"] == "REAP") & (cv["cat"] == "OBSOLETO"), "para"] = "OBS"
        reap = reap[~reap.set_index(["Nº. Doc", "ser"]).index.isin(cv.loc[cv["para"] == "OBS"].set_index(["Nº. Doc", "ser"]).index)]
        destinos = DESTINOS + ["OBS"]
    sem = sorted(set(cv.loc[cv["hub"].isna(), "proj"].dropna()))

    vec = lambda g, col, keys: [int((g[col] == k).sum()) for k in keys]
    saida = {
        "meta": {
            "periodo": f"{MESES[max(d1s).month - 1]}/{max(d1s).year}",
            "de": min(d0s).strftime("%d/%m/%Y"), "ate": max(d1s).strftime("%d/%m/%Y"),
            "fonte": "SINAPSE · Movimentação de materiais (CM/RM/DM) + Aplicados/Retirados, por N° de Série",
            "geradoEm": datetime.now().strftime("%d/%m/%Y %H:%M"),
            "destinos": destinos, "status": STATUS, "retK": RET_K, "semAlmox": sem,
        },
        "hubs": {h: vec(g, "para", destinos) for h, g in cv.dropna(subset=["hub"]).groupby("hub")},
        "status": {h: vec(g, "st", STATUS) for h, g in reap.dropna(subset=["hub"]).groupby("hub")},
        "ret": {h: vec(g, "k", RET_K) for h, g in rt.dropna(subset=["hub"]).groupby("hub")},
        "retSem": {g: vec(x[x["hub"].isna()], "k", RET_K) for g, x in rt.groupby("reg")},
        "docs": docs_reg,   # documentos distintos de RM e DM por região
    }
    if cat_ref:   # aprovados como REAP na triagem, por categoria tecnológica do aparelho
        ap = cv[(cv["para"] == "REAP") & cv["hub"].notna()].copy()
        saida["reapCat"] = {h: {c: int(n) for c, n in g["cat"].value_counts().items()} for h, g in ap.groupby("hub")}
        print("   reaproveitados por categoria:", ap["cat"].value_counts().to_dict())
    # RM/DM vindos do atualizar_rmdm.py (relatório próprio) têm prioridade: não sobrescreve
    try:
        atual = carregar_js("conversao.js")
        if atual.get("docsMes"): saida["docsMes"] = atual["docsMes"]   # RM/DM por mês (atualizar_rmdm/analítico)
    except (FileNotFoundError, ValueError): pass
    (RAIZ / "conversao.js").write_text("/* gerado automaticamente — não editar à mão */\nwindow.DADOS_CONVERSAO = "
                                       + json.dumps(saida, ensure_ascii=False, separators=(",", ":")) + ";\n", encoding="utf-8")
    tot = lambda d, n: [sum(v[i] for v in d.values()) for i in range(n)]
    print("OK · conversões RET:", dict(zip(destinos, tot(saida["hubs"], len(destinos)))))
    print("   status REAP:", dict(zip(STATUS, tot(saida["status"], 3))))
    print("   retirados do mês:", dict(zip(RET_K, tot(saida["ret"], 7))), "· sem almoxarifado:", saida["retSem"])
    if sem: print("   ATENÇÃO, projetos sem almoxarifado no mapa:", ", ".join(sem))

if __name__ == "__main__":
    main(sys.argv[1:])
