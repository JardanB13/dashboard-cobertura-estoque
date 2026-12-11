# Cobertura Estoque · Almoxarifados + Equipamentos

Dashboard (mapa) com a cobertura dos almoxarifados e, por cidade, os equipamentos **novos**, **reaproveitados** e **retirados** (fonte: SINAPSE), mais o **destino dos retirados** na triagem e o **status dos REAP convertidos**.

Site: https://jardanb13.github.io/dashboard-cobertura-estoque/

## Arquivos (todos na raiz)

```
index.html                  # o dashboard (Vue 3 + MapLibre, via CDN)
cobertura.js                # almoxarifados, cidades e distâncias
equipamentos.js             # novos x reaproveitados x retirados por cidade   ← atualizar_equipamentos.py
conversao.js                # destino dos retirados + status dos REAP         ← atualizar_conversao.py
ufs.js                      # limites estaduais (IBGE)
cronograma.js               # aba Cronograma (contagem de estoque)          ← atualizar_cronograma.py
atualizar_equipamentos.py
atualizar_conversao.py
```

## Atualizar os dados do mês

```bash
pip install -r requirements.txt
python atualizar_equipamentos.py "C:\caminho\Aplicados_Nordeste.xlsx" "C:\caminho\Aplicados_Sul_Sudeste.xlsx" --categorias "C:\caminho\DE_PARA.xlsx"
python atualizar_conversao.py "C:\caminho\Movimentacao_Nordeste.xlsx" "C:\caminho\Aplicados_Nordeste.xlsx" "C:\caminho\Movimentacao_Sul.xlsx" "C:\caminho\Aplicados_Sul_Sudeste.xlsx" --categorias "C:\caminho\DE_PARA.xlsx"
```

Vários meses no painel (filtro de mês no topo): cada script grava só o mês dos dados e mantém os outros
em `equipamentos.js`, `material.js` e `conversao.js` (RM/DM em `docsMes`).

Mês a partir dos relatórios **ANALÍTICO** (CSV: APLICADOS ANALÍTICO + REQUISIÇÃO ANALÍTICO):

    python atualizar_analitico.py --regiao ne APLICADOS_NE.csv --regiao ss APLICADOS_SS.csv --regiao no APLICADOS_NORTE.csv --requisicoes REQ_NE.csv REQ_SS.csv REQ_NORTE.csv --cidades EXTRATO1.xlsx EXTRATO2.xlsx

Esses CSVs não têm cidade (vem do N° de série nos extratos SINAPSE de `--cidades`; sem a série, a sede do
almoxarifado), nem retirados, nem documento de RM/DM: o cartão "Requisições atendidas" do mês fica "–" até entrar o relatório RM/DM (atualizar_rmdm.py).

Gráficos de material aplicado e retirado por tecnologia (mesmas planilhas de aplicados + DE PARA):

    python atualizar_material.py "C:\caminho\Aplicados_Nordeste.xlsx" "C:\caminho\Aplicados_Sul_Norte.xlsx" --categorias "C:\caminho\DE_PARA.xlsx"

Grava `material.js` (só totais por região, tecnologia e modelo).

Material retirado do mês pelo relatório **RETIRADOS ANALÍTICO** (CSV, um por região; inclui INVENTARIO-CLIENTES, como no Power BI):

    python atualizar_retirados.py --regiao ne RETIRADOS_NORDESTE.csv --regiao ss RETIRADOS_SUL.csv --regiao no RETIRADOS_NORTE.csv

**Números iguais aos do Power BI** (APLICADOS e RETIRADOS ANALÍTICO exportados do BI, um CSV por região, vários meses):

    python atualizar_bi.py --aplicados ne APLICADOS_NE.csv --aplicados ss APLICADOS_SS.csv --aplicados no APLICADOS_NORTE.csv --retirados ne RETIRADOS_NE.csv --retirados ss RETIRADOS_SS.csv --corte ne=2026-11-09 --corte ss=2026-11-04 --corte no=2026-11-04

Filtros do BI: todas as linhas, mês pela data de baixa do protocolo, categoria da própria planilha. Cada mês do arquivo
substitui o mesmo mês do painel; no mês do `--corte` (painel já tem o SINAPSE a partir daquela data) entram só os dias
do BI antes do corte, somados ao que já está. Atualiza `material.js` e os totais da visão geral em `equipamentos.js`
(o BI não traz cidade: o mapa segue com o detalhe do SINAPSE e a diferença entra em "fora do mapa", campo `ajusteBI`).

Triagem dos retirados (cartão "Equipamentos testados" e quadro "Resultado dos testes no almoxarifado"),
pelo relatório **CONVERSÃO ANALÍTICO** (CSV, um ou mais por região; cada mês dos arquivos substitui o mesmo mês):

    python atualizar_triagem.py --regiao ne CONVERSAO_NORDESTE.csv --regiao ss CONVERSAO_SUL.csv --regiao no CONVERSAO_NORTE.csv

Testado = retirado (`RET-`) convertido no almoxarifado no mês, uma vez por N° de série (destino final).
Aprovado = convertido para `REAP-`/`REA-`; categoria OBSOLETO vai à parte. Grava em `conversao.js` (chave `triagem`).

RM e DM do mês (relatório "Saldo de saídas RM/DM - Analítico", um ou mais arquivos):

    python atualizar_rmdm.py "C:\caminho\RM-DM_Nordeste.xlsx" "C:\caminho\RM-DM_Sul_Norte.xlsx"

Só contratos de operação (OP…); conta documentos distintos de requisição (RM) e devolução (DM) por região
e grava em `conversao.js` (campos `docs` e `docsMeta`), sem mexer na triagem.

Aba **Análise - IV Colaborador** (inventário de colaborador desligado; abas no topo do painel), pela planilha
"Analise - IV colaborador.xlsx" — usa os últimos 3 meses de desligamento da planilha (`--meses N` muda):

    python atualizar_iv.py "C:\caminho\Analise - IV colaborador.xlsx"

Grava `iv.js` só com totais por mês, UF, cidade, função e nível de criticidade (leves até R$ 200,00,
médias de R$ 200,01 a R$ 800,00, graves acima de R$ 800,00): nenhum nome, e-mail ou linha de colaborador.

Depois suba `equipamentos.js`, `material.js` `conversao.js` e `iv.js` (Add file → Upload files → Commit changes). O site atualiza sozinho em ~1 minuto.

**Nunca suba as planilhas do SINAPSE**: elas têm nome e CPF/CNPJ de clientes. O `.gitignore` bloqueia `.xlsx`/`.csv`, e os scripts gravam no site apenas totais por cidade/almoxarifado.

## Regras de cálculo

- Só projetos de operação (Projeto começando com `OP-`) e só itens com N° de Série (equipamentos); materiais de consumo ficam fora.
- Categoria tecnológica (card "Equipamentos por categoria"): pelo código do material na planilha DE PARA (categoria_tecnologia); modelos que não estão nela são classificados pelo nome (Wi-Fi 6/AX, AC/dual band, bridge, rádio). O script lista no final o que ficou em "Sem informação".
- Região: almoxarifados de SP, PR e MG = Sul/Sudeste; os demais = Norte/Nordeste.
- `REAP-` = reaproveitado · `RET-` = retirado do cliente · sem prefixo = novo.
- Estado da cidade pelo almoxarifado da coluna Projeto (ex.: OP-OSASCO → Osasco/SP); sem almoxarifado, pelo contrato (final 1 = PB, 2 = RN, 3 = PE, 4 = BA).
- `atualizar_equipamentos.py` aceita várias planilhas do mesmo mês (ex.: Nordeste + Sul/Sudeste) e soma tudo.
- Visão geral ("Todos") soma também as cidades sem almoxarifado vinculado; ao filtrar um almoxarifado, só as cidades dele.
- Conversão (movimentação CM): saída `RET-` e entrada do destino (`REAP-`, `SUC-`, `DET-`, `DEF-`) para a mesma série.
- Status de cada RET convertido em REAP no fim do período: **instalado** (aplicado no cliente depois da conversão),
  **com o técnico** (entregue por RM e não instalado nem devolvido) ou **no almoxarifado**.
- Regiões: **Norte** (Castanhal-PA e Varjota-CE; cidades em AC, AM, AP, PA, RO, RR, TO, CE, PI, MA), **Nordeste** e **Sul/Sudeste** (SP, PR, MG).

## Cronograma da contagem de estoque

```bash
python atualizar_cronograma.py "C:\caminho\Cronograma_contagem_de_estoque.xlsx"
```

A planilha precisa das colunas Regional, Estoque, Data de início e Data de fim.
