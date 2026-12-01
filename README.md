# Gestão Contábil Multiempresa · Qlik Sense

DRE gerencial, balanço patrimonial e indicadores financeiros para um grupo com várias empresas, a partir dos balancetes mensais. A DRE é **configurável por planilha**: quem é do financeiro muda o layout sem mexer no script.

> **Todos os dados são fictícios.** O "Grupo Exemplo" e as empresas "Exemplo 1", "Exemplo 2" e "Exemplo 3" não existem. Contas, valores, funcionários e logos foram gerados pelo `gerar_dados.py`.

![Dashboard](prints/03-dashboard.png)

| DRE gerencial | Balanço patrimonial |
|---|---|
| ![DRE gerencial](prints/05-dre-gerencial.png) | ![Balanço](prints/04-balanco.png) |
| **Custo (uma das 13 telas de linha da DRE)** | **Indicadores financeiros** |
| ![CMV](prints/13-l-cmv.png) | ![Indicadores](prints/23-indicadores.png) |

As 37 telas estão em [`prints/`](prints/).

## O que o app mostra
- **DRE gerencial** com análise vertical, horizontal, comparativa mensal (mesmo mês nos últimos 3 anos) e acumulada
- **Uma tela por linha da DRE**: receita, impostos, devoluções, CMV, variáveis de venda, margem de contribuição, pessoal, despesas gerais, EBITDA, resultado financeiro e lucro
- **Balanço patrimonial** com ativo, passivo e patrimônio líquido
- **Indicadores financeiros**: liquidez (imediata, corrente, seca, geral), endividamento, giro de estoque, prazos médios de recebimento e pagamento, ROA, ROI, ROE e margem líquida
- Filtros por grupo (matriz), empresa, ano e mês

Detalhe de cada tela em [`qlik/telas.md`](qlik/telas.md).

## Arquitetura

```
1-Extract        2-Transform              3-DataMart                      App
planilhas   ->   QVD por empresa     ->   dimensões e fato com chave  ->  DRE, balanço,
(classificação   e consolidado            Matriz-Empresa-Conta            indicadores
 + balancetes
 + folha)
```

| Camada | Script | O que faz |
|---|---|---|
| Transform | `qlik/01_Transform.qvs` | Lê a planilha de classificação e os balancetes, um laço por empresa, e grava QVD por empresa e consolidado. Também lê a folha de pagamento (RH) |
| DataMart | `qlik/02_DataMart.qvs` | Cria as chaves `Matriz-Empresa-Conta`, junta o balancete com o cadastro de empresas e resume admissões e desligamentos |
| App | `qlik/03_App_GestaoContabil.qvs` | Monta o layout da DRE (linhas calculadas e percentuais), o calendário e as tabelas de comparação |

### O motor da DRE
A planilha `ClassificacaoDRE_Exemplo.xlsx` define tudo:

| Aba | Para quê |
|---|---|
| `DRE_PlanoContas` | Cada conta de resultado na sua linha (Nivel1), grupo (Nivel2) e conta (Nivel3) |
| `Contas Personalisadas` | Linhas calculadas (ex.: Lucro Bruto = Receita Bruta + Deduções + Custo) e percentuais (numerador ÷ denominador) |
| `Multiplicador` | Regras de sinal por nível, com `TODAS` para valer a partir de um nível |
| `Ordenação` | Ordem e cor de cada linha |
| `EBITDA Ajustado` | Ajustes conta a conta (pró-labore e despesas não recorrentes) |
| `Demonstrativo_Classificação` | Contas patrimoniais em Ativo / Passivo / PL |

No app, cada conta aparece em várias linhas do layout: na linha dela e em todas as linhas calculadas que a usam. O fato liga no layout por `%LinkLayout`, e a medida de cada linha é só `Sum(BD * Multiplicador)`. Nas linhas percentuais, a medida divide a soma do numerador pela soma do denominador (variável `cValor`).

### Convenção do campo BD
- **Contas de resultado**: movimento do mês com o sinal da DRE (receita positiva, custo e despesa negativos)
- **Contas patrimoniais**: saldo do fim do mês, positivo na natureza da conta. Os indicadores usam o saldo do **último mês do período** (`FirstSortedValue(Aggr(...), -MesAno)`), então funcionam por mês, por ano ou num KPI

## Os dados fictícios
`gerar_dados.py` cria 3 grupos e 6 empresas (comércio atacadista, serviços de tecnologia e indústria de embalagens), de jan/2023 a nov/2026:
- **Balancetes** que fecham em partidas dobradas: débitos = créditos em toda empresa e mês (coluna `Validação`)
- **Balanço que fecha**: Ativo = Passivo + PL, com o resultado apurado no mês, dividendos em abril e outubro, reserva legal em dezembro, captação e amortização de empréstimos pelo caixa
- **Folha de pagamento** com cerca de 760 funcionários (admissões, desligamentos, dissídio em maio, férias, 13º, INSS, IRRF, FGTS). A despesa com pessoal da DRE é a soma da folha: o RH e a contabilidade batem
- Sazonalidade por ramo, crescimento anual e um trimestre ruim na indústria em 2024, para os gráficos terem história
- `dados/conferencia.json` traz os números esperados (receita, EBITDA, lucro, ativo, liquidez) para conferir o app

## Como rodar
1. `pip install openpyxl` e `python gerar_dados.py`
2. No Qlik Sense Desktop, crie 3 conexões de pasta: `1 - Extract` → `dados\1-Extract`, `2 - Transform` → `dados\2-Transform`, `3 - DataMart` → `dados\3-DataMart`
3. Crie 3 apps e cole um script em cada, recarregando nesta ordem: `01_Transform.qvs`, `02_DataMart.qvs`, `03_App_GestaoContabil.qvs`
4. No app de apresentação, crie os itens mestres de `qlik/itens-mestres.json` e monte as telas de `qlik/telas.md`. Os logos estão em `logos/`

### Dicas de Qlik que apareceram na montagem
- `Mes` é dual (`'nov'` e `11`). Em set analysis, `Mes = {11}` não casa e devolve zero. Use `Mes = {">=11<=11"}`.
- `MonthEnd()` devolve 23:59:59. Com `DecimalSep=','`, um `Num()` sobre esse valor gera vírgula e quebra o `AUTOGENERATE` do calendário. Use `Floor()`.
- O app não depende de tema nem de extensão instalados localmente: as cores ficam nas expressões e os logos vêm por URL (`vUrlLogos`), porque o Qlik Sense Desktop não guarda imagem dentro do `.qvf`.

## Arquivos
```
gerar_dados.py                      gera toda a base fictícia
dados/1-Extract/Arquivos/           planilha de classificação (DRE, balanço, regras)
dados/1-Extract/BasePlanilha/       balancetes (um arquivo por grupo, aba BD_Balancete)
dados/1-Extract/RH/                 folha de pagamento em CSV
dados/conferencia.json              números esperados
qlik/*.qvs                          scripts das 3 camadas
qlik/itens-mestres.json · .md       55 medidas e 4 dimensões
qlik/telas.md                       especificação das telas
logos/                              logos fictícios (Exemplo 1, 2, 3 e Grupo Exemplo)
```

Feito pela [Infolytics](https://www.infolytics.com.br) · Lucas Souza e Silva (@dadoscomlucass).
