# Telas do app · Gestão Contábil Multiempresa

Grade padrão do Qlik Sense (36 colunas). Filtros fixos no topo de todas as telas: **Matriz**, **Empresa**, **Ano** e **Mês**. Menu lateral de navegação entre as seções. Logo do Grupo Exemplo no canto superior direito (`logos/grupo-exemplo.png`).

## 1. Abertura
| Tela | Conteúdo |
|---|---|
| Capa | Logo do Grupo Exemplo grande, botão "Entrar" e o painel de filtros (Matriz, Empresa, Ano) |
| Boas-vindas | Título "Gestão Contábil Multiempresa", texto curto do que o app mostra, botões para Dashboard, DRE, Balanço e Indicadores, e uma faixa com as empresas do grupo e o faturamento de cada uma |

## 2. Visão geral
| Tela | Conteúdo |
|---|---|
| Dashboard | 5 KPIs com comparação com o ano anterior: Receita Bruta, EBITDA, Margem Contr., Despesas Operacionais (`_DESPESASOPERACIONAIS`) e Lucro/(Prej.) Exercício. Abaixo, um container com 3 abas: Receita × EBITDA × Lucro por mês (linhas), Receita por empresa (barras) e Margem EBITDA por mês. Dois mapas de árvore: composição de custos e despesas (`_C.M.V`, despesas por grupo) e lucro por empresa. No rodapé, barras dos indicadores financeiros do último mês (liquidez corrente, seca, imediata e geral) |
| Balanço Patrimonial | KPIs `_AtivoDemons`, `_PassivoDemons` e `_Patrimonioliquido` (último mês). Tabela dinâmica Nivel1 > Nivel2 > Nivel3 > Cód. Contábil / Nome por MesAno, com Valor e % (participação no total do mês) |

## 3. DRE
| Tela | Conteúdo |
|---|---|
| D.R.E. Gerencial | 6 KPIs (Receita Bruta, Receita Líquida, Margem Contr., EBITDA, Lucro / (Prejuízo) Operacional, Lucro/(Prejuízo) do Exercício). Tabela dinâmica DRENivel1 > DRENivel2 > DRENivel3 por **Sazonal** (mesmo mês nos últimos 3 anos), medidas `$(cValor)` e % |
| D.R.E. Análise Vertical % | DRE por Mês com Valor e `%` (peso de cada linha sobre a receita líquida) |
| D.R.E. Análise Horizontal R$ | DRE por MesAno com R$ e Variação contra o mês anterior: `Sum(BD * Multiplicador) - Before(Sum(BD * Multiplicador))` |
| D.R.E. Comparativa Mensal | DRE por Sazonal (o mês selecionado nos 3 anos) |
| D.R.E. Comparativa Acumulada | DRE por Ano, acumulado de janeiro até o mês selecionado |

Regras da tabela da DRE: ordenar DRENivel1 e DRENivel2 pelo valor numérico (já vêm como dual com a ordem da planilha). Linhas com cor (`CorNivel1`) em negrito com fundo claro. Sem total geral. Linhas percentuais mostram %, as demais mostram R$.

## 4. Uma tela por linha da DRE (13 telas, mesmo padrão)
Receita · Impostos s/ Vendas · Devoluções · C.M.V. · Variáveis de Vendas · Margem de Contrib. · Despesa c/ Pessoal · Despesas Gerais · Outras Receitas / Despesas · EBITDA · Lucro / (Prejuízo) Operacional · Resultado Financeiro · Lucro / (Prej.) Exercício

Padrão de cada tela:
- Gráfico de linhas por Mês, uma linha por Ano (medida da linha, ex.: `CMV`)
- Tabela dinâmica "Evolução" Ano × Mês (mesma medida)
- Tabela dinâmica "x Receita" Ano × Mês com a medida percentual (ex.: `CMV x Rec. Líq.`), quando existir
- Container com o total do ano e a variação
- Gráfico combinado "% Variação" com a medida `% Var. ...` da linha

## 5. Indicadores financeiros
| Tela | Conteúdo |
|---|---|
| Indicadores Financeiros | Tabela por Mês/Ano com todos os índices: liquidez (imediata, corrente, seca, geral), participação de capital de terceiros, composição do endividamento, giro dos estoques, PMR, PMP, ROA, margem líquida, ROI e ROE |
| 12 telas de índice | LI · LC · LS · LG · Participação CT · Composição do Endividamento · Giro dos Estoques · P.M.R. · P.M.P. · R.O.A. · Margem Líquida · R.O.I. Cada uma: linha por Mês × Ano, tabela Ano × Mês e uma caixa de texto com a fórmula e como ler o índice |

## 6. Fechamento
| Tela | Conteúdo |
|---|---|
| Finalização | Logo do Grupo Exemplo, "Dados fictícios gerados para demonstração" e contato da Infolytics |

Não há história (story) com instantâneos: instantâneos guardam dados dentro do app.
