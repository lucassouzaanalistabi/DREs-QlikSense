# Itens mestres

Gerado por `gerar_itens_mestres.py`. Valores de resultado vêm com o sinal da DRE (receita positiva, custo e despesa negativos), por isso algumas medidas trocam o sinal para exibir o custo como número positivo. Saldos patrimoniais usam o último mês do período.

## Medidas

| Nome | Formato | O que mostra |
|---|---|---|
| Receita Bruta | `R$ #.##0` | Receita bruta de vendas e serviços. |
| Receita Bruta (1) | `R$ #.##0` | Igual a Receita Bruta (mantida para compatibilidade com o layout). |
| Receita Líquida | `R$ #.##0` | Receita operacional líquida (receita bruta menos deduções). |
| Imp. s/ Vendas | `R$ #.##0` | Impostos incidentes sobre vendas (ICMS, PIS, COFINS, ISS). |
| Devolução de Vendas | `R$ #.##0` | Devoluções e descontos incondicionais. |
| CMV | `R$ #.##0` | Custo das mercadorias, produtos ou serviços vendidos. |
| _C.M.V | `R$ #.##0` | Custo em valor absoluto (usado em mapas de árvore). |
| Lucro Bruto | `R$ #.##0` | Receita líquida menos o custo. |
| Var. Venda | `R$ #.##0` | Variáveis de venda: fretes e comissões. |
| Margem Contr. | `R$ #.##0` | Margem de contribuição. |
| _MargemdeContribuicao | `R$ #.##0` | Margem de contribuição (apoio para gráficos). |
| Desp. Pessoal | `R$ #.##0` | Despesas com pessoal administrativo (a mão de obra direta fica no custo). |
| Desp. Gerais | `R$ #.##0` | Despesas administrativas e comerciais, sem pessoal. |
| Outras Rec. | `R$ #.##0` | Outras receitas e despesas operacionais (líquido). |
| _DESPESASOPERACIONAIS | `R$ #.##0` | Despesas operacionais em valor absoluto. |
| EBITDA | `R$ #.##0` | Lucro antes de juros, impostos, depreciação e amortização. |
| EBITDA Ajustado | `R$ #.##0` | EBITDA somando de volta pró-labore e despesas não recorrentes. |
| Despesas Operacionais | `R$ #.##0` | Despesas operacionais (pessoal, administrativas, comerciais e outras). |
| Lucro / (Prejuízo) Operacional | `R$ #.##0` | Resultado depois da depreciação. |
| Res. Líquido | `R$ #.##0` | Resultado financeiro líquido (receitas menos despesas financeiras). |
| Lucro/(Prejuízo) do Exercício | `R$ #.##0` | Lucro líquido depois de IR e CSLL. |
| Lucro/(Prej.) Exercício | `R$ #.##0` | Lucro líquido (KPI do painel). |
| _LucroPrejuizoExecicio | `R$ #.##0` | Lucro líquido em valor absoluto. |
| % | `#.##0,0%` | Análise vertical: peso de cada linha sobre a receita líquida. |
| % Rec. Bruta | `#.##0,0%` | Impostos sobre vendas em % da receita bruta. |
| CMV x Rec. Líq. | `#.##0,0%` | Custo em % da receita líquida. |
| V.V x R. Líq. | `#.##0,0%` | Variáveis de venda em % da receita líquida. |
| M.C x R. Líq. | `#.##0,0%` | Margem de contribuição em % da receita líquida. |
| D.P. x Rec. Bruta | `#.##0,0%` | Despesa com pessoal em % da receita bruta. |
| R.F.L. x R. Líq. | `#.##0,0%` | Resultado financeiro em % da receita líquida. |
| Margem Bruta (%) | `#.##0,0%` | Lucro bruto sobre a receita líquida. |
| Margem EBITDA (%) | `#.##0,0%` | EBITDA sobre a receita líquida. |
| Margem Líquida (%) | `#.##0,0%` | Lucro líquido sobre a receita líquida. |
| % Receita Bruta | `#.##0,0%` | Variação da receita bruta contra o período anterior. |
| % Impostos s/ Vendas | `#.##0,0%` | Variação dos impostos sobre vendas. |
| % Devolução de Vendas | `#.##0,0%` | Variação das devoluções. |
| % CMV | `#.##0,0%` | Variação do custo. |
| % Var. Venda | `#.##0,0%` | Variação das variáveis de venda. |
| % Var. Margem Contrib. | `#.##0,0%` | Variação da margem de contribuição. |
| % Var. Desp. Pessoal | `#.##0,0%` | Variação da despesa com pessoal. |
| % Var. Desp. Gerais | `#.##0,0%` | Variação das despesas gerais. |
| % Var. Outras Rec. | `#.##0,0%` | Variação de outras receitas e despesas. |
| % Var. EBITDA | `#.##0,0%` | Variação do EBITDA. |
| % Var. Lucro/(Prejuízo) Operacional | `#.##0,0%` | Variação do resultado operacional. |
| % Var. Resultado Financeiro Líquido | `#.##0,0%` | Variação do resultado financeiro. |
| % Var. Lucro/(Prejuízo) do Exercício | `#.##0,0%` | Variação do lucro líquido. |
| _AtivoDemons | `R$ #.##0` | Ativo total no último mês do período. |
| _PassivoDemons | `R$ #.##0` | Passivo (sem o patrimônio líquido) no último mês. |
| _Patrimonioliquido | `R$ #.##0` | Patrimônio líquido no último mês. |
| Liquidez Imediata (R$) | `#.##0,00` | Caixa e equivalentes sobre o passivo circulante. |
| Liquidez Corrente (R$) | `#.##0,00` | Ativo circulante sobre o passivo circulante. |
| Liquidez Seca (R$) | `#.##0,00` | Ativo circulante sem estoques sobre o passivo circulante. |
| Liquidez Geral (R$) | `#.##0,00` | Ativo circulante e longo prazo sobre todas as dívidas. |
| Participação de Capital de Terceiros (R$) | `#.##0,00` | Quanto de dívida existe para cada R$ 1 de patrimônio. |
| Composição de Endividamento (%) | `#.##0,0%` | Parte da dívida que vence no curto prazo. |
| Giro dos Estoques (dias) | `#.##0` | Dias de custo que o estoque cobre. |
| Prazo Médio de Recebimento (dias) | `#.##0` | Dias de venda em contas a receber. |
| Prazo Médio de Pagamento (dias) | `#.##0` | Dias de compra em fornecedores. |
| Retorno Operacional dos Ativos (%) | `#.##0,0%` | Resultado operacional do período sobre o ativo total. |
| Retorno Sobre Investimento (%) | `#.##0,0%` | Lucro líquido do período sobre o ativo total. |
| Retorno sobre o Patrimônio Líquido (%) | `#.##0,0%` | Lucro líquido do período sobre o patrimônio líquido. |

## Dimensões

| Nome | Campo | O que mostra |
|---|---|---|
| Cód. Contábil / Nome | `=CodContabil & ' - ' & Descricao` | Conta contábil com a descrição. |
| Ano | `Ano` | Ano do lançamento. |
| Mês | `Mes` | Mês do lançamento. |
| NovoAnoTRI | `Ano|Trimestre|Mes` | Hierarquia ano > trimestre > mês (dimensão de detalhamento). |
