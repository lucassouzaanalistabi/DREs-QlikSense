"""Gera itens-mestres.json e itens-mestres.md (medidas e dimensões do app).
Os nomes seguem os do app original para que uma cópia possa ser atualizada por nome;
as expressões usam os campos do modelo novo (DRENivel1..5, Multiplicador, Nivel1..3, BD)."""
import json
import os

AQUI = os.path.dirname(os.path.abspath(__file__))
CUSTO = "CUSTO (C.P.V. / C.M.V. / C.S.P)"


def L(n1):  # soma de uma linha da DRE (sinal já aplicado: receita +, despesa -)
    return f"Sum({{<DRENivel1 = {{'{n1}'}}>}} BD * Multiplicador)"


def G(*n2, extra=""):  # soma de grupos (Nivel2) da DRE, só nas contas originais
    lista = ", ".join(f"'{x}'" for x in n2)
    return f"Sum({{<DRENivel2 = {{{lista}}}, FlagContaOriginal = {{1}}{extra}>}} BD * Multiplicador)"


def S(set_expr):  # saldo patrimonial no último mês do período (funciona por mês, ano ou KPI)
    return f"FirstSortedValue(Aggr(Sum({{<{set_expr}>}} BD), MesAno), -Aggr(Max(MesAno), MesAno))"


def var(expr):  # variação contra o ponto anterior do gráfico (linha ou tabela por mês)
    return f"({expr}) / Above({expr}) - 1"


RB, RL = L("RECEITA BRUTA"), L("RECEITA OPERACIONAL LÍQUIDA")
CMV = f"-{L(CUSTO)}"
VV = f"-{L('VARIÁVEIS DE VENDA')}"
MC = L("MARGEM DE CONTRIBUIÇÃO")
EBITDA = L("EBITDA")
LOP = L("LUCRO/(PREJUÍZO) OPERACIONAL")
LL = L("LUCRO/(PREJUÍZO) DO EXERCÍCIO")
RF = L("RESULTADO FINANCEIRO LÍQUIDO")
IMP = f"-{G('IMPOSTOS INCIDENTES S/ VENDAS')}"
DEV = f"-{G('DEVOLUÇÕES E ABATIMENTOS')}"
DP = f"-{G('DESPESAS C/ PESSOAL')}"
DG = f"-{G('DESPESAS ADMINISTRATIVAS', 'DESPESAS COMERCIAIS', extra=', FlagDespesaPessoal = {0}')}"
OUT = G("OUTRAS RECEITAS / DESPESAS OPERACIONAIS")
DOP = f"-{L('DESPESAS OPERACIONAIS')}"
AC, PC = S("Nivel2 = {'Ativo Circulante'}"), S("Nivel2 = {'Passivo Circulante'}")
PNC, RLP = S("Nivel2 = {'Passivo Não Circulante'}"), S("Nivel2 = {'Realizável a Longo Prazo'}")
PL = S("Nivel2 = {'Patrimônio Líquido'}")
ATIVO = S("Nivel1 = {'Ativo'}")
CAIXA, ESTOQUE = S("Nivel3 = {'Caixa e Equivalentes de Caixa'}"), S("Nivel3 = {'Estoques'}")
CLIENTES, FORN = S("Nivel3 = {'Contas a Receber de Clientes'}"), S("Nivel3 = {'Fornecedores'}")
RB_MES = f"Avg(Aggr({RB}, MesAno))"
CMV_MES = f"Avg(Aggr({CMV}, MesAno))"
MOEDA, PCT, IDX, DIAS = "R$ #.##0", "#.##0,0%", "#.##0,00", "#.##0"

MEDIDAS = [
    # nome, expressão, formato, descrição
    ("Receita Bruta", RB, MOEDA, "Receita bruta de vendas e serviços."),
    ("Receita Bruta (1)", RB, MOEDA, "Igual a Receita Bruta (mantida para compatibilidade com o layout)."),
    ("Receita Líquida", RL, MOEDA, "Receita operacional líquida (receita bruta menos deduções)."),
    ("Imp. s/ Vendas", IMP, MOEDA, "Impostos incidentes sobre vendas (ICMS, PIS, COFINS, ISS)."),
    ("Devolução de Vendas", DEV, MOEDA, "Devoluções e descontos incondicionais."),
    ("CMV", CMV, MOEDA, "Custo das mercadorias, produtos ou serviços vendidos."),
    ("_C.M.V", f"Fabs({L(CUSTO)})", MOEDA, "Custo em valor absoluto (usado em mapas de árvore)."),
    ("Lucro Bruto", L("LUCRO BRUTO"), MOEDA, "Receita líquida menos o custo."),
    ("Var. Venda", VV, MOEDA, "Variáveis de venda: fretes e comissões."),
    ("Margem Contr.", MC, MOEDA, "Margem de contribuição."),
    ("_MargemdeContribuicao", MC, MOEDA, "Margem de contribuição (apoio para gráficos)."),
    ("Desp. Pessoal", DP, MOEDA, "Despesas com pessoal administrativo (a mão de obra direta fica no custo)."),
    ("Desp. Gerais", DG, MOEDA, "Despesas administrativas e comerciais, sem pessoal."),
    ("Outras Rec.", OUT, MOEDA, "Outras receitas e despesas operacionais (líquido)."),
    ("_DESPESASOPERACIONAIS", f"Fabs({L('DESPESAS OPERACIONAIS')})", MOEDA, "Despesas operacionais em valor absoluto."),
    ("EBITDA", EBITDA, MOEDA, "Lucro antes de juros, impostos, depreciação e amortização."),
    ("EBITDA Ajustado", L("EBITDA AJUSTADO"), MOEDA, "EBITDA somando de volta pró-labore e despesas não recorrentes."),
    ("Despesas Operacionais", DOP, MOEDA, "Despesas operacionais (pessoal, administrativas, comerciais e outras)."),
    ("Lucro / (Prejuízo) Operacional", LOP, MOEDA, "Resultado depois da depreciação."),
    ("Res. Líquido", RF, MOEDA, "Resultado financeiro líquido (receitas menos despesas financeiras)."),
    ("Lucro/(Prejuízo) do Exercício", LL, MOEDA, "Lucro líquido depois de IR e CSLL."),
    ("Lucro/(Prej.) Exercício", LL, MOEDA, "Lucro líquido (KPI do painel)."),
    ("_LucroPrejuizoExecicio", f"Fabs({LL})", MOEDA, "Lucro líquido em valor absoluto."),
    ("%", f"Sum(BD * Multiplicador) / $(vReceitaLiquida)", PCT, "Análise vertical: peso de cada linha sobre a receita líquida."),
    ("% Rec. Bruta", f"({IMP}) / ({RB})", PCT, "Impostos sobre vendas em % da receita bruta."),
    ("CMV x Rec. Líq.", f"({CMV}) / ({RL})", PCT, "Custo em % da receita líquida."),
    ("V.V x R. Líq.", f"({VV}) / ({RL})", PCT, "Variáveis de venda em % da receita líquida."),
    ("M.C x R. Líq.", f"({MC}) / ({RL})", PCT, "Margem de contribuição em % da receita líquida."),
    ("D.P. x Rec. Bruta", f"({DP}) / ({RB})", PCT, "Despesa com pessoal em % da receita bruta."),
    ("R.F.L. x R. Líq.", f"({RF}) / ({RL})", PCT, "Resultado financeiro em % da receita líquida."),
    ("Margem Bruta (%)", f"({L('LUCRO BRUTO')}) / ({RL})", PCT, "Lucro bruto sobre a receita líquida."),
    ("Margem EBITDA (%)", f"({EBITDA}) / ({RL})", PCT, "EBITDA sobre a receita líquida."),
    ("Margem Líquida (%)", f"({LL}) / ({RL})", PCT, "Lucro líquido sobre a receita líquida."),
    ("% Receita Bruta", var(RB), PCT, "Variação da receita bruta contra o período anterior."),
    ("% Impostos s/ Vendas", var(IMP), PCT, "Variação dos impostos sobre vendas."),
    ("% Devolução de Vendas", var(DEV), PCT, "Variação das devoluções."),
    ("% CMV", var(CMV), PCT, "Variação do custo."),
    ("% Var. Venda", var(VV), PCT, "Variação das variáveis de venda."),
    ("% Var. Margem Contrib.", var(MC), PCT, "Variação da margem de contribuição."),
    ("% Var. Desp. Pessoal", var(DP), PCT, "Variação da despesa com pessoal."),
    ("% Var. Desp. Gerais", var(DG), PCT, "Variação das despesas gerais."),
    ("% Var. Outras Rec.", var(OUT), PCT, "Variação de outras receitas e despesas."),
    ("% Var. EBITDA", var(EBITDA), PCT, "Variação do EBITDA."),
    ("% Var. Lucro/(Prejuízo) Operacional", var(LOP), PCT, "Variação do resultado operacional."),
    ("% Var. Resultado Financeiro Líquido", var(RF), PCT, "Variação do resultado financeiro."),
    ("% Var. Lucro/(Prejuízo) do Exercício", var(LL), PCT, "Variação do lucro líquido."),
    ("_AtivoDemons", ATIVO, MOEDA, "Ativo total no último mês do período."),
    ("_PassivoDemons", S("Nivel1 = {'Passivo'}, Nivel2 -= {'Patrimônio Líquido'}"), MOEDA, "Passivo (sem o patrimônio líquido) no último mês."),
    ("_Patrimonioliquido", PL, MOEDA, "Patrimônio líquido no último mês."),
    ("Liquidez Imediata (R$)", f"{CAIXA} / {PC}", IDX, "Caixa e equivalentes sobre o passivo circulante."),
    ("Liquidez Corrente (R$)", f"{AC} / {PC}", IDX, "Ativo circulante sobre o passivo circulante."),
    ("Liquidez Seca (R$)", f"({AC} - {ESTOQUE}) / {PC}", IDX, "Ativo circulante sem estoques sobre o passivo circulante."),
    ("Liquidez Geral (R$)", f"({AC} + {RLP}) / ({PC} + {PNC})", IDX, "Ativo circulante e longo prazo sobre todas as dívidas."),
    ("Participação de Capital de Terceiros (R$)", f"({PC} + {PNC}) / {PL}", IDX, "Quanto de dívida existe para cada R$ 1 de patrimônio."),
    ("Composição de Endividamento (%)", f"{PC} / ({PC} + {PNC})", PCT, "Parte da dívida que vence no curto prazo."),
    ("Giro dos Estoques (dias)", f"{ESTOQUE} / {CMV_MES} * 30", DIAS, "Dias de custo que o estoque cobre."),
    ("Prazo Médio de Recebimento (dias)", f"{CLIENTES} / {RB_MES} * 30", DIAS, "Dias de venda em contas a receber."),
    ("Prazo Médio de Pagamento (dias)", f"{FORN} / {CMV_MES} * 30", DIAS, "Dias de compra em fornecedores."),
    ("Retorno Operacional dos Ativos (%)", f"({LOP}) / {ATIVO}", PCT, "Resultado operacional do período sobre o ativo total."),
    ("Retorno Sobre Investimento (%)", f"({LL}) / {ATIVO}", PCT, "Lucro líquido do período sobre o ativo total."),
    ("Retorno sobre o Patrimônio Líquido (%)", f"({LL}) / {PL}", PCT, "Lucro líquido do período sobre o patrimônio líquido."),
]
DIMENSOES = [
    ("Cód. Contábil / Nome", "=CodContabil & ' - ' & Descricao", "Conta contábil com a descrição."),
    ("Ano", "Ano", "Ano do lançamento."),
    ("Mês", "Mes", "Mês do lançamento."),
    ("NovoAnoTRI", "Ano|Trimestre|Mes", "Hierarquia ano > trimestre > mês (dimensão de detalhamento)."),
]

itens = {"medidas": [dict(nome=n, expressao=e, formato=f, descricao=d) for n, e, f, d in MEDIDAS],
         "dimensoes": [dict(nome=n, campo=c, descricao=d) for n, c, d in DIMENSOES]}
with open(os.path.join(AQUI, "itens-mestres.json"), "w", encoding="utf-8") as f:
    json.dump(itens, f, ensure_ascii=False, indent=2)
with open(os.path.join(AQUI, "itens-mestres.md"), "w", encoding="utf-8") as f:
    f.write("# Itens mestres\n\nGerado por `gerar_itens_mestres.py`. Valores de resultado vêm com o sinal da DRE (receita positiva, custo e despesa negativos), por isso algumas medidas trocam o sinal para exibir o custo como número positivo. Saldos patrimoniais usam o último mês do período.\n\n")
    f.write("## Medidas\n\n| Nome | Formato | O que mostra |\n|---|---|---|\n")
    for n, e, fm, d in MEDIDAS:
        f.write(f"| {n} | `{fm}` | {d} |\n")
    f.write("\n## Dimensões\n\n| Nome | Campo | O que mostra |\n|---|---|---|\n")
    for n, c, d in DIMENSOES:
        f.write(f"| {n} | `{c}` | {d} |\n")
print(len(MEDIDAS), "medidas ·", len(DIMENSOES), "dimensões")
