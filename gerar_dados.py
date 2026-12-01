"""
Gestão Contábil Multiempresa · gerador de dados FICTÍCIOS

Cria um grupo inventado ("Grupo Exemplo") com 3 grupos empresariais e 6 empresas
e gera, de jan/2023 a nov/2026:
  dados/1-Extract/Arquivos/ClassificacaoDRE_Exemplo.xlsx   plano de contas, DRE, balanço, linhas calculadas
  dados/1-Extract/BasePlanilha/BaseDados_Matriz<N>.xlsx    balancetes mensais (aba BD_Balancete)
  dados/1-Extract/RH/*.csv                                 folha de pagamento (funcionários, eventos, movimentos)
  dados/conferencia.json                                   números esperados para conferir os painéis

Regras do gerador:
- Nada vem de cliente: nomes, contas, valores e pessoas são inventados.
- O balancete fecha em partidas dobradas (débitos = créditos em cada empresa e mês).
- O balanço fecha (Ativo = Passivo + PL) porque o resultado é apurado todo mês.
- A despesa com pessoal da DRE é a soma da folha de pagamento do RH.

Uso: python gerar_dados.py    (precisa de openpyxl: pip install openpyxl)
"""
import csv
import json
import math
import os
import random
from datetime import date, timedelta

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

random.seed(42)
BASE = os.path.dirname(os.path.abspath(__file__))
D_ARQ = os.path.join(BASE, "dados", "1-Extract", "Arquivos")
D_BAL = os.path.join(BASE, "dados", "1-Extract", "BasePlanilha")
D_RH = os.path.join(BASE, "dados", "1-Extract", "RH")
for d in (D_ARQ, D_BAL, D_RH):
    os.makedirs(d, exist_ok=True)
# pastas de saída das camadas (o Qlik não cria pasta ao gravar QVD)
for sub in ("2-Transform/_DRE", "2-Transform/_Demonstrativo", "2-Transform/_BasePlanilha", "2-Transform/RH", "3-DataMart/Apresentacao", "3-DataMart/RH"):
    os.makedirs(os.path.join(BASE, "dados", sub), exist_ok=True)
    open(os.path.join(BASE, "dados", sub, ".gitkeep"), "w").close()

INICIO, N_MESES = date(2023, 1, 1), 47  # jan/2023 a nov/2026


def mes(k):
    y, m = INICIO.year + (INICIO.month - 1 + k) // 12, (INICIO.month - 1 + k) % 12 + 1
    return date(y, m, 1)


def fim_mes(d):
    return date(d.year + d.month // 12, d.month % 12 + 1, 1) - timedelta(days=1)


# ============================================================================ empresas
MATRIZES = [(1, "Grupo Exemplo 1"), (2, "Grupo Exemplo 2"), (3, "Grupo Exemplo 3")]
# (MatrizCod, EmpresaCod, Empresa, nome na planilha, ramo, perfil, escala, headcount, cidade, UF)
EMPRESAS = [
    (1, 1, "Exemplo 1 Matriz", "Matriz", "Comércio atacadista", "comercio", 1.00, 70, "Goiânia", "GO"),
    (1, 2, "Exemplo 1 Filial 1", "Filial 1", "Comércio atacadista", "comercio", 0.55, 38, "Anápolis", "GO"),
    (1, 3, "Exemplo 1 Filial 2", "Filial 2", "Comércio atacadista", "comercio", 0.35, 24, "Brasília", "DF"),
    (2, 1, "Exemplo 2 Matriz", "Matriz", "Serviços de tecnologia", "servicos", 1.00, 55, "São Paulo", "SP"),
    (3, 1, "Exemplo 3 Matriz", "Matriz", "Indústria de embalagens", "industria", 1.00, 140, "Campinas", "SP"),
    (3, 2, "Exemplo 3 Filial 1", "Filial 1", "Indústria de embalagens", "industria", 0.45, 60, "Uberlândia", "MG"),
]

# ============================================================================ plano de contas
# (código, descrição, natureza D/C, grupo A=ativo P=passivo L=PL R=resultado, DRE (N1, N2) ou None, Balanço (N1, N2, N3) ou None, flag pessoal)
AC, RLP, PERM = ("Ativo", "Ativo Circulante"), ("Ativo", "Realizável a Longo Prazo"), ("Ativo", "Ativo Permanente")
PC, PNC, PL = ("Passivo", "Passivo Circulante"), ("Passivo", "Passivo Não Circulante"), ("Passivo", "Patrimônio Líquido")
CUSTO = "CUSTO (C.P.V. / C.M.V. / C.S.P)"
CONTAS = [
    ("1.1.01.001", "Caixa geral", "D", "A", None, AC + ("Caixa e Equivalentes de Caixa",), 0),
    ("1.1.01.002", "Bancos conta movimento", "D", "A", None, AC + ("Caixa e Equivalentes de Caixa",), 0),
    ("1.1.01.003", "Aplicações financeiras de liquidez imediata", "D", "A", None, AC + ("Caixa e Equivalentes de Caixa",), 0),
    ("1.1.02.001", "Clientes", "D", "A", None, AC + ("Contas a Receber de Clientes",), 0),
    ("1.1.02.002", "(-) Perdas estimadas com clientes", "C", "A", None, AC + ("Contas a Receber de Clientes",), 0),
    ("1.1.03.001", "Mercadorias para revenda", "D", "A", None, AC + ("Estoques",), 0),
    ("1.1.03.002", "Matérias-primas", "D", "A", None, AC + ("Estoques",), 0),
    ("1.1.03.003", "Produtos acabados", "D", "A", None, AC + ("Estoques",), 0),
    ("1.1.04.001", "ICMS a recuperar", "D", "A", None, AC + ("Tributos a Recuperar",), 0),
    ("1.1.04.002", "PIS e COFINS a recuperar", "D", "A", None, AC + ("Tributos a Recuperar",), 0),
    ("1.1.05.001", "Despesas antecipadas", "D", "A", None, AC + ("Outros Créditos",), 0),
    ("1.2.01.001", "Depósitos judiciais", "D", "A", None, RLP + ("Depósitos Judiciais",), 0),
    ("1.3.01.001", "Máquinas e equipamentos", "D", "A", None, PERM + ("Imobilizado",), 0),
    ("1.3.01.002", "Veículos", "D", "A", None, PERM + ("Imobilizado",), 0),
    ("1.3.01.003", "Móveis e utensílios", "D", "A", None, PERM + ("Imobilizado",), 0),
    ("1.3.01.004", "Computadores e periféricos", "D", "A", None, PERM + ("Imobilizado",), 0),
    ("1.3.01.009", "(-) Depreciação acumulada", "C", "A", None, PERM + ("Imobilizado",), 0),
    ("1.3.02.001", "Softwares", "D", "A", None, PERM + ("Intangível",), 0),
    ("2.1.01.001", "Fornecedores nacionais", "C", "P", None, PC + ("Fornecedores",), 0),
    ("2.1.02.001", "Salários a pagar", "C", "P", None, PC + ("Obrigações Trabalhistas",), 0),
    ("2.1.02.002", "INSS a recolher", "C", "P", None, PC + ("Obrigações Trabalhistas",), 0),
    ("2.1.02.003", "FGTS a recolher", "C", "P", None, PC + ("Obrigações Trabalhistas",), 0),
    ("2.1.02.004", "Provisão de férias e 13º salário", "C", "P", None, PC + ("Obrigações Trabalhistas",), 0),
    ("2.1.03.001", "ICMS a recolher", "C", "P", None, PC + ("Obrigações Tributárias",), 0),
    ("2.1.03.002", "PIS e COFINS a recolher", "C", "P", None, PC + ("Obrigações Tributárias",), 0),
    ("2.1.03.003", "ISS a recolher", "C", "P", None, PC + ("Obrigações Tributárias",), 0),
    ("2.1.03.004", "IRPJ e CSLL a recolher", "C", "P", None, PC + ("Obrigações Tributárias",), 0),
    ("2.1.04.001", "Empréstimos e financiamentos (curto prazo)", "C", "P", None, PC + ("Empréstimos e Financiamentos",), 0),
    ("2.2.01.001", "Empréstimos e financiamentos (longo prazo)", "C", "P", None, PNC + ("Empréstimos e Financiamentos",), 0),
    ("2.2.02.001", "Parcelamentos tributários", "C", "P", None, PNC + ("Parcelamentos",), 0),
    ("2.3.01.001", "Capital social", "C", "L", None, PL + ("Capital Social",), 0),
    ("2.3.02.001", "Reserva legal", "C", "L", None, PL + ("Reservas",), 0),
    ("2.3.03.001", "Lucros ou prejuízos acumulados", "C", "L", None, PL + ("Lucros Acumulados",), 0),
    ("3.1.01.001", "Venda de mercadorias", "C", "R", ("RECEITA BRUTA", "VENDAS DE MERCADORIAS"), None, 0),
    ("3.1.01.002", "Venda de produtos fabricados", "C", "R", ("RECEITA BRUTA", "VENDAS DE PRODUTOS"), None, 0),
    ("3.1.01.003", "Prestação de serviços", "C", "R", ("RECEITA BRUTA", "RECEITA DE SERVIÇOS"), None, 0),
    ("3.2.01.001", "ICMS sobre vendas", "D", "R", ("DEDUÇÕES DA RECEITA BRUTA", "IMPOSTOS INCIDENTES S/ VENDAS"), None, 0),
    ("3.2.01.002", "PIS sobre faturamento", "D", "R", ("DEDUÇÕES DA RECEITA BRUTA", "IMPOSTOS INCIDENTES S/ VENDAS"), None, 0),
    ("3.2.01.003", "COFINS sobre faturamento", "D", "R", ("DEDUÇÕES DA RECEITA BRUTA", "IMPOSTOS INCIDENTES S/ VENDAS"), None, 0),
    ("3.2.01.004", "ISS sobre serviços", "D", "R", ("DEDUÇÕES DA RECEITA BRUTA", "IMPOSTOS INCIDENTES S/ VENDAS"), None, 0),
    ("3.2.02.001", "Devoluções de vendas", "D", "R", ("DEDUÇÕES DA RECEITA BRUTA", "DEVOLUÇÕES E ABATIMENTOS"), None, 0),
    ("3.2.02.002", "Descontos incondicionais concedidos", "D", "R", ("DEDUÇÕES DA RECEITA BRUTA", "DEVOLUÇÕES E ABATIMENTOS"), None, 0),
    ("4.1.01.001", "Custo das mercadorias vendidas", "D", "R", (CUSTO, "CUSTO DAS MERCADORIAS VENDIDAS"), None, 0),
    ("4.1.02.001", "Matéria-prima consumida", "D", "R", (CUSTO, "CUSTO DOS PRODUTOS VENDIDOS"), None, 0),
    ("4.1.02.002", "Mão de obra direta", "D", "R", (CUSTO, "MÃO DE OBRA DIRETA"), None, 1),
    ("4.1.02.003", "Gastos gerais de fabricação", "D", "R", (CUSTO, "CUSTO DOS PRODUTOS VENDIDOS"), None, 0),
    ("4.1.03.001", "Materiais aplicados nos serviços", "D", "R", (CUSTO, "CUSTO DOS SERVIÇOS PRESTADOS"), None, 0),
    ("4.1.03.002", "Serviços de terceiros", "D", "R", (CUSTO, "CUSTO DOS SERVIÇOS PRESTADOS"), None, 0),
    ("4.2.01.001", "Fretes sobre vendas", "D", "R", ("VARIÁVEIS DE VENDA", "FRETES S/ VENDAS"), None, 0),
    ("4.2.01.002", "Comissões sobre vendas", "D", "R", ("VARIÁVEIS DE VENDA", "COMISSÕES S/ VENDAS"), None, 0),
    ("4.3.01.001", "Salários e ordenados", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS C/ PESSOAL"), None, 1),
    ("4.3.01.002", "Horas extras", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS C/ PESSOAL"), None, 1),
    ("4.3.01.003", "Férias e 13º salário", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS C/ PESSOAL"), None, 1),
    ("4.3.01.004", "INSS patronal", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS C/ PESSOAL"), None, 1),
    ("4.3.01.005", "FGTS", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS C/ PESSOAL"), None, 1),
    ("4.3.01.006", "Benefícios (refeição e saúde)", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS C/ PESSOAL"), None, 1),
    ("4.3.01.007", "Pró-labore", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS C/ PESSOAL"), None, 1),
    ("4.4.01.001", "Aluguéis", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS ADMINISTRATIVAS"), None, 0),
    ("4.4.01.002", "Energia elétrica", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS ADMINISTRATIVAS"), None, 0),
    ("4.4.01.003", "Telefone e internet", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS ADMINISTRATIVAS"), None, 0),
    ("4.4.01.004", "Serviços contábeis e jurídicos", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS ADMINISTRATIVAS"), None, 0),
    ("4.4.01.005", "Material de escritório e limpeza", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS ADMINISTRATIVAS"), None, 0),
    ("4.4.01.006", "Manutenção e conservação", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS ADMINISTRATIVAS"), None, 0),
    ("4.4.01.007", "Sistemas e softwares", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS ADMINISTRATIVAS"), None, 0),
    ("4.5.01.001", "Propaganda e marketing", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS COMERCIAIS"), None, 0),
    ("4.5.01.002", "Viagens e representação", "D", "R", ("DESPESAS OPERACIONAIS", "DESPESAS COMERCIAIS"), None, 0),
    ("4.6.01.001", "Outras receitas operacionais", "C", "R", ("DESPESAS OPERACIONAIS", "OUTRAS RECEITAS / DESPESAS OPERACIONAIS"), None, 0),
    ("4.6.01.002", "Outras despesas operacionais", "D", "R", ("DESPESAS OPERACIONAIS", "OUTRAS RECEITAS / DESPESAS OPERACIONAIS"), None, 0),
    ("4.7.01.001", "Depreciação e amortização", "D", "R", ("DEPRECIAÇÃO E AMORTIZAÇÃO", "DEPRECIAÇÃO E AMORTIZAÇÃO"), None, 0),
    ("4.8.01.001", "Rendimentos de aplicações financeiras", "C", "R", ("RESULTADO FINANCEIRO LÍQUIDO", "RECEITAS FINANCEIRAS"), None, 0),
    ("4.8.01.002", "Descontos obtidos", "C", "R", ("RESULTADO FINANCEIRO LÍQUIDO", "RECEITAS FINANCEIRAS"), None, 0),
    ("4.8.02.001", "Juros sobre empréstimos", "D", "R", ("RESULTADO FINANCEIRO LÍQUIDO", "DESPESAS FINANCEIRAS"), None, 0),
    ("4.8.02.002", "Tarifas bancárias", "D", "R", ("RESULTADO FINANCEIRO LÍQUIDO", "DESPESAS FINANCEIRAS"), None, 0),
    ("4.8.02.003", "Descontos concedidos", "D", "R", ("RESULTADO FINANCEIRO LÍQUIDO", "DESPESAS FINANCEIRAS"), None, 0),
    ("4.9.01.001", "IRPJ", "D", "R", ("IMPOSTO DE RENDA / CONTRIBUIÇÃO SOCIAL", "IMPOSTO DE RENDA / CONTRIBUIÇÃO SOCIAL"), None, 0),
    ("4.9.01.002", "CSLL", "D", "R", ("IMPOSTO DE RENDA / CONTRIBUIÇÃO SOCIAL", "IMPOSTO DE RENDA / CONTRIBUIÇÃO SOCIAL"), None, 0),
]
C = {c[0]: c for c in CONTAS}

# Linhas da DRE na ordem (as calculadas vêm da aba "Contas Personalisadas")
LINHAS_BASE = ["RECEITA BRUTA", "DEDUÇÕES DA RECEITA BRUTA", CUSTO, "VARIÁVEIS DE VENDA", "DESPESAS OPERACIONAIS",
               "DEPRECIAÇÃO E AMORTIZAÇÃO", "RESULTADO FINANCEIRO LÍQUIDO", "IMPOSTO DE RENDA / CONTRIBUIÇÃO SOCIAL"]
CALCULADAS = [  # (linha calculada, linhas que compõem)
    ("RECEITA OPERACIONAL LÍQUIDA", ["RECEITA BRUTA", "DEDUÇÕES DA RECEITA BRUTA"]),
    ("LUCRO BRUTO", ["RECEITA BRUTA", "DEDUÇÕES DA RECEITA BRUTA", CUSTO]),
    ("MARGEM DE CONTRIBUIÇÃO", ["RECEITA BRUTA", "DEDUÇÕES DA RECEITA BRUTA", CUSTO, "VARIÁVEIS DE VENDA"]),
    ("EBITDA", ["RECEITA BRUTA", "DEDUÇÕES DA RECEITA BRUTA", CUSTO, "VARIÁVEIS DE VENDA", "DESPESAS OPERACIONAIS"]),
    ("EBITDA AJUSTADO", ["RECEITA BRUTA", "DEDUÇÕES DA RECEITA BRUTA", CUSTO, "VARIÁVEIS DE VENDA", "DESPESAS OPERACIONAIS"]),
    ("LUCRO/(PREJUÍZO) OPERACIONAL", ["RECEITA BRUTA", "DEDUÇÕES DA RECEITA BRUTA", CUSTO, "VARIÁVEIS DE VENDA", "DESPESAS OPERACIONAIS", "DEPRECIAÇÃO E AMORTIZAÇÃO"]),
    ("LUCRO ANTES DO IR / CSLL", ["RECEITA BRUTA", "DEDUÇÕES DA RECEITA BRUTA", CUSTO, "VARIÁVEIS DE VENDA", "DESPESAS OPERACIONAIS", "DEPRECIAÇÃO E AMORTIZAÇÃO", "RESULTADO FINANCEIRO LÍQUIDO"]),
    ("LUCRO/(PREJUÍZO) DO EXERCÍCIO", LINHAS_BASE),
]
PERCENTUAIS = [  # (linha, numerador, denominador)
    ("MARGEM BRUTA (%)", "LUCRO BRUTO", "RECEITA OPERACIONAL LÍQUIDA"),
    ("MARGEM DE CONTRIBUIÇÃO (%)", "MARGEM DE CONTRIBUIÇÃO", "RECEITA OPERACIONAL LÍQUIDA"),
    ("MARGEM EBITDA (%)", "EBITDA", "RECEITA OPERACIONAL LÍQUIDA"),
    ("MARGEM LÍQUIDA (%)", "LUCRO/(PREJUÍZO) DO EXERCÍCIO", "RECEITA OPERACIONAL LÍQUIDA"),
]
ORDEM_DRE = ["RECEITA BRUTA", "DEDUÇÕES DA RECEITA BRUTA", "RECEITA OPERACIONAL LÍQUIDA", CUSTO, "LUCRO BRUTO", "MARGEM BRUTA (%)",
             "VARIÁVEIS DE VENDA", "MARGEM DE CONTRIBUIÇÃO", "MARGEM DE CONTRIBUIÇÃO (%)", "DESPESAS OPERACIONAIS", "EBITDA", "MARGEM EBITDA (%)", "EBITDA AJUSTADO",
             "DEPRECIAÇÃO E AMORTIZAÇÃO", "LUCRO/(PREJUÍZO) OPERACIONAL", "RESULTADO FINANCEIRO LÍQUIDO", "LUCRO ANTES DO IR / CSLL",
             "IMPOSTO DE RENDA / CONTRIBUIÇÃO SOCIAL", "LUCRO/(PREJUÍZO) DO EXERCÍCIO", "MARGEM LÍQUIDA (%)"]
DESTAQUE = {"RECEITA OPERACIONAL LÍQUIDA", "LUCRO BRUTO", "MARGEM DE CONTRIBUIÇÃO", "EBITDA", "EBITDA AJUSTADO", "LUCRO/(PREJUÍZO) OPERACIONAL",
            "LUCRO ANTES DO IR / CSLL", "LUCRO/(PREJUÍZO) DO EXERCÍCIO"}

# ============================================================================ perfis
PERFIS = {
    "comercio": dict(pessoal=0.085, cresc=0.08, saz=[0.92, 0.88, 1.0, 0.97, 1.02, 0.98, 1.0, 1.01, 0.99, 1.04, 1.14, 1.24],
                     imp={"3.2.01.001": 0.105, "3.2.01.002": 0.0135, "3.2.01.003": 0.062}, receita="3.1.01.001",
                     custo={"4.1.01.001": 0.70}, dev=0.014, desc=0.004, frete=0.026, comis=0.022,
                     adm={"4.4.01.001": 0.011, "4.4.01.002": 0.004, "4.4.01.003": 0.0015, "4.4.01.004": 0.0025, "4.4.01.005": 0.0015, "4.4.01.006": 0.0025, "4.4.01.007": 0.002},
                     com={"4.5.01.001": 0.007, "4.5.01.002": 0.0025}, pmr=38, giro=50, pmp=36, imob=2.6, capex=0.005, divida=1.4, capital=2.0, estoque="1.1.03.001"),
    "servicos": dict(pessoal=0.50, cresc=0.12, saz=[0.9, 0.96, 1.0, 1.0, 1.01, 1.0, 0.99, 1.02, 1.01, 1.02, 1.03, 1.06],
                     imp={"3.2.01.004": 0.05, "3.2.01.002": 0.0065, "3.2.01.003": 0.03}, receita="3.1.01.003",
                     custo={"4.1.03.001": 0.05, "4.1.03.002": 0.15}, dev=0.003, desc=0.002, frete=0.0, comis=0.03,
                     adm={"4.4.01.001": 0.022, "4.4.01.002": 0.004, "4.4.01.003": 0.006, "4.4.01.004": 0.004, "4.4.01.005": 0.002, "4.4.01.006": 0.002, "4.4.01.007": 0.012},
                     com={"4.5.01.001": 0.014, "4.5.01.002": 0.005}, pmr=30, giro=0, pmp=25, imob=1.1, capex=0.006, divida=0.5, capital=1.2, estoque=None),
    "industria": dict(pessoal=0.14, cresc=0.05, saz=[0.94, 0.95, 1.01, 1.0, 1.03, 1.0, 1.02, 1.03, 1.01, 1.03, 1.02, 0.96],
                      imp={"3.2.01.001": 0.11, "3.2.01.002": 0.014, "3.2.01.003": 0.064}, receita="3.1.01.002",
                      custo={"4.1.02.001": 0.50, "4.1.02.003": 0.055}, dev=0.011, desc=0.003, frete=0.03, comis=0.015,
                      adm={"4.4.01.001": 0.006, "4.4.01.002": 0.013, "4.4.01.003": 0.001, "4.4.01.004": 0.002, "4.4.01.005": 0.001, "4.4.01.006": 0.004, "4.4.01.007": 0.0015},
                      com={"4.5.01.001": 0.004, "4.5.01.002": 0.002}, pmr=52, giro=62, pmp=40, imob=6.0, capex=0.011, divida=2.0, capital=4.5, estoque="1.1.03.002"),
}
DEPTOS = {  # depto: (peso, faixa salarial, é custo?, funções)
    "comercio": {"Comercial": (0.30, (2600, 6200), False, ["Vendedor interno", "Vendedor externo", "Supervisor de vendas"]),
                 "Logística": (0.34, (1950, 3300), False, ["Auxiliar de logística", "Conferente", "Motorista", "Líder de expedição"]),
                 "Administrativo": (0.14, (2800, 6800), False, ["Assistente administrativo", "Analista administrativo"]),
                 "Financeiro": (0.10, (3200, 8500), False, ["Assistente financeiro", "Analista financeiro", "Coordenador financeiro"]),
                 "RH": (0.05, (3000, 6500), False, ["Analista de RH", "Assistente de departamento pessoal"]),
                 "TI": (0.07, (4200, 9800), False, ["Analista de suporte", "Analista de sistemas"])},
    "servicos": {"Operações": (0.58, (3200, 9500), True, ["Analista de dados", "Desenvolvedor", "Consultor", "Líder técnico"]),
                 "Comercial": (0.14, (3500, 8000), False, ["Executivo de contas", "Pré-vendas"]),
                 "Administrativo": (0.12, (2800, 6500), False, ["Assistente administrativo", "Analista financeiro"]),
                 "RH": (0.06, (3200, 7000), False, ["Analista de RH", "Recrutador"]),
                 "TI": (0.10, (4500, 10500), False, ["Analista de infraestrutura", "Analista de segurança"])},
    "industria": {"Produção": (0.56, (1950, 3900), True, ["Operador de máquinas", "Auxiliar de produção", "Líder de produção", "Supervisor de produção"]),
                  "Manutenção": (0.08, (2600, 5800), True, ["Mecânico de manutenção", "Eletricista industrial"]),
                  "Logística": (0.12, (2000, 3500), False, ["Auxiliar de logística", "Operador de empilhadeira", "Motorista"]),
                  "Administrativo": (0.10, (2900, 7000), False, ["Assistente administrativo", "Analista de custos"]),
                  "Comercial": (0.07, (3000, 7500), False, ["Vendedor técnico", "Assistente comercial"]),
                  "RH": (0.03, (3000, 6500), False, ["Analista de RH", "Técnico de segurança do trabalho"]),
                  "TI": (0.04, (4200, 9000), False, ["Analista de suporte"])},
}

# ============================================================================ RH (folha)
NOMES_F = ["Ana", "Beatriz", "Camila", "Daniela", "Eduarda", "Fernanda", "Gabriela", "Helena", "Isabela", "Juliana", "Larissa", "Mariana", "Natália", "Patrícia", "Renata", "Sabrina", "Tatiane", "Vanessa", "Yasmin", "Aline", "Bruna", "Carla", "Débora", "Elaine", "Flávia"]
NOMES_M = ["André", "Bruno", "Carlos", "Diego", "Eduardo", "Felipe", "Gustavo", "Henrique", "Igor", "João", "Leonardo", "Marcelo", "Nicolas", "Otávio", "Paulo", "Rafael", "Samuel", "Thiago", "Vinícius", "Wesley", "Alex", "Caio", "Daniel", "Fábio", "Gabriel"]
SOBRENOMES = ["Almeida", "Barbosa", "Cardoso", "Carvalho", "Castro", "Costa", "Dias", "Fernandes", "Ferreira", "Gomes", "Lima", "Martins", "Melo", "Moreira", "Nunes", "Oliveira", "Pereira", "Ribeiro", "Rocha", "Santos", "Silva", "Souza", "Teixeira", "Vieira", "Araújo"]
EVENTOS = [  # idevento, nome, código, tipo (P provento, D desconto, I informativo/encargo)
    (1, "Salário", "001", "P"), (2, "Horas extras 50%", "002", "P"), (3, "Férias + 1/3", "003", "P"), (4, "13º salário", "004", "P"),
    (5, "Verbas rescisórias", "005", "P"), (101, "INSS", "101", "D"), (102, "IRRF", "102", "D"), (103, "Vale-transporte", "103", "D"),
    (201, "FGTS", "201", "I"), (202, "INSS patronal", "202", "I"), (203, "Benefícios (refeição e saúde)", "203", "I"),
]


def inss(s):
    faixas = [(1518, 0.075), (2793.88, 0.09), (4190.83, 0.12), (8157.41, 0.14)]
    tot, ant = 0.0, 0.0
    for teto, a in faixas:
        if s > ant:
            tot += (min(s, teto) - ant) * a
        ant = teto
    return round(tot, 2)


def irrf(base):
    if base <= 2428.8:
        return 0.0
    for teto, a, ded in [(2826.65, 0.075, 182.16), (3751.05, 0.15, 394.16), (4664.68, 0.225, 675.49), (1e12, 0.275, 908.73)]:
        if base <= teto:
            return round(max(0, base * a - ded), 2)
    return 0.0


funcionarios, dependentes, movs = [], [], []
folha = {}  # (MatrizCod, EmpresaCod, k) -> dict de valores para a DRE
id_func, id_hist, id_dep = 1000, 1, 1
for (mc, ec, nome, _, ramo, perfil, escala, hc, cidade, uf) in EMPRESAS:
    id_emp = mc * 100 + ec
    deptos = DEPTOS[perfil]
    ativos = []

    def novo(adm):
        global id_func
        id_func += 1
        dep = random.choices(list(deptos), [v[0] for v in deptos.values()])[0]
        peso, (smin, smax), custo, funcs = deptos[dep]
        sexo = random.choice("MF")
        nome_p = f"{random.choice(NOMES_M if sexo == 'M' else NOMES_F)} {random.choice(SOBRENOMES)} {random.choice(SOBRENOMES)}"
        nasc = date(random.randint(1965, 2004), random.randint(1, 12), random.randint(1, 28))
        sal = round(random.triangular(smin, smax, smin + (smax - smin) * 0.3), -1)
        f = dict(ID_EMP=id_emp, idfuncionario=id_func, cdchamada=f"{id_func - 1000:05d}", nmfuncionario=nome_p, nmcidade=cidade, cduf=uf,
                 nrcep="00000-000", dtnascimento=nasc, tpestadocivil=random.choice(["Solteiro(a)", "Casado(a)", "Casado(a)", "Divorciado(a)"]),
                 tpsexo=sexo, nmnacionalidade="Brasileira", dtadmissao=adm, dtdemissao=None, tpcausademissao="", nrcpf="000.000.000-00",
                 tpcategoria="Empregado", tpadmissao="Admissão", tpvinculo="CLT", iddepartamento=list(deptos).index(dep) + 1,
                 nmdepartamento=dep, idfuncao=funcs.index(random.choice(funcs)) + 1, nmfuncao=random.choice(funcs), vlsalariobase=sal,
                 custo=custo, ferias_mes=random.randint(1, 12))
        funcionarios.append(f)
        for _ in range(random.choice([0, 0, 1, 1, 2, 3])):
            global id_dep
            id_dep += 1
            dependentes.append(dict(ID_EMP=id_emp, idfuncionario=f["idfuncionario"], iddependente=id_dep, cdchamada=f"{id_dep:05d}",
                                    nmdependente=f"{random.choice(NOMES_M + NOMES_F)} {nome_p.split()[-1]}", tprelacao=random.choice(["Filho(a)", "Cônjuge"]),
                                    tptipo="Dependente IR", dtnascimento=date(random.randint(1975, 2024), random.randint(1, 12), random.randint(1, 28)), nrcpf="000.000.000-00"))
        return f

    for _ in range(hc):  # quadro inicial, admitido antes de 2023
        ativos.append(novo(date(random.randint(2012, 2022), random.randint(1, 12), random.randint(1, 28))))
    for k in range(N_MESES):
        d0, d1 = mes(k), fim_mes(mes(k))
        alvo = hc * (1 + (PERFIS[perfil]["cresc"] * 0.6) * k / 12)
        # desligamentos (cerca de 1,6% ao mês) e admissões para perseguir o quadro-alvo
        for f in list(ativos):
            if random.random() < 0.016:
                f["dtdemissao"] = d0 + timedelta(days=random.randint(0, 27))
                f["tpcausademissao"] = random.choice(["Pedido de demissão", "Dispensa sem justa causa", "Término de contrato"])
                ativos.remove(f)
        while len(ativos) < round(alvo):
            ativos.append(novo(d0 + timedelta(days=random.randint(0, 20))))
        if d0.month == 5:  # dissídio
            for f in ativos:
                f["vlsalariobase"] = round(f["vlsalariobase"] * 1.055, -1)
        acc = {"sal_c": 0, "sal_d": 0, "he_c": 0, "he_d": 0, "fer_c": 0, "fer_d": 0, "inss_c": 0, "inss_d": 0, "fgts_c": 0, "fgts_d": 0,
               "ben_c": 0, "ben_d": 0, "liquido": 0, "inss_rec": 0, "fgts_rec": 0, "headcount": 0}
        mov_mes = [f for f in funcionarios if f["ID_EMP"] == id_emp and f["dtadmissao"] <= d1 and (f["dtdemissao"] is None or f["dtdemissao"] >= d0)]
        for f in mov_mes:
            dias = (min(d1, f["dtdemissao"] or d1) - max(d0, f["dtadmissao"])).days + 1
            prop = min(1.0, dias / (d1.day))
            sal = round(f["vlsalariobase"] * prop, 2)
            he = round(f["vlsalariobase"] / 220 * 1.5 * random.randint(4, 22), 2) if (f["custo"] or f["nmdepartamento"] == "Logística") and random.random() < 0.35 else 0.0
            fer = round(f["vlsalariobase"] * 4 / 3, 2) if d0.month == f["ferias_mes"] and f["dtadmissao"] < date(d0.year - 1, d0.month, 1) else 0.0
            dec = round(f["vlsalariobase"] / 2, 2) if d0.month in (11, 12) else 0.0
            resc = round(f["vlsalariobase"] * random.uniform(0.6, 2.2), 2) if f["dtdemissao"] and d0 <= f["dtdemissao"] <= d1 else 0.0
            bruto = sal + he + fer + dec + resc
            v_inss, v_irrf = inss(bruto), irrf(bruto - inss(bruto))
            vt = round(sal * 0.06, 2) if f["vlsalariobase"] < 4500 else 0.0
            fgts, patr, ben = round(bruto * 0.08, 2), round(bruto * 0.268, 2), round(620 * prop + (380 if random.random() < 0.7 else 0), 2)
            sx = "c" if f["custo"] else "d"
            acc["sal_" + sx] += sal + resc
            acc["he_" + sx] += he
            acc["fer_" + sx] += fer + dec
            acc["inss_" + sx] += patr
            acc["fgts_" + sx] += fgts
            acc["ben_" + sx] += ben
            acc["liquido"] += bruto - v_inss - v_irrf - vt
            acc["inss_rec"] += v_inss + patr
            acc["fgts_rec"] += fgts
            acc["headcount"] += 1
            pag = d1 + timedelta(days=5)
            for ev, val, base in [(1, sal, f["vlsalariobase"]), (2, he, f["vlsalariobase"]), (3, fer, f["vlsalariobase"]), (4, dec, f["vlsalariobase"]),
                                  (5, resc, f["vlsalariobase"]), (101, v_inss, bruto), (102, v_irrf, bruto - v_inss), (103, vt, sal),
                                  (201, fgts, bruto), (202, patr, bruto), (203, ben, 0)]:
                if val <= 0:
                    continue
                e = next(x for x in EVENTOS if x[0] == ev)
                movs.append(dict(ID_EMP=id_emp, idfuncionario=f["idfuncionario"], idhistorico=id_hist, idevento=ev, dtinicial=d0, dtfinal=d1,
                                 dtpagamento=pag, iddepartamento=f["iddepartamento"], vlsalariofuncionario=f["vlsalariobase"], tpevento=e[3],
                                 nrdependentes=sum(1 for x in dependentes if x["idfuncionario"] == f["idfuncionario"]), vladicionalfixos=0,
                                 vlmaiorremuneracao=bruto, vlremuneracao=bruto, stpagamento="Pago", vlevento=round(val, 2), vlbaseevento=round(base, 2),
                                 vlbaseeventobruto=round(bruto, 2), ststatus="Calculado", nmdepartamento=f["nmdepartamento"],
                                 cdclassifdepartamento=f"{f['iddepartamento']:02d}", nmevento=e[1]))
                id_hist += 1
        folha[(mc, ec, k)] = {kk: round(v, 2) for kk, v in acc.items()}

# ============================================================================ contabilidade
def ruido(a=0.05):
    return 1 + random.uniform(-a, a)


balancetes = {m[0]: [] for m in MATRIZES}
conferencia = {}
for (mc, ec, nome, planilha, ramo, perfil, escala, hc, cidade, uf) in EMPRESAS:
    P = PERFIS[perfil]
    # receita do 1º mês calibrada pela folha (o peso do pessoal fica no alvo do perfil)
    f0 = folha[(mc, ec, 0)]
    folha_total0 = sum(f0[kk] for kk in ("sal_c", "sal_d", "he_c", "he_d", "fer_c", "fer_d", "inss_c", "inss_d", "fgts_c", "fgts_d", "ben_c", "ben_d"))
    rb_base = folha_total0 / P["pessoal"] / P["saz"][0]
    prolabore = round(rb_base * 0.006 * escala ** 0.3, -2)
    S_prev = None
    lucro_ano, lucro_ano_ant = 0.0, 0.0
    divida = rb_base * P["divida"]
    imob_bruto = rb_base * P["imob"]
    dep_acum = imob_bruto * 0.35
    lucros_acum = None
    reserva = rb_base * 0.08
    conf = conferencia.setdefault(nome, {})
    for k in range(N_MESES):
        d0 = mes(k)
        choque = 0.86 if (perfil == "industria" and date(2024, 4, 1) <= d0 <= date(2024, 7, 1)) else 1.0
        rb = rb_base * P["saz"][d0.month - 1] * (1 + P["cresc"]) ** (k / 12) * ruido(0.05) * choque
        R = {}  # resultado: conta -> valor positivo
        R[P["receita"]] = rb
        if perfil == "comercio" and ec == 1:
            R["3.1.01.003"] = rb * 0.015  # um pouco de serviço (montagem/entrega)
        rb_tot = sum(R.values())
        for c, a in P["imp"].items():
            R[c] = rb_tot * a * ruido(0.02)
        R["3.2.02.001"] = rb_tot * P["dev"] * ruido(0.35)
        R["3.2.02.002"] = rb_tot * P["desc"] * ruido(0.3)
        rl = rb_tot - sum(R[c] for c in R if c.startswith("3.2"))
        margem_choque = 1.025 if choque < 1 else 1.0
        for c, a in P["custo"].items():
            R[c] = rl * a * ruido(0.025) * margem_choque
        fo = folha[(mc, ec, k)]
        if fo["sal_c"] + fo["he_c"] + fo["fer_c"] + fo["inss_c"] + fo["fgts_c"] + fo["ben_c"] > 0:
            R["4.1.02.002"] = fo["sal_c"] + fo["he_c"] + fo["fer_c"] + fo["inss_c"] + fo["fgts_c"] + fo["ben_c"]
        R["4.2.01.001"] = rb_tot * P["frete"] * ruido(0.08)
        R["4.2.01.002"] = rb_tot * P["comis"] * ruido(0.08)
        R["4.3.01.001"], R["4.3.01.002"], R["4.3.01.003"] = fo["sal_d"], fo["he_d"], fo["fer_d"]
        R["4.3.01.004"], R["4.3.01.005"], R["4.3.01.006"] = fo["inss_d"], fo["fgts_d"], fo["ben_d"]
        R["4.3.01.007"] = prolabore * (1.06 ** (k // 12))
        for c, a in {**P["adm"], **P["com"]}.items():
            R[c] = rb_base * a * (1 + P["cresc"] * 0.5) ** (k / 12) * ruido(0.12)
        R["4.6.01.001"] = rb_base * 0.0012 * ruido(0.6)
        R["4.6.01.002"] = rb_base * 0.002 * ruido(0.6)
        R["4.7.01.001"] = imob_bruto * 0.10 / 12
        # financeiro (usa saldos do mês anterior)
        aplic = (S_prev or {}).get("1.1.01.003", rb_base * 0.6)
        R["4.8.01.001"] = aplic * 0.0085
        R["4.8.01.002"] = rb_tot * 0.0012 * ruido(0.3)
        R["4.8.02.001"] = divida * 0.011
        R["4.8.02.002"] = rb_tot * 0.0005 * ruido(0.2)
        R["4.8.02.003"] = rb_tot * 0.0018 * ruido(0.3)
        receitas = sum(v for c, v in R.items() if C[c][2] == "C")
        despesas = sum(v for c, v in R.items() if C[c][2] == "D")
        lair = receitas - despesas
        R["4.9.01.001"] = max(0.0, lair) * 0.25
        R["4.9.01.002"] = max(0.0, lair) * 0.09
        resultado = lair - R["4.9.01.001"] - R["4.9.01.002"]
        R = {c: round(v, 2) for c, v in R.items() if v > 0.004}

        # ---------------- balanço (saldos naturais, positivos)
        custo_merc = sum(R.get(c, 0) for c in ("4.1.01.001", "4.1.02.001", "4.1.02.003", "4.1.03.001"))
        S = {}
        S["1.1.02.001"] = rb_tot * P["pmr"] / 30 * ruido(0.04)
        S["1.1.02.002"] = S["1.1.02.001"] * 0.018
        if P["estoque"]:
            S[P["estoque"]] = custo_merc * P["giro"] / 30 * ruido(0.06)
            if perfil == "industria":
                S["1.1.03.003"] = custo_merc * 0.35 * ruido(0.08)
        S["1.1.04.001"] = rb_tot * (0.012 if perfil != "servicos" else 0.0) * ruido(0.2)
        S["1.1.04.002"] = rb_tot * 0.004 * ruido(0.2)
        S["1.1.05.001"] = rb_base * 0.004
        S["1.2.01.001"] = rb_base * 0.05 * (1 + 0.01 * k)
        capex = rb_tot * P["capex"] * ruido(0.5)
        imob_bruto += capex
        dep_acum += R["4.7.01.001"]
        S["1.3.01.001"] = imob_bruto * (0.62 if perfil == "industria" else 0.25)
        S["1.3.01.002"] = imob_bruto * (0.12 if perfil == "industria" else 0.4)
        S["1.3.01.003"] = imob_bruto * (0.1 if perfil == "industria" else 0.2)
        S["1.3.01.004"] = imob_bruto - S["1.3.01.001"] - S["1.3.01.002"] - S["1.3.01.003"]
        S["1.3.01.009"] = dep_acum
        S["1.3.02.001"] = rb_base * 0.08
        estoque_ant = sum((S_prev or {}).get(c, S.get(c, 0)) for c in ("1.1.03.001", "1.1.03.002", "1.1.03.003"))
        compras = custo_merc + sum(S.get(c, 0) for c in ("1.1.03.001", "1.1.03.002", "1.1.03.003")) - estoque_ant
        S["2.1.01.001"] = max(compras, custo_merc * 0.5) * P["pmp"] / 30 * ruido(0.05) + sum(R.get(c, 0) for c in P["adm"]) * 0.4
        S["2.1.02.001"] = fo["liquido"]
        S["2.1.02.002"] = fo["inss_rec"]
        S["2.1.02.003"] = fo["fgts_rec"]
        S["2.1.02.004"] = (fo["sal_c"] + fo["sal_d"]) * 0.111 * (d0.month % 12)
        S["2.1.03.001"] = max(0.0, R.get("3.2.01.001", 0) - S["1.1.04.001"] * 0.6)
        S["2.1.03.002"] = R.get("3.2.01.002", 0) + R.get("3.2.01.003", 0)
        S["2.1.03.003"] = R.get("3.2.01.004", 0)
        S["2.1.03.004"] = R["4.9.01.001"] + R["4.9.01.002"] if "4.9.01.001" in R else 0.0
        divida *= 0.982  # amortização
        S["2.2.02.001"] = rb_base * 0.06 * max(0.2, 1 - k / 60)
        S["2.3.01.001"] = rb_base * P["capital"]
        # resultado do ano e destinações
        if d0.month == 1:
            lucro_ano_ant, lucro_ano = lucro_ano, 0.0
        lucro_ano += resultado
        if lucros_acum is None:
            lucros_acum = 0.0
        lucros_acum += resultado
        if d0.month in (4, 10) and lucro_ano_ant > 0:  # dividendos: 60% em abril e 25% em outubro
            lucros_acum -= lucro_ano_ant * (0.6 if d0.month == 4 else 0.25)
        if d0.month == 12 and lucro_ano > 0:  # reserva legal
            reserva += lucro_ano * 0.05
            lucros_acum -= lucro_ano * 0.05
        S["2.3.02.001"] = reserva

        def ativo_sem_caixa():
            return (sum(v for c, v in S.items() if C[c][3] == "A" and C[c][2] == "D" and not c.startswith("1.1.01"))
                    - sum(v for c, v in S.items() if C[c][3] == "A" and C[c][2] == "C"))

        def passivo_mais_pl():
            return sum(v for c, v in S.items() if C[c][3] == "P") + divida + S["2.3.01.001"] + reserva + lucros_acum

        if k == 0:  # abertura: os lucros acumulados fecham o balanço com um caixa inicial saudável
            lucros_acum += rb_base * 0.8 - (passivo_mais_pl() - ativo_sem_caixa())
        S["2.3.03.001"] = lucros_acum
        caixa = passivo_mais_pl() - ativo_sem_caixa()
        minimo, teto = rb_tot * 0.35, rb_tot * 0.9
        if caixa < minimo:  # capta empréstimo para manter o caixa mínimo
            divida += (minimo - caixa) * 1.15
            caixa = minimo * 1.15
        elif caixa > teto and divida > 0:  # sobra de caixa antecipa a dívida
            pago = min(divida, caixa - teto)
            divida -= pago
            caixa -= pago
        S["2.1.04.001"] = divida * 0.32
        S["2.2.01.001"] = divida * 0.68
        S["1.1.01.001"] = caixa * 0.015
        S["1.1.01.002"] = caixa * 0.30
        S["1.1.01.003"] = caixa - S["1.1.01.001"] - S["1.1.01.002"]
        S = {c: round(v, 2) for c, v in S.items()}
        # ajuste de centavos no caixa para o balanço fechar exatamente
        ativo = sum(v for c, v in S.items() if C[c][3] == "A" and C[c][2] == "D") - sum(v for c, v in S.items() if C[c][3] == "A" and C[c][2] == "C")
        pas_pl = sum(v for c, v in S.items() if C[c][3] in ("P", "L"))
        S["1.1.01.003"] = round(S["1.1.01.003"] + (pas_pl - ativo), 2)

        # ---------------- linhas do balancete
        def sdeb(c, v):  # saldo com sinal (devedor positivo)
            return v if C[c][2] == "D" else -v

        giro = {"1.1.01.002": rb_tot * 0.9, "1.1.01.003": rb_tot * 0.2, "1.1.02.001": rb_tot, "2.1.01.001": compras if compras > 0 else 0,
                "2.1.02.001": fo["liquido"], "2.1.02.002": fo["inss_rec"], "2.1.02.003": fo["fgts_rec"]}
        linhas = []
        for c in [x[0] for x in CONTAS if x[3] != "R"]:
            s1 = sdeb(c, S.get(c, 0.0))
            s0 = sdeb(c, (S_prev or {}).get(c, 0.0)) if S_prev is not None else s1
            if S_prev is None:
                s0 = round(s1 * 0.97, 2) if c not in ("2.3.03.001",) else s1  # saldo inicial de abertura
            if abs(s1) < 0.005 and abs(s0) < 0.005:
                continue
            delta = round(s1 - s0, 2)
            t = round(giro.get(c, 0.0), 2)
            deb, cre = round(t + max(delta, 0), 2), round(t + max(-delta, 0), 2)
            grupo_ativo = C[c][3] == "A"
            bd = s1 if grupo_ativo else -s1
            linhas.append([c, C[c][1], s0, deb, cre, s1, bd])
        for c in [x[0] for x in CONTAS if x[3] == "R"]:
            v = R.get(c, 0.0)
            if v <= 0:
                continue
            # resultado apurado no mês: o lançamento de encerramento zera a conta
            bd = v if C[c][2] == "C" else -v
            linhas.append([c, C[c][1], 0.0, v, v, 0.0, round(bd, 2)])
        # no 1º mês o saldo inicial é sintético: equilibra a abertura pela conta de lucros acumulados
        if S_prev is None:
            dif = round(sum(l[2] for l in linhas), 2)
            for l in linhas:
                if l[0] == "2.3.03.001":
                    l[2] = round(l[2] - dif, 2)
                    l[3] = round(l[3] + max(-(l[5] - l[2]) * 0, 0), 2)
                    delta = round(l[5] - l[2], 2)
                    l[3], l[4] = round(max(delta, 0), 2), round(max(-delta, 0), 2)
        tot_d, tot_c = round(sum(l[3] for l in linhas), 2), round(sum(l[4] for l in linhas), 2)
        validacao = "OK" if abs(tot_d - tot_c) < 1 else f"DIFERENÇA {tot_d - tot_c:.2f}"
        for l in linhas:
            balancetes[mc].append([planilha, l[0], l[1], round(l[2], 2), round(l[3], 2), round(l[4], 2), round(l[5], 2), d0, round(l[6], 2), validacao])
        S_prev = S
        # conferência anual
        ano = str(d0.year)
        a = conf.setdefault(ano, dict(receita_bruta=0, receita_liquida=0, ebitda=0, lucro_liquido=0))
        dep = R.get("4.7.01.001", 0)
        fin = sum(v if C[c][2] == "C" else -v for c, v in R.items() if c.startswith("4.8"))
        ir = R.get("4.9.01.001", 0) + R.get("4.9.01.002", 0)
        a["receita_bruta"] += sum(v for c, v in R.items() if c.startswith("3.1"))
        a["receita_liquida"] += rl
        a["lucro_liquido"] += resultado
        a["ebitda"] += resultado + ir - fin + dep
        a["ebitda_ajustado"] = a.get("ebitda_ajustado", 0) + resultado + ir - fin + dep + R.get("4.3.01.007", 0) + R.get("4.6.01.002", 0)
        if k == N_MESES - 1:
            conf["saldo_nov_2026"] = dict(ativo_total=round(ativo, 2), patrimonio_liquido=round(sum(v for c, v in S.items() if C[c][3] == "L"), 2),
                                          liquidez_corrente=round((sum(v for c, v in S.items() if c.startswith("1.1") and C[c][2] == "D") - sum(v for c, v in S.items() if c.startswith("1.1") and C[c][2] == "C")) / sum(v for c, v in S.items() if c.startswith("2.1")), 2),  # ativo circulante líquido da provisão
                                          validacao=validacao)
    for ano, a in conf.items():
        if ano.isdigit():
            for kk in a:
                a[kk] = round(a[kk], 2)

# ============================================================================ gravação: classificação (mesma estrutura da original)
cab_fill = PatternFill("solid", fgColor="1F2937")


def aba(wb, nome, cab, linhas, cab2=None):
    ws = wb.create_sheet(nome)
    if cab2:
        ws.append(cab2)
    ws.append(cab)
    for r in linhas:
        ws.append(r)
    for cell in ws[2 if cab2 else 1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = cab_fill
    return ws


wb = Workbook()
wb.remove(wb.active)
aba(wb, "Matriz", ["Matriz", "MatrizCod"], [[n, c] for c, n in MATRIZES])
# Segmento vazio = origem "Planilha" (no projeto original, Segmento preenchido indica origem ERP)
aba(wb, "Empresa", ["MatrizCod", "EmpresaCod", "Empresa", "Segmento", "Ramo"], [[e[0], e[1], e[2], None, e[4]] for e in EMPRESAS])
aba(wb, "PlanoContas", ["CodContabil", "Descricao", "Natureza", "Grupo"], [[c[0], c[1], c[2], {"A": "Ativo", "P": "Passivo", "L": "Patrimônio Líquido", "R": "Resultado"}[c[3]]] for c in CONTAS])
ordem_n1 = {l: i + 1 for i, l in enumerate(ORDEM_DRE)}
linhas_dre = []
for e in EMPRESAS:
    for c in CONTAS:
        if not c[4]:
            continue
        n1, n2 = c[4]
        linhas_dre.append(["Planilha", e[0], e[1], n1, n2, c[1].upper(), None, None, c[0], ordem_n1[n1], c[6], None, None, None, "S", None, None])
aba(wb, "DRE_PlanoContas", ["Origem", "MatrizCod", "EmpresaCod", "Nivel1", "Nivel2", "Nivel3", "Nivel4", "Nivel5", "NumeroConta", "Classificação",
                            "FlagDespesaPessoal", "DRE_Sinal_Orc", "DRE_Formato", "DRE_Cor", "DRE_Visivel", "DRE_Nvisivel", "DRE_Orc"], linhas_dre)
linhas_bal = []
for e in EMPRESAS:
    for i, c in enumerate([x for x in CONTAS if x[5]]):
        n1, n2, n3 = c[5]
        linhas_bal.append(["Planilha", e[0], e[1], c[0], n1, n2, n3, i + 1, 1, None, 0])
aba(wb, "Demonstrativo_Classificação", ["Origem", "MatrizCod", "EmpresaCod", "Cód. Contabil", "Nivel1", "Nivel2", "Nivel3", "Classificação",
                                         "Demonstrativo_Sinal", "Demonstrativo_Formato", "FlagContasCompensacao"], linhas_bal)
# Contas Personalisadas: 2 linhas de cabeçalho, mesma disposição da planilha original
comp, perc = [], []
for e in EMPRESAS:
    for linha, partes in CALCULADAS:
        for p in partes:
            comp.append([e[0], e[1], linha.title(), p.title(), "TODAS", "TODAS", "TODAS", None, 1, None, None])
    for linha, num, den in PERCENTUAIS:
        perc.append([e[0], e[1], linha, num, None, 1, den, None, 1])
rows = []
for i in range(max(len(comp), len(perc))):
    a = comp[i] if i < len(comp) else [None] * 11
    b = perc[i] if i < len(perc) else [None] * 9
    rows.append(a + [None] + b)
aba(wb, "Contas Personalisadas",
    ["MatrizCod", "EmpresaCod", "Descricao do calculo Nivel 1", "Contas Nivel 1", "Contas Nivel 2", "Contas Nivel 3", "Contas Nivel 4", "Contas Nivel 5",
     "Multiplicador", "Troca", "TrocaDescNivel1ContasPersonalizadas", None, "Matriz %", "Empresa %", "Descricao do calculo Nivel 1", "Numerador",
     "Contas Nivel 2", "Multiplicador Numerador", "Denominador", "Contas Nivel 2", "Multiplicador Denominador"],
    rows, cab2=["Contas de composição"] + [None] * 11 + ["Contas de Percentual"])
CORES = {"RECEITA BRUTA": "#2F5BFF", "RECEITA OPERACIONAL LÍQUIDA": "#2F5BFF", "LUCRO BRUTO": "#16A6B5", "MARGEM DE CONTRIBUIÇÃO": "#16A6B5",
         "EBITDA": "#5B3BFF", "EBITDA AJUSTADO": "#5B3BFF", "LUCRO/(PREJUÍZO) OPERACIONAL": "#5B3BFF", "LUCRO ANTES DO IR / CSLL": "#5B3BFF", "LUCRO/(PREJUÍZO) DO EXERCÍCIO": "#0E9F6E"}
ordn, n2s = [], []
for e in EMPRESAS:
    for l in ORDEM_DRE:
        ordn.append([e[0], e[1], l.title(), ordem_n1[l], CORES.get(l)])
    for i, n2 in enumerate(dict.fromkeys(c[4][1] for c in CONTAS if c[4])):
        n2s.append([e[0], e[1], n2.title(), i + 1])
rows = [(ordn[i] if i < len(ordn) else [None] * 5) + (n2s[i] if i < len(n2s) else [None] * 4) for i in range(max(len(ordn), len(n2s)))]
aba(wb, "Ordenação", ["MatrizOrdenacaoNivel1", "EmpresaOrdenacaoNivel1", "Nivel 1", "Ordenacao 1", "Cor", "MatrizOrdenacaoNivel2", "EmpresaOrdenacaoNivel2", "Nivel 2", "Ordenacao 2"], rows)
# Multiplicador: uma regra de cada tipo (todas neutras, valor 1), para exercitar todos os ramos do script
aba(wb, "Multiplicador", ["MatrizCod", "EmpresaCod", "Nivel 1", "Nivel 2", "Nivel 3", "Nivel 4", "Nivel 5", "Multiplicador"], [
    [1, 1, "RECEITA BRUTA", "TODAS", "TODAS", "TODAS", "TODAS", 1],
    [1, 1, "DEDUÇÕES DA RECEITA BRUTA", "IMPOSTOS INCIDENTES S/ VENDAS", "TODAS", "TODAS", "TODAS", 1],
    [1, 1, CUSTO, "CUSTO DAS MERCADORIAS VENDIDAS", "CUSTO DAS MERCADORIAS VENDIDAS", "TODAS", "TODAS", 1],
    [1, 1, "DESPESAS OPERACIONAIS", "DESPESAS ADMINISTRATIVAS", "ALUGUÉIS", None, None, 1]])
ebitda_aj = []
for e in EMPRESAS:
    # Multiplicador -1: a despesa (BD negativo) volta somando no EBITDA ajustado
    ebitda_aj.append([e[0], e[1], "SOMA", -1, "EBITDA AJUSTADO", "(+) PRÓ-LABORE DOS SÓCIOS", "PRÓ-LABORE", None, "4.3.01.007"])
    ebitda_aj.append([e[0], e[1], "SOMA", -1, "EBITDA AJUSTADO", "(+) DESPESAS NÃO RECORRENTES", "OUTRAS DESPESAS OPERACIONAIS", None, "4.6.01.002"])
aba(wb, "EBITDA Ajustado", ["MatrizCod", "EmpresaCod", "TipoCalculo", "Multiplicador", "Nivel1", "Nivel2", "Nivel3", "Nivel4", "NumeroConta"], ebitda_aj)
aba(wb, "Despesas com Pessoal", ["Cód. Matriz", "Cód. Empresa", "Nível 2", "Nível 3"],
    [[e[0], e[1], "DESPESAS C/ PESSOAL", c[1].upper()] for e in EMPRESAS for c in CONTAS if c[6]])
wb.save(os.path.join(D_ARQ, "ClassificacaoDRE_Exemplo.xlsx"))

# ============================================================================ gravação: balancetes (um arquivo por grupo, como no original)
for mc, linhas in balancetes.items():
    wbb = Workbook(write_only=True)
    ws = wbb.create_sheet("BD_Balancete")
    ws.append(["Empresa", "Cód. Contábil", "Descrição", "Total - SI", "Total - Débito", "Total - Crédito", "Total - Saldo", "Mês", "BD", "Validação"])
    for l in linhas:
        ws.append(l)
    wbb.save(os.path.join(D_BAL, f"BaseDados_Matriz{mc}.xlsx"))

# ============================================================================ gravação: RH (CSV no formato do sistema de folha)
def csv_out(nome, campos, linhas):
    with open(os.path.join(D_RH, nome), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(campos)
        for l in linhas:
            w.writerow(["" if l.get(c) is None else (l[c].isoformat() if isinstance(l.get(c), date) else l.get(c)) for c in campos])


csv_out("Empresas.csv", ["cdempresa", "nmempresa", "nmfantasia", "dsatividade", "nmcidade", "nrcep", "cduf", "nrinscrmunicipal", "nrinscrestadual", "nrcgc"],
        [dict(cdempresa=e[0] * 100 + e[1], nmempresa=e[2] + " Ltda.", nmfantasia=e[2], dsatividade=e[4], nmcidade=e[8], nrcep="00000-000", cduf=e[9],
              nrinscrmunicipal="000000", nrinscrestadual="000000000", nrcgc=f"00.000.000/000{e[1]}-00") for e in EMPRESAS])
csv_out("CadEventos.csv", ["idevento", "nmevento", "cdchamada", "sttipo", "stunidade", "nmcomplemento"],
        [dict(idevento=e[0], nmevento=e[1], cdchamada=e[2], sttipo=e[3], stunidade="Valor", nmcomplemento="") for e in EVENTOS])
csv_out("Funcionarios.csv", ["ID_EMP", "idfuncionario", "cdchamada", "nmfuncionario", "nmcidade", "cduf", "nrcep", "dtnascimento", "tpestadocivil", "tpsexo",
                             "nmnacionalidade", "dtadmissao", "dtdemissao", "tpcausademissao", "nrcpf", "tpcategoria", "tpadmissao", "tpvinculo",
                             "iddepartamento", "nmdepartamento", "idfuncao", "nmfuncao", "vlsalariobase"], funcionarios)
csv_out("Dependentes.csv", ["ID_EMP", "idfuncionario", "iddependente", "cdchamada", "nmdependente", "tprelacao", "tptipo", "dtnascimento", "nrcpf"], dependentes)
csv_out("MovEventos.csv", ["ID_EMP", "idfuncionario", "idhistorico", "idevento", "dtinicial", "dtfinal", "dtpagamento", "iddepartamento", "vlsalariofuncionario",
                           "tpevento", "nrdependentes", "vladicionalfixos", "vlmaiorremuneracao", "vlremuneracao", "stpagamento", "vlevento", "vlbaseevento",
                           "vlbaseeventobruto", "ststatus", "nmdepartamento", "cdclassifdepartamento", "nmevento"], movs)

with open(os.path.join(BASE, "dados", "conferencia.json"), "w", encoding="utf-8") as f:
    json.dump(conferencia, f, ensure_ascii=False, indent=2)

print(f"Empresas: {len(EMPRESAS)} · contas: {len(CONTAS)} · linhas de balancete: {sum(len(v) for v in balancetes.values()):,}")
print(f"Funcionários (com desligados): {len(funcionarios):,} · movimentos de folha: {len(movs):,}")
for nome, conf in conferencia.items():
    a = conf.get("2025", {})
    s = conf["saldo_nov_2026"]
    print(f"{nome:20} 2025: RB {a['receita_bruta']/1e6:6.2f} mi · EBITDA {a['ebitda']/max(1,a['receita_liquida'])*100:5.1f}% · lucro {a['lucro_liquido']/max(1,a['receita_liquida'])*100:5.1f}% "
          f"| nov/26: ativo {s['ativo_total']/1e6:6.2f} mi · LC {s['liquidez_corrente']:.2f} · {s['validacao']}")
