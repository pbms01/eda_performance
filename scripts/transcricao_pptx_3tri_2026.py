"""Transcrição manual das tabelas do relatório "2026_EDA terceiro-trimestre.pptx".

O pptx não contém tabelas nem gráficos nativos: todas as tabelas são imagens
(capturas de planilha). Os valores abaixo foram lidos das imagens, ampliadas,
e conferidos contra os subtotais e totais impressos nas próprias imagens
(ver scripts/build_db.py, função conferir_transcricao). Cada lista tem 12
posições, jan a dez de 2026; None é célula vazia ou traço.
Jan a set são realizados; out a dez, a realizar (orçado), conforme slide 7.
"""

M = list(range(1, 13))

# Slide 2 (imagem s2_Imagem_4.png): "ESCOLA DE DIREITO DA AMPERJ 2026 - GERAL"
# Slide 3 (imagem s3_Imagem_3.png): continuação, despesas de infraestrutura.
# (grupo, rubrica, slide, valores)
GERAL_FOLHAS = [
    ("receitas", "Rendas de Aplicação", 2, [None]*8 + [3124.22, None, None, None]),
    ("pessoal_administrativo", "Salários", 2, [6477.40, 7621.19, 7385.90, 7252.25, 9221.31, 8973.66, 9235.66, 8786.29, 8938.20, 8822.14, 8822.14, 8822.14]),
    ("pessoal_administrativo", "Assistência médica", 2, [2566.35, 2566.35, 4514.21, 3060.38, 3584.59, 3544.49, 3465.68, 3499.36, 3421.46, 3506.02, 3506.02, 3506.02]),
    ("pessoal_administrativo", "Ticket Refeição", 2, [3750.00, 4000.00, 4750.00, 4750.00, 4750.00, 4500.00, 4500.00, 4500.00, 4500.00, 3600.00, 3600.00, 7200.00]),
    ("pessoal_administrativo", "Vale transporte", 2, [100.00, 633.60, 518.40, 425.00, 496.00, 643.60, 604.80, 586.00, 567.20, 546.00, 546.00, 546.00]),
    ("pessoal_administrativo", "13º Salário", 2, [None]*10 + [5000.00, 4000.00]),
    ("pessoal_administrativo", "Rescisão contratual", 2, [None]*12),
    ("pessoal_administrativo", "Férias", 2, [1147.89, 2117.81, 1151.93, None, None, None, None, 5880.06, None, 2244.60, None, None]),
    ("encargos", "INSS", 2, [3999.61, 3489.61, 3515.70, 3535.16, 3915.51, 4161.08, 4928.18, 4710.48, 3851.08, 3999.61, 3999.61, 7999.28]),
    ("encargos", "PIS", 2, [104.79, 99.21, 99.61, 100.37, 105.97, 102.40, 104.40, 100.40, 102.40, 104.79, 104.79, 210.16]),
    ("encargos", "FGTS", 2, [1224.98, 793.67, 796.88, 803.02, 847.77, 819.25, 835.25, 803.25, 819.25, 1224.00, 1224.00, 1224.00]),
    ("coordenacao", "Remuneração", 2, [6625.53]*12),
    ("coordenacao", "Estudos jurisprudenciais", 2, [1000.00]*12),
    ("custos_diretos", "Zoom", 2, [830.10, 830.80, 808.59, 799.66, 815.12, 777.92, 787.01, 804.87, 797.09, 1655.00, 1655.00, 1655.00]),
    ("custos_diretos", "Marketing", 2, [69.90, 2012.49, 15879.28, 15064.06, 9768.07, 1610.19, 724.51, 544.25, 535.13, None, None, None]),
    ("ocupacao", "Condomínio", 3, [5208.10]*9 + [5601.00]*3),
    ("ocupacao", "Gastos com energia elétrica", 3, [786.37, 803.17, 906.65, 993.85, 833.38, 788.96, 770.28, 983.25, 949.26, 936.06, 936.06, 936.06]),
    ("ocupacao", "Gastos Taxa de Lixo", 3, [None, 4836.00] + [None]*10),
    ("ocupacao", "Taxa de Incêndio", 3, [None, 1553.76] + [None]*10),
    ("ocupacao", "Gastos com Seguros", 3, [None]*12),
    ("ocupacao", "Instalações", 3, [None]*8 + [608.48, None, None, None]),
    ("comunicacao", "Gastos com telefonia fixa", 3, [89.99, 56.52, 56.52, 57.88, 56.52, 56.52, None, None, 113.04, 80.00, 80.00, 80.00]),
    ("comunicacao", "Gastos com Correios", 3, [None]*12),
    ("servicos", "Internet", 3, [529.50, 529.50, 529.50, 529.50, 529.50, 529.50, 641.50, 529.50, 544.11, 529.50, 529.50, 529.50]),
    ("servicos", "Gestão de vídeos (Hospedagem e streaming de vídeo)", 3, [367.00, None, 367.00, 367.00, 367.00, 367.00, 367.00, 367.00, 367.00, 367.00, 367.00, 367.00]),
    ("servicos", "Suporte, Gerenciamento e Consultoria Técnica", 3, [744.45, 744.45, 744.45, 744.45, None, 1180.95, 991.80, 991.80, None, 744.45, 744.45, 744.45]),
    ("servicos", "Aluguel do Tutor", 3, [None, None, None, 897.00, 1013.74, 1013.74, 1067.62, 1112.52, 1143.95, None, None, None]),
    ("servicos", "Manutenção de Equipamentos", 3, [715.00]*12),
    ("servicos", "Extintores", 3, [None, None, None, 480.00] + [None]*8),
    ("servicos", "Dedetização", 3, [None]*12),
    ("gastos_gerais", "Material de Escritório", 3, [None]*9 + [100.00, None, 200.00]),
    ("gastos_gerais", "Material de Limpeza/copa", 3, [None, 500.31, None, 215.75, 187.05, 120.47, 593.17, 79.45, 547.03, 500.00, None, 500.00]),
    ("gastos_gerais", "Material de Informática", 3, [None]*12),
    ("devolucoes", "Devoluções, Taxas, Serviços prestados", 3, [None]*12),
    ("servicos_educacionais", "Palestras", 3, [None]*12),
    ("instalacoes", "Benfeitorias / Aquisição de bens Móveis e Equip.", 3, [None]*9 + [968.00]*3),
]

# Totais e subtotais impressos nas imagens (para conferência e para o que não tem folha).
GERAL_TOTAIS = [
    ("receitas", "TOTAL RECEITAS PROVISIONADAS E RECEITAS PROJETADAS", 2, [None, 17409.73, None, 676.75, None, None, None, None, 3124.22, None, None, None], 21210.70),
    ("total", "Despesas pessoal + Administrativo", 2, [36336.96, 46737.07, 55573.25, 53623.96, 50040.16, 42738.36, 43165.49, 47827.11, 41353.31, 43868.70, 46024.10, 53429.14], 560717.61),
    ("pessoal_administrativo", "Pessoal Administrativo (inclui encargos)", 2, [19371.02, 21321.44, 22732.63, 19926.18, 22921.15, 22744.48, 23673.97, 28865.84, 22199.59, 24047.16, 26802.56, 33507.60], 288113.62),
    ("encargos", "Encargos sociais e trabalhistas", 2, [5329.38, 4382.49, 4412.19, 4438.55, 4869.25, 5082.73, 5867.83, 5614.13, 4772.73, 5328.40, 5328.40, 9433.44], 64859.52),
    ("coordenacao", "Coordenação", 2, [7625.53]*12, 91506.36),
    ("custos_diretos", "Custos diretos (linha sem rótulo)", 2, [900.00, 2843.29, 16687.87, 15863.72, 10583.19, 2388.11, 1511.52, 1349.12, 1332.22, 1655.00, 1655.00, 1655.00], 58424.04),
    ("ocupacao", "Ocupação (linha sem rótulo)", 3, [5994.47, 12401.03, 6114.75, 6201.95, 6041.48, 5997.06, 5978.38, 6191.35, 6765.84, 6537.06, 6537.06, 6537.06], 81297.49),
    ("comunicacao", "COMUNICAÇÃO", 3, [89.99, 56.52, 56.52, 57.88, 56.52, 56.52, None, None, 113.04, 80.00, 80.00, 80.00], 726.99),
    ("servicos", "SERVIÇOS", 3, [2355.95, 1988.95, 2355.95, 3732.95, 2625.24, 3806.19, 3782.92, 3715.82, 2770.06, 2355.95, 2355.95, 2355.95], 34201.88),
    ("gastos_gerais", "GASTOS GERAIS", 3, [None, 500.31, None, 215.75, 187.05, 120.47, 593.17, 79.45, 547.03, 600.00, None, 700.00], 3543.23),
    ("instalacoes", "INSTALAÇÕES", 3, [None]*9 + [968.00]*3, 2904.00),
    ("resultado", "RESULTADO ANTES INICIO TURMAS", 3, [-36336.96, -29327.34, -55573.25, -52947.21, -50040.16, -42738.36, -43165.49, -47827.11, -38229.09, -43868.70, -46024.10, -53429.14], -539506.91),
]
# Totais anuais impressos por rubrica (coluna TOTAL - 2026), para conferência.
GERAL_TOTAL_RUBRICA = {
    "Rendas de Aplicação": 3124.22, "Salários": 100358.28, "Assistência médica": 40740.93, "Ticket Refeição": 54400.00,
    "Vale transporte": 6212.60, "13º Salário": 9000.00, "Férias": 12542.29, "INSS": 52104.91, "PIS": 1339.29, "FGTS": 11415.32,
    "Remuneração": 79506.36, "Estudos jurisprudenciais": 12000.00, "Zoom": 12216.16, "Marketing": 46207.88,
    "Condomínio": 63675.90, "Gastos com energia elétrica": 10623.35, "Gastos Taxa de Lixo": 4836.00, "Taxa de Incêndio": 1553.76,
    "Instalações": 608.48, "Gastos com telefonia fixa": 726.99, "Internet": 6480.61,
    "Gestão de vídeos (Hospedagem e streaming de vídeo)": 4037.00, "Suporte, Gerenciamento e Consultoria Técnica": 8375.70,
    "Aluguel do Tutor": 6248.57, "Manutenção de Equipamentos": 8580.00, "Extintores": 480.00, "Material de Escritório": 300.00,
    "Material de Limpeza/copa": 3243.23, "Benfeitorias / Aquisição de bens Móveis e Equip.": 2904.00,
}

# Slides 4 a 6: apuração por turma/produto. (codigo, nome, tipo, periodo, alunos, slide, imagem, receita, folha, impostos, saldo, total_receita, total_folha, total_impostos, total_saldo)
TURMAS_2026 = [
    dict(codigo="TR-2025-142", nome="Turma Regular - 142 alunos", tipo="regular", periodo="17/03/25 a 17/03/26", alunos=142, slide=4, imagem="s4_Imagem_3.png",
         receita=[11235.72, 5678.86, 2967.63, 3551.20, 794.98] + [None]*7,
         folha=[9000.00, 12000.00, 9750.00] + [None]*9,
         impostos=[1162.72] + [None]*11,
         saldo=[1073.00, -6321.14, -6782.37, 3551.20, 794.98] + [None]*7,
         tot=dict(receita=24228.39, folha=30750.00, impostos=1162.72, saldo=-7684.33)),
    dict(codigo="INT-2025-61", nome="Turma Intensiva - 61 alunos", tipo="intensiva", periodo="26/05/2025 a 15/08/2025", alunos=61, slide=4, imagem="s4_Imagem_5.png",
         receita=[6918.67, 5823.68, 1359.96] + [None]*9, folha=[None]*12, impostos=[None]*12,
         saldo=[6918.67, 5823.68, 1359.96] + [None]*9,
         tot=dict(receita=14102.31, folha=None, impostos=None, saldo=14102.31)),
    dict(codigo="EXE-2025-42", nome="Exercícios - 42 alunos", tipo="exercicios", periodo="23/06/2025 a 25/07/2025", alunos=42, slide=5, imagem="s5_Imagem_3.png",
         receita=[2021.65, 1925.00, 1848.00, 676.75] + [None]*8, folha=[None]*12, impostos=[None]*12,
         saldo=[2021.65, 1925.00, 1848.00, 676.75] + [None]*8,
         tot=dict(receita=6471.40, folha=None, impostos=None, saldo=6471.40)),
    dict(codigo="TR-2026-66", nome="Turma Regular - 66 alunos", tipo="regular", periodo="09/03/26 a 09/03/27", alunos=66, slide=5, imagem="s5_Imagem_3.png",
         receita=[None, None, 29328.37, 18979.87, 18831.43, 18260.74, 19476.77, 16284.74, 16172.41, 20404.02, 20404.02, 20404.02],
         folha=[None, None, None, 12750.00, 9000.00, 14250.00, 13500.00, 13500.00, 12000.00, 12125.00, 12750.00, 12750.00],
         impostos=[None, None, 8019.59, None, 3386.79, None, 187.88, None, 440.64, 1020.20, 1020.20, 1020.20],
         saldo=[None, None, 21308.78, 6229.87, 6444.64, 4010.74, 5788.89, 2784.74, 3731.77, 7258.82, 6633.82, 6633.82],
         tot=dict(receita=198546.39, folha=112625.00, impostos=15095.50, saldo=70825.89)),
    dict(codigo="IMT-2026-38", nome="Imersão Total AMPERJ - 38 alunos", tipo="imersao", periodo="30/03/26 a 29/05/26", alunos=38, slide=6, imagem="s6_Imagem_3.png",
         receita=[None, None, 10903.89, 7099.53, 4849.43, 4849.43, 2412.81, 2185.98, 2292.23, 2467.90, 2348.09, 2215.27],
         folha=[None, None, None, 1000.00, 8000.00, 11500.00, 11500.00] + [None]*5,
         impostos=[None, None, None, None, 2257.86] + [None]*4 + [123.39, 117.40, 110.76],
         saldo=[None, None, 10903.89, 6099.53, -5408.43, -6650.57, -9087.19, 2185.98, 2292.23, 2344.50, 2230.68, 2104.51],
         tot=dict(receita=41624.56, folha=32000.00, impostos=2609.42, saldo=7015.13)),
    dict(codigo="SAB-2026", nome="Sabatina Prova Oral", tipo="sabatina", periodo="05 e 08/10", alunos=None, slide=6, imagem="s6_Imagem_3.png",
         receita=[None]*9 + [1311.41, 1311.41, 1311.41],
         folha=[None]*9 + [12360.00, None, None],
         impostos=[None]*9 + [65.57, 65.57, 65.57],
         saldo=[None]*9 + [-11114.16, 1245.84, 1245.84],
         tot=dict(receita=3934.23, folha=12360.00, impostos=196.71, saldo=-8622.48)),
]

# Slide 7 (s7_Imagem_3.png): AULAS GRAVADAS, receita por produto, mai a set.
AULAS_GRAVADAS = [
    ("REGULAR MP2026 GRAVADA ANUAL", {5: 1276.48, 6: 497.34, 7: 737.18, 8: 1995.99, 9: 2085.68}, 6592.67),
    ("MODULO PROCESSO PENAL 2026", {5: 89.90, 6: 359.60, 7: 89.90, 8: 269.70, 9: 89.90}, 899.00),
    ("TURMA EDA TOTAL", {5: 119.76, 6: 791.28, 7: 956.13, 8: 1175.83, 9: 1175.93}, 4218.93),
    ("MODULO ADM REGULAR", {6: 89.90, 7: 89.90, 9: 89.90}, 269.70),
    ("MÓDULO AMBIENTAL", {6: 89.90, 8: 359.60, 9: 89.90}, 539.40),
    ("MÓDULO CONSTITUCIONAL", {6: 179.00, 7: 269.70}, 448.70),
    ("PACK 5 DISCIPLINAS", {6: 419.88, 7: 577.43, 8: 742.21, 9: 822.19}, 2561.71),
    ("MÓDULO CIVIL PARTE GERAL REGULAR", {7: 179.80}, 179.80),
    ("IMERSÃO TOTAL GRAVADA (linha de set)", {9: 119.76}, None),
    ("MÓDULO IMPROBIDADE ADM. REGULAR", {9: 89.90}, None),
    ("MÓDUO DIREITO CIVIL E OBRIGAÇÕES", {9: 89.90}, None),
    ("MÓDULO DIREITO TRIBUTÁRIO", {8: 179.80}, None),
    ("IMERSÃO TOTAL GRAVADA (linha de ago)", {8: 119.76}, None),
]
AULAS_GRAVADAS_TOTAL_MES = {5: 1486.14, 6: 2426.90, 7: 2900.04, 8: 4842.89, 9: 4653.06}
AULAS_GRAVADAS_TOTAL_ANO = 16309.03

# Slide 7 (s7_Imagem_9.png): RESULTADO APÓS O INÍCIO DAS TURMAS.
RESULTADO_APOS_TURMAS = [-26323.64, -27899.80, -26934.99, -36389.86, -46722.83, -42951.29, -43563.75, -38013.50, -27552.03, -45379.54, -35913.76, -43444.98]
RESULTADO_APOS_TURMAS_TOTAL = -441089.96
REALIZADO_JAN_SET = -316351.69
A_REALIZAR_OUT_DEZ = -124738.24

# Slide 8 (s8_Imagem_5.png e gráfico s8_Imagem_8.png): DESPESA DE ADMINISTRAÇÃO, em reais inteiros.
DESPESA_ADM = {
    2026: [36337, 46737, 55573, 53624, 50040, 42738, 46567, 41724, 41024, 43869, 46024, 53429],
    2025: [42903, 51179, 39066, 50370, 39406, 42479, 41883, 34996, 34034, 34746, 35496, 48233],
}
DESPESA_ADM_TOTAL = {2026: 557687, 2025: 494792}

# Slide 9 (s9_Imagem_2.png e s9_Imagem_4.png)
COMPARATIVO = [
    ("Realizado janeiro a setembro", -316351.69),
    ("Orçado de outubro a dezembro", -124738.24),
    ("Total (realizado + orçado)", -441089.93),
    ("Proposta orçamentária", -437054.26),
]
ATIVO_GERENCIAL_2026_09_30 = 6982.11
EMPRESTIMO_AMPERJ = 933000.00
