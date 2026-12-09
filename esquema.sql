-- Banco de dados da EDA (Escola de Direito da AMPERJ). Valores em reais (R$).
-- Toda linha de dado carrega fonte_id (tabela fonte) e a localização exata na fonte
-- (célula, slide ou imagem). Despesas são positivas; resultados e saldos levam sinal.
PRAGMA foreign_keys = ON;

CREATE TABLE fonte (
  fonte_id TEXT PRIMARY KEY,
  arquivo TEXT NOT NULL,
  tipo TEXT NOT NULL,            -- planilha, relatorio, planilha_online, analise, derivado
  descricao TEXT NOT NULL,
  data_referencia TEXT,
  sha256 TEXT                    -- hash do arquivo original usado na carga
);

-- Eda.xlsx (Planilha3) e Eda_Dashboard.xlsx (Dados), linhas 38 a 52: série anual 2021 a 2026.
CREATE TABLE planilha_eda_anual (
  id INTEGER PRIMARY KEY,
  fonte_id TEXT NOT NULL REFERENCES fonte,
  celula TEXT NOT NULL,
  ano INTEGER NOT NULL,
  conta TEXT NOT NULL,           -- administrativo, coordenacao, custos_diretos, custo_total, receita_caixa, resultado_sem_imobilizado, resultado_completo_informado
  valor REAL NOT NULL,
  formula_original TEXT,         -- fórmula da célula, quando houver
  natureza TEXT NOT NULL         -- caixa, informado (digitado), estimado
);

-- Parcelas das fórmulas de soma de constantes (ex.: receita 2021 = 53754.62 + 156613.41 + ...).
CREATE TABLE planilha_eda_parcela (
  fonte_id TEXT NOT NULL REFERENCES fonte,
  celula TEXT NOT NULL,
  ano INTEGER NOT NULL,
  conta TEXT NOT NULL,
  ordem INTEGER NOT NULL,
  valor REAL NOT NULL,
  PRIMARY KEY (celula, ordem)
);

-- Eda.xlsx, linhas 7 a 14: orçamento mensal do custo fixo da sede (Graça Aranha). A planilha não diz o ano.
CREATE TABLE custo_fixo_graca_aranha (
  fonte_id TEXT NOT NULL REFERENCES fonte, celula TEXT NOT NULL,
  mes INTEGER NOT NULL, mes_nome TEXT NOT NULL, rubrica TEXT NOT NULL, valor REAL NOT NULL
);
CREATE TABLE custo_adicional (
  fonte_id TEXT NOT NULL REFERENCES fonte, celula TEXT NOT NULL, descricao TEXT NOT NULL, valor REAL NOT NULL
);

-- Compilacao_Vendas_2022_2026.xlsx, aba BASE: uma linha por matrícula. Aluno pseudonimizado.
CREATE TABLE matricula (
  id INTEGER PRIMARY KEY,
  fonte_id TEXT NOT NULL REFERENCES fonte,
  localizacao TEXT NOT NULL,
  turma_codigo TEXT NOT NULL,    -- MP1.M.22 ... MP1.M.26
  ano_turma INTEGER NOT NULL,    -- ano de competência da venda
  aluno_codigo TEXT NOT NULL,    -- A0001...; o mesmo nome em turmas diferentes recebe o mesmo código
  valor_tabela REAL,
  pct_desconto REAL,             -- fração (0,25 = 25%); nulo quando a fonte traz texto ou vazio
  pct_desconto_original TEXT,
  tipo_desconto TEXT,
  tipo_desconto_normalizado TEXT,
  valor_pago REAL NOT NULL       -- valor contratado; não desconta cancelamento nem inadimplência
);

-- Relatório do 3º trimestre de 2026, slides 2 e 3: lançamentos mensais por rubrica (só folhas, sem subtotais).
CREATE TABLE relatorio_lancamento_mensal (
  id INTEGER PRIMARY KEY,
  fonte_id TEXT NOT NULL REFERENCES fonte,
  slide INTEGER NOT NULL, quadro TEXT NOT NULL,
  ano INTEGER NOT NULL, mes INTEGER NOT NULL,
  situacao TEXT NOT NULL,        -- realizado (jan a set) ou a_realizar (out a dez, orçado)
  grupo TEXT NOT NULL,           -- receitas, pessoal_administrativo, encargos, coordenacao, custos_diretos, ocupacao, comunicacao, servicos, gastos_gerais, devolucoes, servicos_educacionais, instalacoes
  rubrica TEXT NOT NULL,
  valor REAL NOT NULL
);

-- Totais e subtotais impressos no relatório, guardados como vieram, para conferência (mes nulo = total do ano).
CREATE TABLE relatorio_total_informado (
  fonte_id TEXT NOT NULL REFERENCES fonte, slide INTEGER NOT NULL, quadro TEXT NOT NULL,
  grupo TEXT NOT NULL, rotulo TEXT NOT NULL, mes INTEGER, valor REAL NOT NULL
);

-- Turmas e produtos apurados nos slides 4 a 7.
CREATE TABLE produto_turma (
  codigo TEXT PRIMARY KEY, nome TEXT NOT NULL, tipo TEXT NOT NULL, periodo TEXT,
  alunos_declarados INTEGER, turma_compilacao TEXT, fonte_id TEXT NOT NULL REFERENCES fonte, localizacao TEXT NOT NULL
);
CREATE TABLE relatorio_turma_mensal (
  fonte_id TEXT NOT NULL REFERENCES fonte, slide INTEGER NOT NULL,
  produto_codigo TEXT NOT NULL REFERENCES produto_turma,
  ano INTEGER NOT NULL, mes INTEGER NOT NULL,
  componente TEXT NOT NULL,      -- receita, folha (docente), impostos, saldo (receita - folha - impostos)
  valor REAL NOT NULL
);
CREATE TABLE relatorio_aulas_gravadas_mensal (
  fonte_id TEXT NOT NULL REFERENCES fonte, slide INTEGER NOT NULL, produto TEXT NOT NULL,
  ano INTEGER NOT NULL, mes INTEGER NOT NULL, valor REAL NOT NULL
);
-- Slide 8: despesa de administração mensal 2025 x 2026, em reais inteiros.
CREATE TABLE relatorio_despesa_adm_comparativo (
  fonte_id TEXT NOT NULL REFERENCES fonte, slide INTEGER NOT NULL,
  ano INTEGER NOT NULL, mes INTEGER NOT NULL, situacao TEXT NOT NULL, valor REAL NOT NULL
);
-- Valores pontuais (slides 7 e 9).
CREATE TABLE indicador (
  chave TEXT PRIMARY KEY, data_referencia TEXT, valor REAL NOT NULL, descricao TEXT NOT NULL,
  fonte_id TEXT NOT NULL REFERENCES fonte, localizacao TEXT NOT NULL
);

-- Claude Sheet de rebalanceamento da carga horária da Turma Regular MP 2026 Manhã (rev. 8).
CREATE TABLE carga_horaria_disciplina (
  fonte_id TEXT NOT NULL REFERENCES fonte, localizacao TEXT NOT NULL,
  disciplina TEXT NOT NULL, docente TEXT NOT NULL,
  aulas_atuais INTEGER NOT NULL, aulas_propostas INTEGER NOT NULL,
  ch_atual REAL NOT NULL, ch_proposta REAL NOT NULL,   -- aula = 3 h
  diretriz TEXT
);
CREATE TABLE cenario_parametro (
  fonte_id TEXT NOT NULL REFERENCES fonte, localizacao TEXT NOT NULL,
  descricao TEXT NOT NULL, valor REAL, formula_original TEXT
);

-- Resultado por competência (critério adotado) e projeções de 2027. Derivado.
CREATE TABLE resultado_competencia (
  periodo TEXT PRIMARY KEY, tipo TEXT NOT NULL,       -- realizado ou projecao
  receita_venda_turma REAL NOT NULL, administrativo REAL NOT NULL, coordenacao REAL NOT NULL,
  custos_diretos REAL NOT NULL, custo_total REAL NOT NULL, resultado REAL NOT NULL,
  fonte_id TEXT NOT NULL REFERENCES fonte, nota TEXT
);

-- Conferências entre fontes e dentro de cada fonte.
CREATE TABLE reconciliacao (
  id INTEGER PRIMARY KEY, tema TEXT NOT NULL, descricao TEXT NOT NULL,
  valor_a REAL, origem_a TEXT, valor_b REAL, origem_b TEXT, diferenca REAL,
  situacao TEXT NOT NULL         -- confere, arredondamento, diverge
);

-- Ressalvas que devem acompanhar qualquer uso dos dados.
CREATE TABLE ressalva (
  ressalva_id TEXT PRIMARY KEY, titulo TEXT NOT NULL, descricao TEXT NOT NULL,
  valor_afetado REAL, onde TEXT NOT NULL, efeito TEXT NOT NULL, situacao TEXT NOT NULL
);

-- Visões de consulta.
CREATE VIEW v_vendas_por_turma AS
SELECT turma_codigo, ano_turma, COUNT(*) AS matriculas, COUNT(DISTINCT aluno_codigo) AS alunos,
       SUM(valor_pago = 0) AS gratuidades, ROUND(SUM(valor_pago), 2) AS venda,
       ROUND(SUM(valor_tabela), 2) AS venda_tabela, ROUND(AVG(valor_pago), 2) AS ticket_medio
FROM matricula GROUP BY turma_codigo, ano_turma;

CREATE VIEW v_relatorio_grupo_mensal AS
SELECT ano, mes, situacao, grupo, ROUND(SUM(valor), 2) AS valor
FROM relatorio_lancamento_mensal GROUP BY ano, mes, situacao, grupo;

CREATE VIEW v_relatorio_grupo_ano AS
SELECT ano, grupo,
       ROUND(SUM(CASE WHEN situacao='realizado' THEN valor END), 2) AS realizado_jan_set,
       ROUND(SUM(CASE WHEN situacao='a_realizar' THEN valor END), 2) AS orcado_out_dez,
       ROUND(SUM(valor), 2) AS total
FROM relatorio_lancamento_mensal GROUP BY ano, grupo;

CREATE VIEW v_turma_2026_resumo AS
SELECT p.codigo, p.nome, p.tipo, p.alunos_declarados, p.turma_compilacao, c.componente,
       ROUND(SUM(CASE WHEN c.mes<=9 THEN c.valor END), 2) AS realizado_jan_set,
       ROUND(SUM(CASE WHEN c.mes>9 THEN c.valor END), 2) AS orcado_out_dez,
       ROUND(SUM(c.valor), 2) AS total
FROM produto_turma p JOIN relatorio_turma_mensal c ON c.produto_codigo = p.codigo
GROUP BY p.codigo, c.componente;

CREATE VIEW v_serie_anual AS
SELECT ano,
  MAX(CASE WHEN conta='receita_caixa' THEN valor END) AS receita_caixa,
  MAX(CASE WHEN conta='administrativo' THEN valor END) AS administrativo,
  MAX(CASE WHEN conta='coordenacao' THEN valor END) AS coordenacao,
  MAX(CASE WHEN conta='custos_diretos' THEN valor END) AS custos_diretos,
  MAX(CASE WHEN conta='custo_total' THEN valor END) AS custo_total,
  MAX(CASE WHEN conta='resultado_sem_imobilizado' THEN valor END) AS resultado_caixa_sem_imobilizado,
  MAX(CASE WHEN conta='resultado_completo_informado' THEN valor END) AS resultado_completo_informado
FROM planilha_eda_anual WHERE fonte_id='EDA_XLSX' GROUP BY ano;
