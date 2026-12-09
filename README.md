# Banco de dados da EDA (Escola de Direito da AMPERJ)

Base estruturada com tudo o que o projeto de análise de desempenho da EDA reuniu até 09/12/2026: a série financeira anual de 2021 a 2026, o relatório do 3º trimestre de 2026, a base de matrículas das turmas regulares de 2022 a 2026 e o modelo de rebalanceamento da carga horária da turma regular de 2026. Cada valor carrega a fonte e a posição exata de onde veio (célula, slide, imagem), e as divergências entre fontes ficam registradas em tabela própria, em vez de corrigidas em silêncio.

## Conteúdo

| Caminho | O que é |
| --- | --- |
| `dados/eda.sqlite` | Banco SQLite com todas as tabelas e visões |
| `dados/csv/` | Uma CSV por tabela e por visão (UTF-8, ponto decimal), mesmo conteúdo do SQLite |
| `esquema.sql` | Definição comentada de tabelas e visões |
| `scripts/build_db.py` | Reconstrói o banco a partir das fontes |
| `scripts/transcricao_pptx_3tri_2026.py` | Transcrição das tabelas do relatório do 3º trimestre, que no pptx são imagens |
| `scripts/reconciliacao.py`, `scripts/ressalvas.py` | Conferências entre fontes e ressalvas |
| `fontes/planilhas/` | Eda.xlsx e Eda_Dashboard.xlsx originais |
| `fontes/relatorio_3tri_2026/` | Imagens das tabelas extraídas do pptx, para conferir a transcrição |
| `fontes/sheet_rebalanceamento_rev8.json` | Células da Claude Sheet de rebalanceamento (revisão 8) |

A planilha de vendas (`Compilacao_Vendas_2022_2026.xlsx`) não está no repositório porque traz nomes de alunos. O banco guarda só um código de aluno (`A0001`...), e o hash SHA-256 da planilha original fica na tabela `fonte`.

## Critério de análise

O critério adotado é o de **competência**: a receita de um ano é a venda da turma regular daquele ano (soma do valor pago contratado na base de matrículas, sem outros cursos e sem descontar cancelamentos ou inadimplência), e os custos são administrativo, coordenação e custos diretos da Eda.xlsx, **sem imobilizado**. A receita anual da Eda.xlsx é de **caixa** e não se compara diretamente com a de competência. A tabela `resultado_competencia` reproduz os números dos gráficos de `eda-competencia/charts.py` (resultado 2027 de +R$ 67,0 mil com corte de R$ 88 mil, +R$ 61,4 mil com a adequação de carga horária e +R$ 68,6 mil com leitura orientada), e a conferência está na tabela `reconciliacao`, tema `analise`.

## Tabelas

| Tabela | Linhas | Fonte | Conteúdo |
| --- | --- | --- | --- |
| `fonte` | 7 | | Arquivos de origem, descrição e hash |
| `planilha_eda_anual` | 84 | Eda.xlsx, Eda_Dashboard.xlsx | Administrativo, coordenação, custos diretos, receita de caixa e resultados de 2021 a 2026, com a fórmula original de cada célula |
| `planilha_eda_parcela` | 52 | Eda.xlsx | Parcelas de cada fórmula de soma (permite ver, por exemplo, a parcela repetida de 2021) |
| `custo_fixo_graca_aranha` | 96 | Eda.xlsx | Orçamento mensal do custo fixo da sede (ano não informado na planilha) |
| `custo_adicional` | 2 | Eda.xlsx | Custos adicionais da linha 22 a 23 |
| `matricula` | 378 | Compilação de vendas | Uma linha por matrícula, com turma, valor de tabela, desconto e valor pago |
| `relatorio_lancamento_mensal` | 240 | Relatório 3º tri, slides 2 e 3 | Lançamentos mensais de 2026 por grupo e rubrica, com situação realizado (jan a set) ou a realizar (out a dez) |
| `relatorio_total_informado` | 211 | Relatório 3º tri | Subtotais e totais impressos, guardados como vieram, para conferência |
| `produto_turma` | 7 | Relatório 3º tri, slides 4 a 7 | Turmas e produtos apurados em 2026, com alunos declarados e vínculo com a base de vendas |
| `relatorio_turma_mensal` | 102 | Relatório 3º tri, slides 4 a 6 | Receita, folha docente, impostos e saldo por turma e mês |
| `relatorio_aulas_gravadas_mensal` | 33 | Relatório 3º tri, slide 7 | Receita de aulas gravadas por produto e mês |
| `relatorio_despesa_adm_comparativo` | 24 | Relatório 3º tri, slide 8 | Despesa de administração mensal, 2025 contra 2026 |
| `indicador` | 8 | Relatório 3º tri, slides 7 e 9 | Resultado realizado e orçado, proposta orçamentária, ativo gerencial e empréstimo AMPERJ |
| `carga_horaria_disciplina` | 28 | Claude Sheet | Grade por disciplina e docente, atual e proposta |
| `cenario_parametro` | 22 | Claude Sheet | Premissas e resultados do rebalanceamento e da leitura orientada |
| `resultado_competencia` | 8 | Derivado | Resultado por competência de 2022 a 2026 e três projeções de 2027 |
| `reconciliacao` | 79 | Derivado | Conferências dentro de cada fonte e entre fontes, com situação confere, arredondamento ou diverge |
| `ressalva` | 13 | Derivado | Ressalvas que acompanham qualquer uso dos dados |

Visões: `v_serie_anual` (série de caixa da Eda.xlsx em colunas), `v_vendas_por_turma`, `v_relatorio_grupo_mensal`, `v_relatorio_grupo_ano` e `v_turma_2026_resumo`.

## Proveniência

Toda tabela de dado tem `fonte_id` e um campo de localização (`celula`, `localizacao` ou `slide`). Os valores vêm de três modos, distinguíveis pela fonte:

1. **Lidos de célula** (Eda.xlsx, Eda_Dashboard.xlsx, vendas): valor calculado da célula, com a fórmula original ao lado quando existe.
2. **Transcritos de imagem** (relatório do 3º trimestre): o pptx não tem tabelas nativas, só capturas de planilha. A transcrição foi conferida contra todos os subtotais e totais impressos: as 29 rubricas com total anual batem, todos os subtotais de grupo batem, e as diferenças restantes são de um a quatro centavos, atribuíveis a arredondamento na planilha de origem.
3. **Derivados** (`fonte_id = 'DERIVADO'`): calculados por `build_db.py`, com a regra descrita no campo `nota`.

## Ressalvas

A tabela `ressalva` é a referência; em resumo:

- **R01**: a receita de 2021 da Eda.xlsx soma R$ 53.754,62 duas vezes (célula B47). Se for duplicidade, a receita e o resultado de caixa de 2021 caem nesse valor.
- **R02**: o administrativo de 2021 e 2022 deduz a coordenação das parcelas; o de 2023 e 2024 não, embora a coordenação siga em linha própria. Possível contagem dupla de R$ 69.600 em 2023 e R$ 50.200 em 2024.
- **R03**: o administrativo não tem rubricas antes de 2026; 2025 e 2026 são valores digitados. Só 2026 ganha rubricas, pelo relatório do 3º trimestre.
- **R04**: a receita anual da Eda.xlsx é de caixa; em 2026 ela mistura receitas brutas com saldos líquidos de turmas.
- **R05**: o custo de 2026 da Eda.xlsx não inclui a ocupação da sede (R$ 81.297,49 no relatório) e os custos diretos ficam R$ 60,00 acima do relatório.
- **R06**: outubro a dezembro de 2026 são orçados.
- **R07**: risco residual da transcrição manual.
- **R08**: venda contratada não é receita recebida, e a base de vendas tem menos matrículas que os alunos declarados no relatório (126 contra 142 em 2025; 61 contra 66 em 2026).
- **R09**: valor-hora da leitura orientada é hipótese.
- **R10**: a despesa de administração do slide 8 diverge do quadro geral em julho, agosto e setembro (total de R$ 557.687 contra R$ 560.717,61).
- **R11**: receitas provisionadas de fevereiro (R$ 17.409,73) sem origem, e os R$ 676,75 de abril coincidem com a receita de abril da turma de Exercícios.
- **R13**: em 2026 a folha docente das turmas (R$ 206.799,34 com impostos) não está no custo da Eda.xlsx e entra na receita de caixa só pelo saldo líquido. Na conta por competência, que usa a venda bruta, o custo docente fica de fora; isso afeta o resultado de 2026 e as projeções de 2027.
- **R12**: tratamento dos dados pessoais.

## Reconstruir

```bash
pip install openpyxl
python -I scripts/build_db.py <pasta com as três planilhas> <relatório .pptx ou -> fontes/sheet_rebalanceamento_rev8.json
```

## Exemplos de consulta

```sql
-- Série por competência e projeções
SELECT * FROM resultado_competencia;
-- Despesa de 2026 por grupo, realizado e orçado
SELECT * FROM v_relatorio_grupo_ano ORDER BY total DESC;
-- O que não fecha entre as fontes
SELECT tema, descricao, valor_a, valor_b, diferenca FROM reconciliacao WHERE situacao = 'diverge';
```
