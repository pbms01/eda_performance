# Executado por build_db.py com `con` (sqlite3) e `T` (transcrição) no escopo.
# Cada conferência vira uma linha da tabela reconciliacao.
R = []
def add(tema, desc, a, oa, b, ob, tol=0.02):
    d = None if a is None or b is None else round(a - b, 2)
    sit = "confere" if d == 0 else ("arredondamento" if d is not None and abs(d) <= tol else "diverge")
    R.append((tema, desc, a, oa, b, ob, d, sit))
q = lambda sql, *p: con.execute(sql, p).fetchone()[0]

# 1. Subtotais do quadro geral contra a soma das rubricas transcritas.
grupos = {"encargos": ["encargos"], "pessoal_administrativo": ["pessoal_administrativo", "encargos"], "coordenacao": ["coordenacao"],
          "custos_diretos": ["custos_diretos"], "ocupacao": ["ocupacao"], "comunicacao": ["comunicacao"], "servicos": ["servicos"],
          "gastos_gerais": ["gastos_gerais"], "instalacoes": ["instalacoes"]}
for g, folhas in grupos.items():
    ph = ",".join("?" * len(folhas))
    a = q(f"SELECT ROUND(SUM(valor),2) FROM relatorio_lancamento_mensal WHERE grupo IN ({ph})", *folhas)
    b = q("SELECT valor FROM relatorio_total_informado WHERE quadro='EDA 2026 - GERAL' AND grupo=? AND mes IS NULL", g)
    add("transcricao", f"Relatório 2026, soma anual das rubricas do grupo {g} contra o subtotal impresso", a, "soma relatorio_lancamento_mensal", b, "relatorio_total_informado")
desp = q("SELECT ROUND(SUM(valor),2) FROM relatorio_lancamento_mensal WHERE grupo NOT IN ('receitas')")
add("transcricao", "Relatório 2026, soma de todas as despesas contra 'Despesas pessoal + Administrativo'", desp, "soma das rubricas", 560717.61, "slide 2, TOTAL - 2026")
for rub, tot in T.GERAL_TOTAL_RUBRICA.items():
    a = q("SELECT ROUND(SUM(valor),2) FROM relatorio_lancamento_mensal WHERE rubrica=?", rub)
    if round(a, 2) != tot: add("transcricao", f"Total anual da rubrica {rub}", a, "soma mensal", tot, "coluna TOTAL - 2026")
add("transcricao", "Rubricas com total anual conferido sem diferença", float(sum(1 for r, t in T.GERAL_TOTAL_RUBRICA.items() if round(q('SELECT SUM(valor) FROM relatorio_lancamento_mensal WHERE rubrica=?', r), 2) == t)), "contagem", float(len(T.GERAL_TOTAL_RUBRICA)), "rubricas com total impresso")

# 2. Turmas: soma mensal contra total, e saldo = receita - folha - impostos.
for tu in T.TURMAS_2026:
    for comp in ("receita", "folha", "impostos", "saldo"):
        if tu["tot"][comp] is None: continue
        a = round(sum(x or 0 for x in tu[comp]), 2)
        add("transcricao", f"{tu['nome']}: soma mensal de {comp} contra o total impresso", a, "relatorio_turma_mensal", tu["tot"][comp], f"slide {tu['slide']}")

# 3. Resultado após o início das turmas = antes + saldos das turmas + aulas gravadas.
antes = T.GERAL_TOTAIS[-1][3]
for m in range(12):
    calc = antes[m] + sum((tu["saldo"][m] or 0) for tu in T.TURMAS_2026) + T.AULAS_GRAVADAS_TOTAL_MES.get(m + 1, 0)
    add("transcricao", f"Resultado após o início das turmas, mês {m+1}: antes + saldos + gravadas", round(calc, 2), "calculado", T.RESULTADO_APOS_TURMAS[m], "slide 7")
add("relatorio_interno", "Total 2026 do quadro mensal contra soma dos meses", T.RESULTADO_APOS_TURMAS_TOTAL, "slide 7, total", round(sum(T.RESULTADO_APOS_TURMAS), 2), "soma dos 12 meses")
add("relatorio_interno", "Total 2026 do quadro mensal contra o quadro Comparativo", T.RESULTADO_APOS_TURMAS_TOTAL, "slide 7", -441089.93, "slide 9", tol=0.05)
add("relatorio_interno", "Realizado jan a set: soma dos meses contra valor impresso", round(sum(T.RESULTADO_APOS_TURMAS[:9]), 2), "soma", T.REALIZADO_JAN_SET, "slides 7 e 9")
add("relatorio_interno", "Orçado out a dez: soma dos meses contra valor impresso", round(sum(T.RESULTADO_APOS_TURMAS[9:]), 2), "soma", T.A_REALIZAR_OUT_DEZ, "slides 7 e 9", tol=0.05)

# 4. Slide 8 (despesa de administração, inteiros) contra slide 2 (Despesas pessoal + Administrativo).
d2 = T.GERAL_TOTAIS[1][3]
for m in range(12):
    add("relatorio_interno", f"Despesa de administração 2026, mês {m+1}: slide 8 contra slide 2", float(T.DESPESA_ADM[2026][m]), "slide 8 (inteiro)", d2[m], "slide 2", tol=0.5)
add("relatorio_interno", "Despesa de administração 2026, total: slide 8 contra slide 2", float(T.DESPESA_ADM_TOTAL[2026]), "slide 8", 560717.61, "slide 2", tol=0.5)
add("relatorio_interno", "Despesa de administração 2025, total impresso contra soma dos meses", float(T.DESPESA_ADM_TOTAL[2025]), "slide 8", float(sum(T.DESPESA_ADM[2025])), "soma", tol=1)

# 5. Relatório contra Eda.xlsx (2026).
e = lambda conta, ano=2026, f="EDA_XLSX": q("SELECT valor FROM planilha_eda_anual WHERE fonte_id=? AND ano=? AND conta=?", f, ano, conta)
g = lambda *gs: q(f"SELECT ROUND(SUM(valor),2) FROM relatorio_lancamento_mensal WHERE grupo IN ({','.join('?'*len(gs))})", *gs)
add("entre_fontes", "Administrativo 2026: Eda.xlsx G42 contra pessoal administrativo + encargos do relatório", e("administrativo"), "Eda.xlsx G42", g("pessoal_administrativo", "encargos"), "relatório slide 2")
add("entre_fontes", "Coordenação 2026: Eda.xlsx G43 contra relatório", e("coordenacao"), "Eda.xlsx G43", g("coordenacao"), "relatório slide 2")
add("entre_fontes", "Custos diretos 2026: Eda.xlsx G44 contra custos diretos + serviços + gastos gerais + comunicação do relatório", e("custos_diretos"), "Eda.xlsx G44", g("custos_diretos", "servicos", "gastos_gerais", "comunicacao"), "relatório slides 2 e 3")
add("entre_fontes", "Ocupação 2026 (condomínio, energia, taxas): fora do custo da Eda.xlsx", 0.0, "Eda.xlsx G42:G44", g("ocupacao"), "relatório slide 3")
rec26 = 21210.70 + sum(tu["tot"]["saldo"] for tu in T.TURMAS_2026) + T.AULAS_GRAVADAS_TOTAL_ANO
add("entre_fontes", "Receita 2026 da Eda.xlsx G47 contra receitas gerais + saldos líquidos das turmas + aulas gravadas do relatório", e("receita_caixa"), "Eda.xlsx G47", round(rec26, 2), "relatório slides 2, 4 a 7")
add("entre_fontes", "Resultado 2026: Eda.xlsx G52 contra relatório (total realizado + orçado)", e("resultado_sem_imobilizado"), "Eda.xlsx G52", -441089.93, "relatório slide 9")
add("entre_fontes", "Resultado 2026: Eda_Dashboard G38 (estimado) contra relatório", e("resultado_completo_informado", 2026, "EDA_DASH"), "Eda_Dashboard G38", -441089.93, "relatório slide 9")
add("entre_fontes", "Resultado 2026: proposta orçamentária contra total realizado + orçado", -437054.26, "relatório slide 9", -441089.93, "relatório slide 9")
add("entre_fontes", "Custo fixo da sede: orçamento anual da Eda.xlsx (M18) contra ocupação 2026 do relatório", 75736.96, "Eda.xlsx M18", g("ocupacao"), "relatório slide 3")

folha = q("SELECT ROUND(SUM(valor),2) FROM relatorio_turma_mensal WHERE componente IN ('folha','impostos')")
add("entre_fontes", "Folha docente e impostos das turmas em 2026 (relatório) contra o que a Eda.xlsx põe no custo de 2026", folha, "relatorio_turma_mensal", 0.0, "Eda.xlsx G42:G44 (sem docente)")
# 6. Matrículas contra alunos declarados.
for cod, turma in (("TR-2025-142", "MP1.M.25"), ("TR-2026-66", "MP1.M.26")):
    add("entre_fontes", f"Alunos {turma}: linhas da base de vendas contra alunos declarados no relatório ({cod})", float(q("SELECT COUNT(*) FROM matricula WHERE turma_codigo=?", turma)), "Compilacao_Vendas BASE", float(q("SELECT alunos_declarados FROM produto_turma WHERE codigo=?", cod)), "relatório")
add("entre_fontes", "Turma MP1.M.26: venda contratada (competência) contra receita de caixa em 2026 no relatório (mar a dez, out a dez orçado)",
    q("SELECT ROUND(SUM(valor_pago),2) FROM matricula WHERE turma_codigo='MP1.M.26'"), "Compilacao_Vendas", 198546.39, "relatório slide 5")

# 7. Possível dupla contagem nas receitas provisionadas.
add("relatorio_interno", "Receita provisionada de abril (slide 2) igual à receita de abril de Exercícios (slide 5)", 676.75, "slide 2", 676.75, "slide 5")

# 8. Carga horária: modelo da Sheet contra o que o relatório mostra de folha da turma de 2026.
add("entre_fontes", "Custo docente atual da turma regular (Sheet: 612 h a R$ 370) contra folha da TR-2026-66 em 2026 no relatório (abr a dez)", 226440.0, "Sheet Disciplinas!B3", 112625.0, "relatório slide 5")

# 9. Competência: confere com a análise já adotada (charts.py).
add("analise", "Resultado 2027 com corte de R$ 88 mil (memória do projeto: +R$ 67,0 mil)", q("SELECT resultado FROM resultado_competencia WHERE periodo='2027_corte_88mil'"), "resultado_competencia", 67000.0, "memória do projeto (charts.py), +R$ 67,0 mil arredondado", tol=50)
add("analise", "Resultado 2027 com adequação de carga horária (memória do projeto: +R$ 61,4 mil)", q("SELECT resultado FROM resultado_competencia WHERE periodo='2027_carga_horaria'"), "resultado_competencia", 61400.0, "memória do projeto, arredondado", tol=50)
add("analise", "Resultado 2027 com leitura orientada (memória do projeto: +R$ 68,6 mil)", q("SELECT resultado FROM resultado_competencia WHERE periodo='2027_carga_horaria_leitura_orientada'"), "resultado_competencia", 68600.0, "memória do projeto, arredondado", tol=50)
con.executemany("INSERT INTO reconciliacao (tema, descricao, valor_a, origem_a, valor_b, origem_b, diferenca, situacao) VALUES (?,?,?,?,?,?,?,?)", R)
