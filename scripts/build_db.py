"""Monta o banco de dados da EDA (SQLite + CSVs) a partir das fontes primárias.

Uso: python -I scripts/build_db.py <pasta_planilhas> <arquivo_pptx_ou_-> <json_sheet_carga_horaria>

- <pasta_planilhas>: contém Eda.xlsx, Eda_Dashboard.xlsx e Compilacao_Vendas_2022_2026.xlsx.
- <arquivo_pptx>: o relatório do 3º trimestre, só para registrar o hash; os valores vêm
  de scripts/transcricao_pptx_3tri_2026.py, porque as tabelas do pptx são imagens.
- <json_sheet_carga_horaria>: fontes/sheet_rebalanceamento_rev8.json, cópia das células da
  Claude Sheet de rebalanceamento lida pelo conector (revisão 8).

Saídas: dados/eda.sqlite e dados/csv/<tabela>.csv.
Decisão de privacidade: a planilha de vendas traz nomes de alunos. O banco guarda só um
código de aluno (A0001...), atribuído pela ordem alfabética do nome normalizado; o nome não
entra no repositório nem no banco.
"""
import csv, hashlib, json, os, re, sqlite3, sys, unicodedata
from pathlib import Path

import openpyxl

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))
import transcricao_pptx_3tri_2026 as T  # noqa: E402

PASTA, PPTX, SHEET_JSON = Path(sys.argv[1]), sys.argv[2], Path(sys.argv[3])
SAIDA = RAIZ / "dados"; (SAIDA / "csv").mkdir(parents=True, exist_ok=True)
DB = SAIDA / "eda.sqlite"
if DB.exists(): DB.unlink()
con = sqlite3.connect(DB)
con.executescript((RAIZ / "esquema.sql").read_text(encoding="utf-8"))
cur = con.cursor()
r2 = lambda x: None if x is None else round(x + 0.0, 2)

def sha(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest() if p != "-" and Path(p).exists() else None

# ---------------------------------------------------------------- fontes
FONTES = [
    ("EDA_XLSX", "Eda.xlsx", "planilha", "Planilha financeira da EDA, aba Planilha3: custo fixo Graça Aranha, custos adicionais e evolução 2021 a 2026 (receita de caixa).", None, sha(PASTA / "Eda.xlsx")),
    ("EDA_DASH", "Eda_Dashboard.xlsx", "planilha", "Mesmos dados da Eda.xlsx em aba Dados, com resultado 2026 digitado como estimado para fechamento.", None, sha(PASTA / "Eda_Dashboard.xlsx")),
    ("VENDAS", "Compilacao_Vendas_2022_2026.xlsx", "planilha", "Base de matrículas das turmas regulares MP1.M.22 a MP1.M.26 (aba BASE), com valor pago, desconto e valor de tabela.", None, sha(PASTA / "Compilacao_Vendas_2022_2026.xlsx")),
    ("REL_3TRI_2026", "2026_EDA terceiro-trimestre.pptx", "relatorio", "Relatório do 3º trimestre de 2026 da EDA/AMPERJ. Tabelas em imagem, transcritas manualmente (scripts/transcricao_pptx_3tri_2026.py); imagens em fontes/relatorio_3tri_2026/.", "2026-09-30", sha(PPTX)),
    ("SHEET_CH", "Claude Sheet: Turma Regular MP 2026 Manhã - Rebalanceamento da carga horária (rev. 8)", "planilha_online", "Grade por disciplina e docente, premissas do rebalanceamento e cenário de leitura orientada. Cópia das células em fontes/sheet_rebalanceamento_rev8.json.", "2026-12-09", sha(SHEET_JSON)),
    ("ANALISE_COMP", "eda-competencia/charts.py", "analise", "Análise por competência já adotada no projeto (gráficos de 09/12/2026): receita = venda da turma regular no ano da turma; custos da Eda.xlsx sem imobilizado.", "2026-12-09", None),
    ("DERIVADO", "scripts/build_db.py", "derivado", "Valores calculados por este script a partir das demais fontes.", None, None),
]
cur.executemany("INSERT INTO fonte VALUES (?,?,?,?,?,?)", FONTES)

# ---------------------------------------------------------------- Eda.xlsx
def termos(formula):
    """Quebra '=a+b-c' em parcelas com sinal. Retorna [] se não for soma de constantes."""
    if not isinstance(formula, str) or not formula.startswith("="): return []
    corpo = formula[1:].replace(" ", "")
    if not re.fullmatch(r"[-+]?\d+(\.\d+)?([-+]\d+(\.\d+)?)*", corpo): return []
    return [float(t) for t in re.findall(r"[-+]?\d+(?:\.\d+)?", corpo)]

ANOS = {"B": 2021, "C": 2022, "D": 2023, "E": 2024, "F": 2025, "G": 2026}
CONTAS = {42: "administrativo", 43: "coordenacao", 44: "custos_diretos", 45: "custo_total", 47: "receita_caixa",
          52: "resultado_sem_imobilizado", 38: "resultado_completo_informado"}
for fid, arq, aba in [("EDA_XLSX", "Eda.xlsx", "Planilha3"), ("EDA_DASH", "Eda_Dashboard.xlsx", "Dados")]:
    wf = openpyxl.load_workbook(PASTA / arq)[aba]
    wv = openpyxl.load_workbook(PASTA / arq, data_only=True)[aba]
    for lin, conta in CONTAS.items():
        for col, ano in ANOS.items():
            f, v = wf[f"{col}{lin}"].value, wv[f"{col}{lin}"].value
            if v is None: continue
            natureza = "caixa"
            if conta == "resultado_completo_informado": natureza = "estimado" if (fid == "EDA_DASH" and ano == 2026) else "informado"
            cur.execute("INSERT INTO planilha_eda_anual (fonte_id, celula, ano, conta, valor, formula_original, natureza) VALUES (?,?,?,?,?,?,?)",
                        (fid, f"{aba}!{col}{lin}", ano, conta, r2(v), f if isinstance(f, str) else None, natureza))
            if fid == "EDA_XLSX":
                for i, t in enumerate(termos(f), 1):
                    cur.execute("INSERT INTO planilha_eda_parcela VALUES (?,?,?,?,?,?)", (fid, f"{aba}!{col}{lin}", ano, conta, i, r2(t)))
    if fid == "EDA_XLSX":
        meses = [wv.cell(6, c).value for c in range(2, 14)]
        for lin in range(7, 15):
            rub = wv.cell(lin, 1).value
            for c in range(2, 14):
                cur.execute("INSERT INTO custo_fixo_graca_aranha VALUES (?,?,?,?,?,?)", (fid, f"{aba}!{openpyxl.utils.get_column_letter(c)}{lin}", c - 1, meses[c - 2], rub, r2(wv.cell(lin, c).value)))
        for lin in (22, 23):
            cur.execute("INSERT INTO custo_adicional VALUES (?,?,?,?)", (fid, f"{aba}!B{lin}", wv.cell(lin, 1).value, r2(wv.cell(lin, 2).value)))

# ---------------------------------------------------------------- vendas (pseudonimizadas)
def norm(s):
    s = unicodedata.normalize("NFKD", (s or "").strip().lower())
    return " ".join("".join(ch for ch in s if not unicodedata.combining(ch)).split())
wv = openpyxl.load_workbook(PASTA / "Compilacao_Vendas_2022_2026.xlsx", data_only=True)["BASE"]
linhas = list(wv.iter_rows(min_row=2, values_only=True))
codigos = {n: f"A{i:04d}" for i, n in enumerate(sorted({norm(l[0]) for l in linhas}), 1)}
for i, (nome, pago, desc, tipo, tabela, turma) in enumerate(linhas, 2):
    desc_num = desc if isinstance(desc, (int, float)) else None
    cur.execute("INSERT INTO matricula (fonte_id, localizacao, turma_codigo, ano_turma, aluno_codigo, valor_tabela, pct_desconto, pct_desconto_original, tipo_desconto, tipo_desconto_normalizado, valor_pago) VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                ("VENDAS", f"BASE!A{i}:F{i}", turma, 2000 + int(turma[-2:]), codigos[norm(nome)], r2(tabela), desc_num,
                 None if desc is None else str(desc), tipo, (tipo or "").strip().upper().replace("DIREITORIA", "DIRETORIA") or None, r2(pago)))

# ---------------------------------------------------------------- relatório 3º tri 2026
sit = lambda m: "realizado" if m <= 9 else "a_realizar"
for g, rub, sl, vals in T.GERAL_FOLHAS:
    for m, v in enumerate(vals, 1):
        if v is None: continue
        cur.execute("INSERT INTO relatorio_lancamento_mensal (fonte_id, slide, quadro, ano, mes, situacao, grupo, rubrica, valor) VALUES (?,?,?,?,?,?,?,?,?)",
                    ("REL_3TRI_2026", sl, "EDA 2026 - GERAL", 2026, m, sit(m), g, rub, v))
for g, lab, sl, vals, tot in T.GERAL_TOTAIS:
    for m, v in enumerate(vals, 1):
        if v is not None:
            cur.execute("INSERT INTO relatorio_total_informado VALUES (?,?,?,?,?,?,?)", ("REL_3TRI_2026", sl, "EDA 2026 - GERAL", g, lab, m, v))
    cur.execute("INSERT INTO relatorio_total_informado VALUES (?,?,?,?,?,?,?)", ("REL_3TRI_2026", sl, "EDA 2026 - GERAL", g, lab, None, tot))
for rub, tot in T.GERAL_TOTAL_RUBRICA.items():
    g = next(x[0] for x in T.GERAL_FOLHAS if x[1] == rub)
    sl = next(x[2] for x in T.GERAL_FOLHAS if x[1] == rub)
    cur.execute("INSERT INTO relatorio_total_informado VALUES (?,?,?,?,?,?,?)", ("REL_3TRI_2026", sl, "EDA 2026 - GERAL (total da rubrica)", g, rub, None, tot))

MAPA_COMPILACAO = {"TR-2025-142": "MP1.M.25", "TR-2026-66": "MP1.M.26"}
for tu in T.TURMAS_2026:
    cur.execute("INSERT INTO produto_turma VALUES (?,?,?,?,?,?,?,?)", (tu["codigo"], tu["nome"], tu["tipo"], tu["periodo"], tu["alunos"], MAPA_COMPILACAO.get(tu["codigo"]), "REL_3TRI_2026", f"slide {tu['slide']}, {tu['imagem']}"))
    for comp in ("receita", "folha", "impostos", "saldo"):
        for m, v in enumerate(tu[comp], 1):
            if v is not None:
                cur.execute("INSERT INTO relatorio_turma_mensal VALUES (?,?,?,?,?,?,?)", ("REL_3TRI_2026", tu["slide"], tu["codigo"], 2026, m, comp, v))
        if tu["tot"][comp] is not None:
            cur.execute("INSERT INTO relatorio_total_informado VALUES (?,?,?,?,?,?,?)", ("REL_3TRI_2026", tu["slide"], tu["nome"], "turma", comp, None, tu["tot"][comp]))
cur.execute("INSERT INTO produto_turma VALUES (?,?,?,?,?,?,?,?)", ("AULAS-GRAVADAS-2026", "Aulas gravadas", "gravadas", "mai a set/26", None, None, "REL_3TRI_2026", "slide 7, s7_Imagem_3.png"))
for prod, d, tot in T.AULAS_GRAVADAS:
    for m, v in d.items():
        cur.execute("INSERT INTO relatorio_aulas_gravadas_mensal VALUES (?,?,?,?,?,?)", ("REL_3TRI_2026", 7, prod, 2026, m, v))
    if tot is not None:
        cur.execute("INSERT INTO relatorio_total_informado VALUES (?,?,?,?,?,?,?)", ("REL_3TRI_2026", 7, "AULAS GRAVADAS", "gravadas", prod, None, tot))
for m, v in T.AULAS_GRAVADAS_TOTAL_MES.items():
    cur.execute("INSERT INTO relatorio_total_informado VALUES (?,?,?,?,?,?,?)", ("REL_3TRI_2026", 7, "AULAS GRAVADAS", "gravadas", "Total do mês", m, v))
cur.execute("INSERT INTO relatorio_total_informado VALUES (?,?,?,?,?,?,?)", ("REL_3TRI_2026", 7, "AULAS GRAVADAS", "gravadas", "TOTAL - 2026", None, T.AULAS_GRAVADAS_TOTAL_ANO))
for m, v in enumerate(T.RESULTADO_APOS_TURMAS, 1):
    cur.execute("INSERT INTO relatorio_total_informado VALUES (?,?,?,?,?,?,?)", ("REL_3TRI_2026", 7, "RESULTADO APÓS O INÍCIO DAS TURMAS", "resultado", "Resultado após o início das turmas", m, v))
cur.execute("INSERT INTO relatorio_total_informado VALUES (?,?,?,?,?,?,?)", ("REL_3TRI_2026", 7, "RESULTADO APÓS O INÍCIO DAS TURMAS", "resultado", "Resultado após o início das turmas", None, T.RESULTADO_APOS_TURMAS_TOTAL))
for ano, vals in T.DESPESA_ADM.items():
    for m, v in enumerate(vals, 1):
        cur.execute("INSERT INTO relatorio_despesa_adm_comparativo VALUES (?,?,?,?,?,?)", ("REL_3TRI_2026", 8, ano, m, "realizado" if ano == 2025 or m <= 9 else "a_realizar", v))
    cur.execute("INSERT INTO relatorio_total_informado VALUES (?,?,?,?,?,?,?)", ("REL_3TRI_2026", 8, f"DESPESA DE ADMINISTRAÇÃO - {ano}", "administracao", "TOTAL", None, T.DESPESA_ADM_TOTAL[ano]))
IND = [("resultado_realizado_jan_set_2026", "2026-09-30", T.REALIZADO_JAN_SET, "Resultado realizado de janeiro a setembro de 2026 (após o início das turmas)", "slide 7 e 9"),
       ("resultado_orcado_out_dez_2026", "2026-12-31", T.A_REALIZAR_OUT_DEZ, "Resultado orçado de outubro a dezembro de 2026", "slide 7 e 9"),
       ("resultado_total_2026_comparativo", "2026-12-31", -441089.93, "Total realizado + orçado no quadro Comparativo", "slide 9"),
       ("resultado_total_2026_quadro_mensal", "2026-12-31", T.RESULTADO_APOS_TURMAS_TOTAL, "Total do quadro Resultado após o início das turmas", "slide 7"),
       ("proposta_orcamentaria_2026", "2026-12-31", -437054.26, "Proposta orçamentária (resultado previsto para 2026)", "slide 9"),
       ("resultado_antes_turmas_2026", "2026-12-31", -539506.91, "Resultado antes do início das turmas, total 2026", "slide 3"),
       ("ativo_gerencial_eda", "2026-09-30", T.ATIVO_GERENCIAL_2026_09_30, "Ativo gerencial da EDA", "slide 9"),
       ("emprestimo_amperj", "2026-09-30", T.EMPRESTIMO_AMPERJ, "Empréstimo AMPERJ (saldo informado junto ao ativo gerencial)", "slide 9")]
for k, d, v, desc, loc in IND:
    cur.execute("INSERT INTO indicador VALUES (?,?,?,?,?,?)", (k, d, v, desc, "REL_3TRI_2026", loc))

# ---------------------------------------------------------------- Sheet de carga horária
sj = json.loads(SHEET_JSON.read_text(encoding="utf-8"))
val = lambda c: (c.get("value") if isinstance(c, dict) and "formula" in c else c)
num = lambda c: (val(c).get("number") if isinstance(val(c), dict) else val(c))
disc = sj["Disciplinas"]
for lin in range(13, 41):
    row = disc[str(lin)]
    cur.execute("INSERT INTO carga_horaria_disciplina VALUES (?,?,?,?,?,?,?,?,?)", ("SHEET_CH", f"Disciplinas!A{lin}:H{lin}", row[0], row[1], int(row[5]), int(row[6]), num(row[2]), num(row[3]), row[7]))
for lin in range(1, 10):
    row = disc[str(lin)]
    c = row[1]
    cur.execute("INSERT INTO cenario_parametro VALUES (?,?,?,?,?)", ("SHEET_CH", f"Disciplinas!B{lin}", row[0], num(c), c.get("formula") if isinstance(c, dict) and "formula" in c else None))
lo = sj["Leitura orientada"]
for lin in (3, 4, 5, 6, 8, 9, 10, 11, 12, 13, 14, 15):
    row = lo[str(lin)]; c = row[1]
    cur.execute("INSERT INTO cenario_parametro VALUES (?,?,?,?,?)", ("SHEET_CH", f"Leitura orientada!B{lin}", row[0], num(c), c.get("formula") if isinstance(c, dict) and "formula" in c else None))
cur.execute("INSERT INTO cenario_parametro VALUES (?,?,?,?,?)", ("SHEET_CH", "Leitura orientada!A17", lo["17"][0], None, None))

# ---------------------------------------------------------------- resultado por competência (derivado)
# Reproduz eda-competencia/charts.py: receita = soma do valor pago das matrículas da turma do ano;
# custos = administrativo + coordenação + custos diretos da Eda.xlsx (sem imobilizado).
custos = {a: {c: v for c, v in cur.execute("SELECT conta, valor FROM planilha_eda_anual WHERE fonte_id='EDA_XLSX' AND ano=?", (a,))} for a in range(2021, 2027)}
venda = dict(cur.execute("SELECT ano_turma, ROUND(SUM(valor_pago),2) FROM matricula GROUP BY ano_turma"))
for a in range(2022, 2027):
    c = custos[a]; tot = c["administrativo"] + c["coordenacao"] + c["custos_diretos"]
    cur.execute("INSERT INTO resultado_competencia VALUES (?,?,?,?,?,?,?,?,?,?)", (str(a), "realizado", venda[a], r2(c["administrativo"]), r2(c["coordenacao"]), r2(c["custos_diretos"]), r2(tot), r2(venda[a] - tot), "DERIVADO", "receita: matricula; custos: planilha_eda_anual EDA_XLSX"))
adm26, coo26, dir25 = custos[2026]["administrativo"], custos[2026]["coordenacao"], custos[2025]["custos_diretos"]
econ_ch = 226440 - 144000; econ_lo = 144000 - 136800
for cen, corte, nota in [("2027_corte_88mil", 88000, "venda e diretos de 2025; adm + coord de 2026 menos corte de R$ 88.000"),
                         ("2027_carga_horaria", econ_ch, "venda e diretos de 2025; adm + coord de 2026 menos economia docente de R$ 82.440 (612 h a R$ 370 para 360 h a R$ 400); alternativa ao corte de 88 mil, não somada"),
                         ("2027_carga_horaria_leitura_orientada", econ_ch + econ_lo, "cenário de carga horária mais R$ 7.200 da leitura orientada (36 h a R$ 200/h, valor-hora hipotético)")]:
    tot = adm26 + coo26 - corte + dir25
    cur.execute("INSERT INTO resultado_competencia VALUES (?,?,?,?,?,?,?,?,?,?)", (cen, "projecao", venda[2025], r2(adm26 - corte), r2(coo26), r2(dir25), r2(tot), r2(venda[2025] - tot), "DERIVADO", nota))

con.commit()
exec((RAIZ / "scripts" / "reconciliacao.py").read_text(encoding="utf-8"), {"con": con, "T": T})
exec((RAIZ / "scripts" / "ressalvas.py").read_text(encoding="utf-8"), {"con": con})
con.commit()

for (tab,) in con.execute("SELECT name FROM sqlite_master WHERE type IN ('table','view') AND name NOT LIKE 'sqlite_%' ORDER BY name"):
    c2 = con.execute(f"SELECT * FROM {tab}")
    with open(SAIDA / "csv" / f"{tab}.csv", "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh); w.writerow([d[0] for d in c2.description]); w.writerows(c2.fetchall())
con.execute("VACUUM"); con.close()
print("ok", DB)
