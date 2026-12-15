# Generates docs/Exemplo-Rastreador.xlsx, the sample model used for testing.
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.comments import Comment

wb = Workbook()
A = "Arial"
BLUE = Font(name=A, color="0000FF"); BLACK = Font(name=A); GREEN = Font(name=A, color="008000")
BOLD = Font(name=A, bold=True); TITLE = Font(name=A, bold=True, size=13)
NUM = '#,##0;(#,##0);-'; PCT = '0.0%;(0.0%);-'
years = ["2027", "2028", "2029"]; cols = ["B", "C", "D"]

def head(ws, title, unit="R$ mil"):
    ws["A1"] = title; ws["A1"].font = TITLE
    ws["A2"] = f"Valores em {unit}. Exemplo fictício para testar o Rastreador de Fórmulas."; ws["A2"].font = Font(name=A, italic=True, color="666666")
    ws.column_dimensions["A"].width = 34
    for c in cols: ws.column_dimensions[c].width = 13

# Leia-me
ws = wb.active; ws.title = "Leia-me"
ws.column_dimensions["A"].width = 100
lines = [
 ("Pasta de teste do Rastreador de Fórmulas", TITLE),
 ("Mini modelo financeiro fictício: Premissas > Receita > DRE > Fluxo de Caixa.", BLACK),
 ("", BLACK),
 ("Sugestões de teste:", BOLD),
 ("1. Vá em 'Fluxo de Caixa'!B10 (Total do fluxo de caixa livre) e clique em Analisar seleção. Abra os precedentes nível a nível até chegar às premissas.", BLACK),
 ("2. Vá em Premissas!B4 (alíquota de IR, nome definido TaxRate) e veja os dependentes: quem usa essa premissa.", BLACK),
 ("3. Vá em DRE!C8: a fórmula tem um número fixo (1.05) e o painel sinaliza isso.", BLACK),
 ("4. Vá em 'Fluxo de Caixa'!B12: usa INDIRECT, e o painel avisa que o rastreamento pode ficar incompleto.", BLACK),
 ("5. Marque 'Seguir seleção' e clique em células diferentes: o painel acompanha.", BLACK),
 ("6. A aba Testes tem uma célula para cada item do roteiro de teste da versão atual (veja o CHANGELOG).", BLACK),
 ("", BLACK),
 ("Cores: azul = valor digitado (input); preto = fórmula; verde = fórmula que puxa de outra aba.", BLACK),
]
for i, (t, f) in enumerate(lines, 1):
    ws.cell(i, 1, t).font = f

# Premissas
ws = wb.create_sheet("Premissas"); head(ws, "Premissas", "R$ mil ou %")
ws.column_dimensions["C"].width = 50
rows = [
 (3, "Crescimento anual da receita", 0.10, PCT, "Premissa fictícia"),
 (4, "Alíquota de IR e CSLL (nome: TaxRate)", 0.34, PCT, "Alíquota combinada usual no lucro real"),
 (5, "CMV (custo das mercadorias vendidas) % da receita líquida", 0.60, PCT, "Premissa fictícia"),
 (6, "Despesas operacionais no 1º ano", 150, NUM, "Premissa fictícia"),
 (7, "Receita bruta no 1º ano", 1000, NUM, "Premissa fictícia"),
 (8, "Deduções da receita (% da bruta)", 0.08, PCT, "Premissa fictícia"),
 (9, "Depreciação anual", 30, NUM, "Premissa fictícia"),
 (10, "Capex (investimento) anual", 45, NUM, "Premissa fictícia"),
 (12, "Linha da DRE usada no exemplo com INDIRECT", 11, '0', "Usado em 'Fluxo de Caixa'!B12"),
]
for r, lbl, v, fmt, src in rows:
    ws[f"A{r}"] = lbl; ws[f"A{r}"].font = BLACK
    ws[f"B{r}"] = v; ws[f"B{r}"].font = BLUE; ws[f"B{r}"].number_format = fmt
    ws[f"B{r}"].fill = PatternFill("solid", fgColor="FFFF00")
    ws[f"C{r}"] = src; ws[f"C{r}"].font = Font(name=A, color="666666", italic=True)
wb.defined_names["TaxRate"] = DefinedName("TaxRate", attr_text="Premissas!$B$4")

def years_row(ws, r=4):
    for c, y in zip(cols, years):
        ws[f"{c}{r}"] = y; ws[f"{c}{r}"].font = BOLD; ws[f"{c}{r}"].alignment = Alignment(horizontal="right")

def put(ws, r, label, formulas, fmt=NUM, bold=False):
    ws[f"A{r}"] = label; ws[f"A{r}"].font = BOLD if bold else BLACK
    for c, f in zip(cols, formulas):
        ws[f"{c}{r}"] = f
        ws[f"{c}{r}"].number_format = fmt
        cross = "!" in f
        ws[f"{c}{r}"].font = Font(name=A, bold=bold, color="008000" if cross else "000000")

# Receita
ws = wb.create_sheet("Receita"); head(ws, "Receita"); years_row(ws)
put(ws, 5, "Receita bruta", ["=Premissas!B7", "=B5*(1+Premissas!$B$3)", "=C5*(1+Premissas!$B$3)"])
put(ws, 6, "(-) Deduções", [f"=-{c}5*Premissas!$B$8" for c in cols])
put(ws, 7, "Receita líquida", [f"={c}5+{c}6" for c in cols], bold=True)

# DRE
ws = wb.create_sheet("DRE"); head(ws, "DRE (Demonstração do Resultado)"); years_row(ws)
put(ws, 5, "Receita líquida", [f"=Receita!{c}7" for c in cols])
put(ws, 6, "(-) CMV", [f"=-{c}5*Premissas!$B$5" for c in cols])
put(ws, 7, "Lucro bruto", [f"=SUM({c}5:{c}6)" for c in cols], bold=True)
put(ws, 8, "(-) Despesas operacionais", ["=-Premissas!B6", "=B8*1.05", "=C8*1.05"])
ws["C8"].comment = Comment("Número fixo 1.05 de propósito, para testar o alerta do painel.", "Teste")
put(ws, 9, "EBIT (lucro operacional)", [f"={c}7+{c}8" for c in cols], bold=True)
put(ws, 10, "(-) IR e CSLL", [f"=-MAX(0,{c}9)*TaxRate" for c in cols])
put(ws, 11, "Lucro líquido", [f"={c}9+{c}10" for c in cols], bold=True)
put(ws, 12, "Margem líquida", [f"=IF({c}5=0,0,{c}11/{c}5)" for c in cols], fmt=PCT)

# Fluxo de Caixa (name with spaces, to test quoting)
ws = wb.create_sheet("Fluxo de Caixa"); head(ws, "Fluxo de Caixa"); years_row(ws)
put(ws, 5, "Lucro líquido", [f"=DRE!{c}11" for c in cols])
put(ws, 6, "(+) Depreciação", ["=Premissas!$B$9"] * 3)
put(ws, 7, "(-) Capex", ["=-Premissas!$B$10"] * 3)
put(ws, 8, "Fluxo de caixa livre", [f"=SUM({c}5:{c}7)" for c in cols], bold=True)
ws["A10"] = "Total do fluxo de caixa livre (3 anos)"; ws["A10"].font = BOLD
ws["B10"] = "=SUM(B8:D8)"; ws["B10"].number_format = NUM; ws["B10"].font = BOLD
ws["A11"] = "Fluxo médio com ajuste de margem"; ws["A11"].font = BLACK
ws["B11"] = "=IF(B10>0,ROUND(AVERAGE(B8:D8)*(1+DRE!D12-DRE!B12),1),0)"; ws["B11"].number_format = '#,##0.0'; ws["B11"].font = GREEN
ws["A12"] = "Exemplo com INDIRECT (lucro líquido 2027)"; ws["A12"].font = BLACK
ws["B12"] = '=INDIRECT("DRE!B"&Premissas!B12)'; ws["B12"].number_format = NUM; ws["B12"].font = GREEN

# Tabela: lookup data (400 rows) used by the lookup tests
ws = wb.create_sheet("Tabela"); head(ws, "Tabela de preços (exemplo)")
ws["A4"] = "Código"; ws["B4"] = "Preço"; ws["A4"].font = BOLD; ws["B4"].font = BOLD
for i in range(400):
    r = 5 + i
    ws[f"A{r}"] = f"P{i + 1:03d}"; ws[f"A{r}"].font = BLUE
    ws[f"B{r}"] = 10 + i; ws[f"B{r}"].font = BLUE; ws[f"B{r}"].number_format = NUM

# Acumulado: a running total over 3,000 rows (each row sums from the top), for "Até o fim"
ws = wb.create_sheet("Acumulado"); head(ws, "Acumulado (soma corrida)")
ws["A4"] = "Valor"; ws["B4"] = "Acumulado"; ws["A4"].font = BOLD; ws["B4"].font = BOLD
for i in range(3000):
    r = 5 + i
    ws[f"A{r}"] = (i % 7) + 1; ws[f"A{r}"].font = BLUE
    ws[f"B{r}"] = f"=SUM($A$5:A{r})"; ws[f"B{r}"].font = BLACK; ws[f"B{r}"].number_format = NUM

# Oculta: a hidden sheet, to test going to a cell there
ws = wb.create_sheet("Oculta"); head(ws, "Aba oculta")
ws["A5"] = "Fator"; ws["B5"] = 2; ws["B5"].font = BLUE
ws.sheet_state = "hidden"

# MuitoOculta: a "very hidden" sheet (only the macro editor shows it); the panel does not show it
ws = wb.create_sheet("MuitoOculta"); head(ws, "Aba muito oculta")
ws["A5"] = "Fator"; ws["B5"] = 3; ws["B5"].font = BLUE
ws.sheet_state = "veryHidden"

# Testes: one cell per test of the checklist (CHANGELOG, "Roteiro de teste")
ws = wb.create_sheet("Testes"); head(ws, "Células para o roteiro de teste")
ws.column_dimensions["A"].width = 60; ws.column_dimensions["B"].width = 14
tests = [
 (5, "INDEX com MATCH em outra aba (célula retornada: Tabela!B254)", '=INDEX(Tabela!$B$5:$B$404,MATCH("P250",Tabela!$A$5:$A$404,0))'),
 (6, "INDEX com número fixo (célula retornada: Tabela!B254)", "=INDEX(Tabela!$B$5:$B$404,250)"),
 (7, "VLOOKUP com o 4º argumento vazio = exato (célula retornada: Tabela!B124)", '=VLOOKUP("P120",Tabela!$A$5:$B$404,2,)'),
 (8, "Usa uma célula de aba oculta (Oculta!B5)", "=Oculta!B5*10"),
 (9, "Total do acumulado (Até o fim: 3.000 inputs)", "=Acumulado!B3004"),
 (10, "SUMIFS com colunas inteiras (sem \"Outras células usadas\")", '=SUMIFS(Tabela!B:B,Tabela!A:A,"P120")'),
 (11, "Usa uma célula de aba muito oculta (MuitoOculta!B5)", "=MuitoOculta!B5*10"),
 (12, "Texto com número decimal (resultado parcial com vírgula)", '="Taxa "&10.5&"%"'),
]
for r, lbl, f in tests:
    ws[f"A{r}"] = lbl; ws[f"A{r}"].font = BLACK
    ws[f"B{r}"] = f; ws[f"B{r}"].font = GREEN; ws[f"B{r}"].number_format = NUM

for s in wb.worksheets:
    s.sheet_view.showGridLines = False
wb.active = 1
import os, sys
out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(__file__), "..", "docs", "Exemplo-Rastreador.xlsx")
wb.save(out)  # open and save in Excel (or recalculate with LibreOffice) so the values are computed
