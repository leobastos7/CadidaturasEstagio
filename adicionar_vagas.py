"""Acrescenta vagas novas (pendentes) à planilha e regenera o data.js do site.

Uso: python3 adicionar_vagas.py novas.json
novas.json é uma lista de objetos com as chaves:
  Empresa, Vaga, Tipo, Modelo de Trabalho, Salário / Bolsa-auxílio, Benefícios,
  Chance ("Alta", "Média" ou "Baixa"), Motivo, Análise de Cultura, Currículo Utilizado,
  Link da Vaga, Prazo, Status (opcional)
Vagas cujo link já está na planilha são ignoradas.
"""
import json, sys, subprocess, pathlib
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment

AQUI = pathlib.Path(__file__).resolve().parent
PLAN = AQUI / "controle_candidaturas_estagio_trainee.xlsx"
COLS = ["Data da Candidatura", "Empresa", "Vaga", "Tipo", "Modelo de Trabalho", "Salário / Bolsa-auxílio",
        "Benefícios", "Chance de ser chamado", "Análise de Cultura", "Currículo Utilizado", "Link da Vaga"]
TRI = ["Empresa", "Vaga", "Tipo", "Modelo de Trabalho", "Prazo", "Chance (prévia)", "Currículo gerado", "Status", "Link da Vaga"]
THIN = Side(style="thin", color="C8CED4")
AMARELO = PatternFill("solid", start_color="FFF4CC")


def estilo(ws, r, n):
    for c in range(1, n + 1):
        cell = ws.cell(row=r, column=c)
        cell.font = Font(name="Arial", size=10)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        cell.border = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)


def main(arq):
    novas = json.load(open(arq, encoding="utf-8"))
    wb = load_workbook(PLAN)
    ws, tri = wb["Candidaturas"], wb["Triagem"]
    links = {str(ws.cell(r, 11).value).strip() for r in range(2, ws.max_row + 1)}
    add = 0
    for v in novas:
        link = v["Link da Vaga"].strip()
        if link in links or v.get("Chance") not in ("Alta", "Média", "Baixa"):
            continue
        links.add(link); add += 1
        r = ws.max_row + 1
        vals = ["Pendente (não enviada)", v["Empresa"], v["Vaga"], v.get("Tipo", "Estágio"), v["Modelo de Trabalho"],
                v.get("Salário / Bolsa-auxílio", "Não informado"), v.get("Benefícios", "Não informados na vaga"),
                v["Chance"], v.get("Análise de Cultura", ""), v.get("Currículo Utilizado", ""), link]
        for c, val in enumerate(vals, 1):
            ws.cell(r, c, val)
        estilo(ws, r, 11)
        for c in range(1, 12):
            ws.cell(r, c).fill = AMARELO
        ws.cell(r, 1).comment = Comment("Candidatura ainda não enviada. Troque pela data real ao se candidatar.", "Claude")
        if v.get("Motivo"):
            cm = Comment(v["Motivo"], "Claude"); cm.width, cm.height = 320, 140
            ws.cell(r, 8).comment = cm
        ws.cell(r, 8).alignment = Alignment(horizontal="center", vertical="top")
        ws.cell(r, 11).hyperlink = link
        ws.cell(r, 11).font = Font(name="Arial", size=10, color="2C5F8A", underline="single")
        t = tri.max_row + 1
        tvals = [v["Empresa"], v["Vaga"], v.get("Tipo", "Estágio"), v["Modelo de Trabalho"], v.get("Prazo", "Não informado"),
                 v["Chance"], v.get("Currículo Utilizado", ""), v.get("Status", "A candidatar (manual)"), link]
        for c, val in enumerate(tvals, 1):
            tri.cell(t, c, val)
        estilo(tri, t, 9)
        if v.get("Motivo"):
            tri.cell(t, 6).comment = Comment(v["Motivo"], "Claude")
        tri.cell(t, 9).hyperlink = link
        tri.cell(t, 9).font = Font(name="Arial", size=10, color="2C5F8A", underline="single")
    for w in (ws, tri):
        w.auto_filter.ref = f"A1:{w.cell(1, w.max_column).column_letter}{w.max_row}"
    wb.save(PLAN)
    subprocess.run([sys.executable, str(AQUI / "gerar_dados.py"), str(PLAN)], check=True, cwd=AQUI)
    print(f"{add} vaga(s) nova(s) adicionada(s)")


if __name__ == "__main__":
    main(sys.argv[1])
