"""Gera data.js a partir da planilha controle_candidaturas_estagio_trainee.xlsx.
Uso: python3 gerar_dados.py caminho/da/planilha.xlsx"""
import json, sys
from openpyxl import load_workbook
wb = load_workbook(sys.argv[1] if len(sys.argv) > 1 else "controle_candidaturas_estagio_trainee.xlsx")
def sheet(name, chance_col):
    ws = wb[name]; hdr = [c.value for c in ws[1]]; rows = []
    for r in ws.iter_rows(min_row=2):
        if not any(c.value for c in r): continue
        d = {h: ("" if c.value is None else str(c.value)) for h, c in zip(hdr, r)}
        cm = r[chance_col - 1].comment
        d["_motivo"] = cm.text if cm else ""
        rows.append(d)
    return rows
out = {"candidaturas": sheet("Candidaturas", 8), "triagem": sheet("Triagem", 6)}
open("data.js", "w", encoding="utf-8").write("window.DADOS = " + json.dumps(out, ensure_ascii=False, indent=1) + ";\n")
print(len(out["candidaturas"]), "candidaturas,", len(out["triagem"]), "na triagem")
