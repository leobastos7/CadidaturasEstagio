# CadidaturasEstágio

Site para acompanhar candidaturas de estágio e trainee pelo celular, com filtro por chance de ser chamado (Alta, Média, Baixa), por status (enviada ou pendente) e busca por texto.

## Atualizar os dados
1. Atualize a planilha `controle_candidaturas_estagio_trainee.xlsx`.
2. Rode `python3 gerar_dados.py caminho/da/planilha.xlsx` (precisa de `openpyxl`).
3. Faça commit do `data.js` gerado. O GitHub Pages publica sozinho.
