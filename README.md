# CadidaturasEstágio

Site para acompanhar candidaturas de estágio e trainee pelo celular, com filtro por chance de ser chamado (Alta, Média, Baixa), por status (enviada ou pendente) e busca por texto.

## Atualizar os dados
1. Atualize a planilha `controle_candidaturas_estagio_trainee.xlsx`.
2. Rode `python3 gerar_dados.py caminho/da/planilha.xlsx` (precisa de `openpyxl`).
3. Faça commit do `data.js` gerado. O GitHub Pages publica sozinho.

## Marcar vaga como enviada (celular e computador)
O botão "Marcar enviada" grava no arquivo `enviadas.json` deste repositório, então a marcação aparece em qualquer aparelho.
Para gravar, cada navegador precisa de um token do GitHub (fine-grained, só para este repositório, permissão *Contents: Read and write*), colado em **Configurar** no topo do site. Sem token, o site só lê as marcações.

## Busca automática de vagas
Uma tarefa agendada no Claude busca vagas novas a cada 3 dias e roda `adicionar_vagas.py novas.json`,
que acrescenta as vagas (como pendentes) na planilha `controle_candidaturas_estagio_trainee.xlsx` e regenera o `data.js`.
