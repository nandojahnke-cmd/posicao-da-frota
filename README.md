# Posicao da Frota

Aplicativo local para conferir se os carros disponiveis da locadora estao na mesma posicao do sistema e se as chaves estao no lugar correto.

## Como usar

1. Abra o arquivo `index.html` no navegador.
2. Envie a planilha diaria da frota em `.xls` ou `.xlsx`.
3. Informe o nome do conferente.
4. Escolha a agencia e marque uma ou mais posicoes para conferir.
5. Toque em `Iniciar conferencia dos carros`.
6. Na etapa `Carros`, as placas aparecem agrupadas por posicao. Marque `OK` ou `NOK` para cada placa e ajuste a `Posicao fisica` quando o carro estiver em outro local.
7. Depois que todos os carros selecionados estiverem marcados, toque em `Conferir chaves`.
8. Na etapa `Chaves`, o app mostra apenas a conferencia de chaves para as placas selecionadas.
9. Toque em `Finalizar` para salvar no historico local e baixar o relatorio PDF.

## Colunas lidas da planilha

- Coluna B: placa
- Coluna C: modelo
- Coluna D: grupo
- Coluna F: agencia
- Coluna G: posicao no sistema

## Observacoes

- O historico fica salvo no navegador usado no aparelho.
- O historico permite buscar por nome, conferente, data, placa, agencia, modelo, grupo, posicao ou observacao.
- O relatorio PDF contem todas as placas conferidas e pode ser compartilhado com a equipe.
- O historico permite baixar novamente o PDF com respostas limpas em `OK` ou `NOK`.
- A leitura de Excel usa uma biblioteca carregada pela internet. Se quiser usar totalmente offline, o proximo passo e empacotar essa biblioteca dentro do projeto.
