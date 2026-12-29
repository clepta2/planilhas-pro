# planilhas-pro

API de ingestão de planilhas CSV e XLSX em Cloudflare Workers.
Recebe a planilha, devolve estrutura, linhas tipadas, estatística por coluna,
séries para gráfico e resumo para relatório. Parser CSV próprio (RFC 4180) e
leitor XLSX próprio de OOXML, sem dependência e sem fonte externa em tempo de
uso. Nada fica guardado: sem KV, sem banco.

Base: `https://planilhas-pro-api.lukbras847.workers.dev`

## Rotas

- `GET /health` — saúde e versão
- `GET /api/planilhas` — índice das rotas
- `POST /api/planilhas/analisar` — recebe CSV (corpo `text/csv` ou JSON `{csv}`) ou XLSX (corpo binário ou JSON `{xlsx_base64}`) e devolve a análise; também aceita `GET` com `?csv=` para textos pequenos
- `GET /api/planilhas/exemplo` — CSV de exemplo com a análise dele
- `GET /fontes` — como a leitura é feita, limites e limitações
- `GET /openapi.json` — OpenAPI

## Uso

Leitura pública, sem chave. Escrita e exclusão (PUT, PATCH, DELETE) respondem 405;
o único POST é o de análise, que processa e devolve sem guardar nada.
Limites por chamada: 256 KB, 5.000 linhas de dados e 100 colunas.
Cota: 300 pontos por minuto por IP, contagem aproximada por isolate
(analisar custa 5 pontos, o resto custa 1).

## Código

`worker.js` é o código vivo do worker `planilhas-pro-api` (conta lukbras847),
gravado em 2026-12-28 a partir da versão `9b9883d8` (deployment `42b90652`)
publicada na Cloudflare.
