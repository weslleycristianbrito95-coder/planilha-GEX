# QQQ — GEX · DEX · Vanna (Streamlit)

App que replica os cálculos da planilha **grafico QQQ**: você importa a cadeia
de opções do mesmo jeito que cola na planilha (até a coluna V) e ele devolve
somente os gráficos de **GEX**, **DEX** e **Vanna (VEX)** por strike, com
cartões de spot, Call Wall, Put Wall, Net DEX e Net VEX.

## Formato dos dados (igual à planilha)

Cole o texto (Ctrl+V) ou envie CSV/XLSX com esta estrutura:

| Linha | Conteúdo |
|---|---|
| 1 | Nome do ativo / Last (opcional) |
| 2 | Data e **spot do QQQ na coluna B** (opcional; dá para ajustar no app) |
| 3 | Cabeçalhos: `Expiration Date`, calls (Last Sale, Net, Bid, Ask, Volume, IV, Delta, Gamma, Open Interest), `Strike`, puts (Last Sale, Net, Bid, Ask, Volume, IV, Delta, Gamma, Open Interest) |
| 4+ | Um strike por linha: calls nas colunas A:K, **Strike na coluna L**, puts em M:V |

Aceita separador tab (colar do Excel/planilha), `;` ou `,`, e decimal com
vírgula ou ponto. Também aceita colar só o cabeçalho + dados, ou só os dados.
O arquivo `dados_exemplo.csv` tem uma amostra real para testar (botão
**Usar dados de exemplo** no app).

## Cálculos (réplica das fórmulas da planilha)

- `GEX = Gamma_call·OI_call·Volume_call·100·spot²·0,01 − Gamma_put·OI_put·Volume_put·100·spot²·0,01`
- `DEX = Delta_call·OI_call·Volume_call·100 + Delta_put·OI_put·Volume_put·100`
- `Vanna = −pdf(d1)·(d1 − IV)/IV · OI`, com `d1` obtido invertendo o delta
  (`NORM.S.INV`); `VEX = Vanna_call − Vanna_put`, excluindo do gráfico os
  strikes com IV = 0, como na planilha.

## Rodar local

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Subir no GitHub

1. Crie um repositório novo no GitHub (ex.: `grafico-qqq-streamlit`), sem README inicial.
2. Nesta pasta, rode (troque `SEU_USUARIO`):

```bash
git remote add origin https://github.com/SEU_USUARIO/grafico-qqq-streamlit.git
git branch -M main
git push -u origin main
```

(Se a pasta ainda não for um repositório: `git init && git add . && git commit -m "App QQQ GEX DEX Vanna"` antes.)

## Publicar no Streamlit Community Cloud

1. Acesse https://share.streamlit.io e entre com sua conta do GitHub.
2. **Create app → Deploy a public app from GitHub**.
3. Repository: `SEU_USUARIO/grafico-qqq-streamlit` · Branch: `main` · Main file path: `app.py`.
4. Clique em **Deploy**. O `requirements.txt` é instalado automaticamente.
5. Depois, cada `git push` atualiza o app publicado sozinho.
