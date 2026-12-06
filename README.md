# acompanhamento_jnl_inscricoes

- Painel: selecione o XLSX (abas `inscricoes` e `cartas_envio`) ou CSV; a tela mostra cartas e inscritos, sem colunas de idade ou saúde.
- Gráficos: acesse `graficos.html` pelo botão “Ver Gráficos”; os dados agregados passam entre páginas pela sessão do navegador. A página também permite carregar uma planilha diretamente.
- Sincronização: `python utils/sync_cartas_envio.py` abre um seletor; use `--csv caminho.csv` para indicar o arquivo diretamente.
- A base privada `data/inscricoes.xlsx` e seus backups em `data/backups/` são ignorados pelo Git.
