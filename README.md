# acompanhamento_jnl_inscricoes

- Dashboard: abra a página e selecione o XLSX (abas `inscricoes` e `cartas_envio`) ou CSV; os dados são processados localmente.
- Sincronização: `python utils/sync_cartas_envio.py` abre um seletor; use `--csv caminho.csv` para indicar o arquivo diretamente.
- A base privada `data/inscricoes.xlsx` e seus backups em `data/backups/` são ignorados pelo Git.
