# Projeto: Automação RPA de Relatório de Vendas

Gera `relatorio_final.xlsx` a partir de `vendas.xlsx` (consolidando por Região e Vendedor) e envia por e-mail via Outlook ou SMTP. A coluna de valores é formatada em R$.

> Para enviar o e-mail de forma simples, use: `python automacao.py --executar`.

## Requisitos
- Python 3.9+
- Instale dependências:
```bash
pip install pandas openpyxl pywin32 python-dotenv
```

## Execução rápida (com .env)
1. Crie um arquivo `.env` ao lado do `automacao.py`:
```env
SMTP_SERVER=smtp.gmail.com
SMTP_PORT=587
SMTP_SECURITY=starttls
SMTP_USER=seuemail@gmail.com
SMTP_PASSWORD=SEU_APP_PASSWORD
EMAIL_TO=destino@exemplo.com
EMAIL_SUBJECT=Relatório de Vendas
EMAIL_BODY=Olá,\n\nSegue em anexo o relatório.\nGerado automaticamente via Python RPA. \nAtenciosamente,\nDiogo José Varaschin de Oliveira
```
2. Execute (envio do e-mail):
```bash
python automacao.py --executar
```
- Tenta Outlook; se não houver, usa SMTP do `.env`.
- Envia direto.

## Exemplos
- Gerar relatório:
```bash
python automacao.py
```
- Outlook (pré-visualizar):
```bash
python automacao.py --transport outlook --preview --to email@destino.com
```
- Outlook (enviar):
```bash
python automacao.py --transport outlook --send --to email@destino.com
```
- SMTP STARTTLS (587):
```bash
set SMTP_SERVER=smtp.gmail.com
set SMTP_PORT=587
set SMTP_USER=seuemail@gmail.com
set SMTP_PASSWORD=SEU_APP_PASSWORD
set EMAIL_TO=destino@exemplo.com
python automacao.py --transport smtp --send
```
- SMTP SSL (465):
```bash
set SMTP_SERVER=smtp.gmail.com
set SMTP_PORT=465
set SMTP_SECURITY=ssl
set SMTP_USER=seuemail@gmail.com
set SMTP_PASSWORD=SEU_APP_PASSWORD
set EMAIL_TO=destino@exemplo.com
python automacao.py --transport smtp --send
```
- Anexos adicionais:
```bash
python automacao.py --attach vendas.xlsx outro.pdf --preview --to email@destino.com
```

## Parâmetros
- `--input`/`--output`, `--attach`
- `--transport` `auto|outlook|smtp`
- `--send` ou `--preview`
- `--to`, `--subject`, `--body`
- SMTP: `--smtp-server`, `--smtp-port`, `--smtp-user`, `--smtp-password-env`, `--security`

Equivalentes por ambiente: `SMTP_SERVER`, `SMTP_PORT`, `SMTP_USER`, `SMTP_PASSWORD`, `SMTP_SECURITY`, `EMAIL_TO`, `EMAIL_SUBJECT`, `EMAIL_BODY`.

## Notas
- Sem Outlook e sem SMTP completo, gera `preview_email.eml` para revisar.
- `relatorio_final.xlsx` tem a coluna de valores formatada em R$.
