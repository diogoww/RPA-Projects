import argparse, os, smtplib, ssl
from pathlib import Path
import pandas as pd
from email.message import EmailMessage


def gerar_relatorio(entrada: Path, saida: Path) -> Path:
    df = pd.concat(pd.read_excel(str(entrada), sheet_name=None).values(), ignore_index=True)
    cols = {c.lower().strip(): c for c in df.columns}
    for k, nome in {"região": "Região", "vendedor": "Vendedor", "valor": "Valor"}.items():
        if k not in cols:
            raise ValueError(f"Coluna obrigatória ausente: {nome}")
    r, v, val = cols["região"], cols["vendedor"], cols["valor"]
    df[val] = pd.to_numeric(df[val], errors="coerce").fillna(0)
    resumo = df.groupby([r, v])[val].sum().reset_index()
    # Escreve e formata a coluna de valor como moeda (R$)
    with pd.ExcelWriter(str(saida), engine="openpyxl") as writer:
        resumo.to_excel(writer, index=False, sheet_name="Resumo")
        ws = writer.sheets["Resumo"]
        # Encontrar o índice da coluna de valores pelo cabeçalho
        valor_col_idx = None
        for cell in ws[1]:
            if str(cell.value).strip() == val:
                valor_col_idx = cell.column
                break
        if valor_col_idx is not None:
            for row in range(2, ws.max_row + 1):
                c = ws.cell(row=row, column=valor_col_idx)
                c.number_format = '"R$" #,##0.00'
    print(f"relatório gerado: {saida}")
    return saida


def outlook_disponivel() -> bool:
    try:
        import win32com.client  # type: ignore
        win32com.client.Dispatch("outlook.application")
        return True
    except Exception:
        return False


def enviar_outlook(to: str, subject: str, body: str, anexos, preview: bool):
    import win32com.client  # type: ignore
    m = win32com.client.Dispatch('outlook.application').CreateItem(0)
    m.To, m.Subject, m.Body = to, subject, body
    for a in anexos:
        m.Attachments.Add(str(a))
    (m.Display if preview else m.Send)()
    print("Enviado com sucesso via Outlook")


def email_smtp(user: str, to: str, subject: str, body: str, anexos):
    msg = EmailMessage()
    msg["From"], msg["To"], msg["Subject"] = user, to, subject
    msg.set_content(body)
    for a in anexos:
        msg.add_attachment(Path(a).read_bytes(), maintype="application", subtype="octet-stream", filename=Path(a).name)
    return msg


def salvar_eml(msg: EmailMessage, caminho: Path):
    caminho.write_bytes(msg.as_bytes())
    try:
        os.startfile(str(caminho))
    except Exception:
        pass
    print(f"prévia .eml: {caminho}")


def main():
    base = Path(__file__).resolve().parent
    # Carrega variáveis do arquivo .env automaticamente, se existir
    try:
        from dotenv import load_dotenv  # type: ignore
        load_dotenv(dotenv_path=base / ".env")
    except Exception:
        pass
    p = argparse.ArgumentParser(description="Consolida vendas e envia relatório")
    p.add_argument("--input", default="vendas.xlsx")
    p.add_argument("--output", default="relatorio_final.xlsx")
    p.add_argument("--transport", choices=["auto", "outlook", "smtp"], default="auto")
    g = p.add_mutually_exclusive_group()
    g.add_argument("--send", action="store_true")
    g.add_argument("--preview", action="store_true")
    p.add_argument("--executar", action="store_true", help="Usa configs do .env e envia direto (auto)")
    p.add_argument("--smtp-server", default=os.getenv("SMTP_SERVER", ""))
    p.add_argument("--smtp-port", type=int, default=int(os.getenv("SMTP_PORT", "587")))
    p.add_argument("--smtp-user", default=os.getenv("SMTP_USER", ""))
    p.add_argument("--smtp-password-env", default=os.getenv("SMTP_PASSWORD_ENV", "SMTP_PASSWORD"))
    p.add_argument("--security", choices=["ssl", "starttls"], default=os.getenv("SMTP_SECURITY", "starttls"))
    p.add_argument("--to", default=os.getenv("EMAIL_TO", "diogoj472@gmail.com")) #destinatario
    p.add_argument("--subject", default=os.getenv("EMAIL_SUBJECT", "Relatório de Vendas"))
    p.add_argument("--body", default=os.getenv("EMAIL_BODY", "Olá,\n\nSegue em anexo o relatório.\nGerado automaticamente via Python RPA. \n\nAtenciosamente,\nDiogo José Varaschin de Oliveira"))
    p.add_argument("--attach", nargs="*", default=[])
    a = p.parse_args()
    if a.executar:
        a.transport = "auto"
        a.send = True
        a.preview = False

    entrada, saida = base / a.input, base / a.output
    rel = gerar_relatorio(entrada, saida)
    anexos = [rel] + [base / x for x in a.attach]
    for x in anexos:
        if not Path(x).exists() or not Path(x).is_file():
            raise ValueError(f"Anexo inválido: {x}")

    usar_outlook = (a.transport == "outlook" and outlook_disponivel()) or (a.transport == "auto" and outlook_disponivel())
    if usar_outlook:
        if not a.to:
            print("Informe --to (destinatário)")
            return
        enviar_outlook(a.to, a.subject, a.body, anexos, preview=(a.preview and not a.send))
        if a.send and a.preview:
            print("--preview ignorado pois --send foi usado")
        return

    user = a.smtp_user or os.getenv("SMTP_USER", "")
    server = a.smtp_server or os.getenv("SMTP_SERVER", "")
    port = a.smtp_port
    pwd = os.getenv(a.smtp_password_env or "SMTP_PASSWORD", "")
    to = a.to or os.getenv("EMAIL_TO", "")
    msg = email_smtp(user, to, a.subject, a.body, anexos)
    if a.preview and not a.send:
        salvar_eml(msg, base / "preview_email.eml")
        return
    if not (server and user and pwd and to):
        salvar_eml(msg, base / "preview_email.eml")
        print("Parâmetros SMTP ausentes; gerado .eml para revisão")
        return
    if a.security == "ssl":
        with smtplib.SMTP_SSL(server, port, context=ssl.create_default_context()) as s:
            s.login(user, pwd); s.send_message(msg)
    else:
        with smtplib.SMTP(server, port) as s:
            s.starttls(context=ssl.create_default_context()); s.login(user, pwd); s.send_message(msg)
    print("smtp: enviado")


if __name__ == "__main__":
    main()