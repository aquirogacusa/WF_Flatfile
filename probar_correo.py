# -*- coding: utf-8 -*-
"""
Prueba el envio de correo con la configuracion SMTP del .env
(mismas variables y misma logica que usa wf_customer_agent.py).

Uso:
  python probar_correo.py [destinatario]

Si no se indica destinatario, usa los de ALERT_TO del .env.
"""
import os
import smtplib
import sys
from datetime import datetime
from email.mime.text import MIMEText

from dotenv import load_dotenv


def main():
    load_dotenv()
    host = os.getenv("SMTP_HOST", "")
    port = int(os.getenv("SMTP_PORT", "587"))
    user = os.getenv("SMTP_USER", "")
    password = os.getenv("SMTP_PASSWORD", "")
    use_ssl = os.getenv("SMTP_USE_SSL", "false").strip().lower() in ("1", "true", "yes")
    use_tls = os.getenv("SMTP_USE_TLS", "true").strip().lower() in ("1", "true", "yes")
    mail_from = os.getenv("ALERT_FROM") or user
    recipients = sys.argv[1] if len(sys.argv) > 1 else os.getenv("ALERT_TO", "")
    recipients = [r.strip() for r in recipients.replace(";", ",").split(",") if r.strip()]

    print(f"SMTP_HOST   : {host}")
    print(f"SMTP_PORT   : {port} (TLS={use_tls}, SSL={use_ssl})")
    print(f"SMTP_USER   : {user}")
    print(f"ALERT_FROM  : {mail_from}")
    print(f"Destinatarios: {recipients}")

    if not host or not mail_from or not recipients:
        print("ERROR: faltan SMTP_HOST / ALERT_FROM / destinatarios en .env")
        return 1

    msg = MIMEText(
        f"Correo de prueba enviado el {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} "
        f"con la configuracion SMTP del .env.\n",
        "plain", "utf-8",
    )
    msg["From"] = mail_from
    msg["To"] = ", ".join(recipients)
    msg["Subject"] = "[PRUEBA] Configuracion SMTP - WF_Flatfile"

    try:
        if use_ssl:
            server = smtplib.SMTP_SSL(host, port, timeout=30)
        else:
            server = smtplib.SMTP(host, port, timeout=30)
        with server:
            if use_tls and not use_ssl:
                server.starttls()
            if user and password:
                server.login(user, password)
            server.sendmail(mail_from, recipients, msg.as_string())
        print("OK: correo de prueba enviado.")
        return 0
    except Exception as e:
        print(f"FALLO al enviar: {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
