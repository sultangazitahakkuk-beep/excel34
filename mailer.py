"""E-posta gönderimi (SMTP). Ayarlar Render ortam değişkenlerinden okunur."""
import os, smtplib, ssl
from email.message import EmailMessage


def configured():
    return bool(os.environ.get("SMTP_USER") and os.environ.get("SMTP_PASSWORD"))


def send(to, subject, body, attachments=()):
    """to: adres listesi; attachments: [(dosya_adı, bytes, 'tip/alt_tip')]"""
    host = os.environ.get("SMTP_HOST", "smtp.gmail.com")
    port = int(os.environ.get("SMTP_PORT", "587"))
    user = os.environ["SMTP_USER"]
    pw = os.environ["SMTP_PASSWORD"].replace(" ", "")  # Google uygulama şifresi boşluklu gösterilir
    msg = EmailMessage()
    msg["From"] = os.environ.get("MAIL_FROM") or user
    msg["To"] = ", ".join(to)
    msg["Subject"] = subject
    msg.set_content(body)
    for fn, data, mt in attachments:
        main, sub = mt.split("/", 1)
        msg.add_attachment(data, maintype=main, subtype=sub, filename=fn)
    ctx = ssl.create_default_context()
    if port == 465:
        with smtplib.SMTP_SSL(host, port, context=ctx, timeout=40) as s:
            s.login(user, pw)
            s.send_message(msg)
    else:
        with smtplib.SMTP(host, port, timeout=40) as s:
            s.starttls(context=ctx)
            s.login(user, pw)
            s.send_message(msg)
