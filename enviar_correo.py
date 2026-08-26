# -*- coding: utf-8 -*-
"""
Envia el dashboard (HTML + Excel) por correo automaticamente, usando
UNICAMENTE smtplib y email (libreria estandar de Python -- no requiere
instalar nada adicional).

Funciona con cualquier proveedor que permita SMTP: Outlook/Office365, Gmail,
o el servidor de correo interno de la empresa. Necesitas los datos del
servidor SMTP una sola vez (ver config_correo_ejemplo.json).

IMPORTANTE sobre contraseñas:
- Con Gmail: NO uses tu contraseña normal. Gmail exige generar una
  "contrasena de aplicacion" (App Password) en la configuracion de
  seguridad de tu cuenta de Google (con verificacion en 2 pasos activada).
- Con Outlook/Office365 corporativo: pregunta a IT si usan autenticacion
  moderna (OAuth); si es asi, SMTP con usuario/contrasena puede estar
  bloqueado y hay que pedirles una "contrasena de aplicacion" o un buzon
  compartido habilitado para SMTP AUTH.
- Nunca escribas la contrasena directamente en un archivo que subas a
  GitHub u otro lugar compartido -- guardala solo en tu copia local de
  config_correo.json.
"""
import json
import os
import smtplib
import ssl
from email.message import EmailMessage


def load_config_correo(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def enviar_reporte_por_correo(config, asunto, cuerpo_texto, archivos_adjuntos):
    """
    config: dict con las llaves:
        smtp_host, smtp_port, usuario, contrasena,
        remitente, destinatarios (lista), usar_tls (bool, default True)
    asunto: str
    cuerpo_texto: str (texto plano del cuerpo del correo)
    archivos_adjuntos: lista de rutas de archivo a adjuntar (ej. el .html y el .xlsx)
    """
    msg = EmailMessage()
    msg["Subject"] = asunto
    msg["From"] = config["remitente"]
    msg["To"] = ", ".join(config["destinatarios"])
    msg.set_content(cuerpo_texto)

    for ruta in archivos_adjuntos:
        if not os.path.isfile(ruta):
            continue
        nombre = os.path.basename(ruta)
        ext = os.path.splitext(nombre)[1].lower()
        if ext in (".htm", ".html"):
            maintype, subtype = "text", "html"
        elif ext == ".xlsx":
            maintype, subtype = "application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        else:
            maintype, subtype = "application", "octet-stream"
        with open(ruta, "rb") as f:
            msg.add_attachment(f.read(), maintype=maintype, subtype=subtype, filename=nombre)

    host = config["smtp_host"]
    port = int(config.get("smtp_port", 587))
    usar_tls = config.get("usar_tls", True)

    if usar_tls:
        context = ssl.create_default_context()
        with smtplib.SMTP(host, port, timeout=30) as server:
            server.starttls(context=context)
            server.login(config["usuario"], config["contrasena"])
            server.send_message(msg)
    else:
        # Puerto 465 (SSL directo), usado por algunos servidores/Gmail
        context = ssl.create_default_context()
        with smtplib.SMTP_SSL(host, port, context=context, timeout=30) as server:
            server.login(config["usuario"], config["contrasena"])
            server.send_message(msg)
