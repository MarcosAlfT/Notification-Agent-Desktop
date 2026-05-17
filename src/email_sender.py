from __future__ import annotations

import base64
from dataclasses import dataclass
from email.message import EmailMessage
from pathlib import Path
from typing import Any

from excel_manager import append_rows, get_sheet_rows
from logger_manager import write_csv_log, write_text_report
from utils import BASE_DIR, HTML_DIR, is_valid_email, next_id, now_local, timestamp_for_file


GMAIL_SCOPES = ["https://www.googleapis.com/auth/gmail.send"]


@dataclass(frozen=True)
class EmailPrecheck:
    valid_recipients: int
    invalid_recipients: int
    duplicate_sends: int


@dataclass(frozen=True)
class EmailSendResult:
    sent: int
    skipped: int
    errors: int
    log_path: Path | None
    report_path: Path


def precheck_email_send(project_id: str, tipo_mensaje: str, canal: str = "Email") -> EmailPrecheck:
    clientes = get_sheet_rows("Clientes")
    sent_keys = _sent_keys()
    valid = 0
    invalid = 0
    duplicates = 0

    for cliente in clientes:
        email = str(cliente.get("Email", "")).strip().lower()
        if not is_valid_email(email):
            invalid += 1
            continue
        key = (email, project_id, tipo_mensaje, canal)
        if key in sent_keys:
            duplicates += 1
            continue
        valid += 1

    return EmailPrecheck(valid_recipients=valid, invalid_recipients=invalid, duplicate_sends=duplicates)


def send_pending_emails(config: dict[str, Any], project_id: str, project_name: str, tipo_mensaje: str) -> EmailSendResult:
    service = _get_gmail_service()
    remitente = config.get("email", {}).get("remitente", "")
    if not remitente:
        raise ValueError("Falta configurar email.remitente en config.json.")

    clientes = get_sheet_rows("Clientes")
    envios = get_sheet_rows("CampañasEnvio")
    next_env_values = [str(row.get("EnvioId", "")) for row in envios]
    sent_keys = _sent_keys(envios)
    sent_rows: list[dict[str, Any]] = []
    skipped_rows: list[dict[str, Any]] = []
    error_rows: list[dict[str, Any]] = []
    html_preview: str | None = None

    for cliente in clientes:
        email = str(cliente.get("Email", "")).strip().lower()
        if not is_valid_email(email):
            skipped_rows.append({"Cliente": cliente.get("Cliente", ""), "Email": email, "Motivo": "Email invalido"})
            continue

        duplicate_key = (email, project_id, tipo_mensaje, "Email")
        if duplicate_key in sent_keys:
            skipped_rows.append({"Cliente": cliente.get("Cliente", ""), "Email": email, "Motivo": "Envio duplicado"})
            continue

        envio_id = next_id("ENV", next_env_values)
        next_env_values.append(envio_id)
        html = _build_email_html(config, cliente, envio_id, project_id, project_name, tipo_mensaje)
        html_preview = html_preview or html
        subject = _build_subject(config, project_name)
        try:
            message = _build_gmail_message(remitente, email, subject, html)
            service.users().messages().send(userId="me", body=message).execute()
            sent_rows.append({
                "EnvioId": envio_id,
                "ClienteId": cliente.get("ClienteId", ""),
                "ProyectoId": project_id,
                "Email": email,
                "Proyecto": project_name,
                "TipoMensaje": tipo_mensaje,
                "Canal": "Email",
                "FechaEnvio": now_local(),
                "Enviado": "Sí",
                "EstadoEnvio": "Enviado",
                "DetalleEstado": "",
            })
            sent_keys.add(duplicate_key)
        except Exception as exc:
            error_rows.append({"Cliente": cliente.get("Cliente", ""), "Email": email, "Error": str(exc)})
            sent_rows.append({
                "EnvioId": envio_id,
                "ClienteId": cliente.get("ClienteId", ""),
                "ProyectoId": project_id,
                "Email": email,
                "Proyecto": project_name,
                "TipoMensaje": tipo_mensaje,
                "Canal": "Email",
                "FechaEnvio": now_local(),
                "Enviado": "No",
                "EstadoEnvio": "Error",
                "DetalleEstado": str(exc),
            })

    append_rows("CampañasEnvio", sent_rows)
    if html_preview:
        HTML_DIR.mkdir(parents=True, exist_ok=True)
        (HTML_DIR / f"email_preview_{timestamp_for_file()}.html").write_text(html_preview, encoding="utf-8")
    write_csv_log("omitidos", skipped_rows)
    write_csv_log("errores", error_rows)
    log_path = write_csv_log("ejecucion", sent_rows)
    report_path = write_text_report("resumen_envio", [
        "REPORTE DE ENVIO DE CORREOS",
        "",
        f"Proyecto: {project_name}",
        f"Tipo mensaje: {tipo_mensaje}",
        f"Enviados: {sum(1 for row in sent_rows if row.get('EstadoEnvio') == 'Enviado')}",
        f"Omitidos: {len(skipped_rows)}",
        f"Errores: {len(error_rows)}",
    ])
    return EmailSendResult(
        sent=sum(1 for row in sent_rows if row.get("EstadoEnvio") == "Enviado"),
        skipped=len(skipped_rows),
        errors=len(error_rows),
        log_path=log_path,
        report_path=report_path,
    )


def _sent_keys(envios: list[dict[str, Any]] | None = None) -> set[tuple[str, str, str, str]]:
    envios = envios if envios is not None else get_sheet_rows("CampañasEnvio")
    return {
        (
            str(row.get("Email", "")).strip().lower(),
            str(row.get("ProyectoId", "")).strip(),
            str(row.get("TipoMensaje", "")).strip(),
            str(row.get("Canal", "")).strip(),
        )
        for row in envios
        if str(row.get("Enviado", "")).strip().lower() in {"si", "sí"}
    }


def _build_subject(config: dict[str, Any], project_name: str) -> str:
    subject = config.get("email", {}).get("asunto", "{{ProyectoNombre}} - Informacion")
    return str(subject).replace("{{ProyectoNombre}}", project_name)


def _build_email_html(
    config: dict[str, Any],
    cliente: dict[str, Any],
    envio_id: str,
    project_id: str,
    project_name: str,
    tipo_mensaje: str,
) -> str:
    apps_url = config.get("googleAppsScript", {}).get("urlRespuestas", "")
    options = config.get("opcionesRespuesta", [])
    buttons = []
    for option in options:
        code = option.get("codigo", "")
        text = option.get("texto", code)
        url = (
            f"{apps_url}&envioId={envio_id}&clienteId={cliente.get('ClienteId', '')}"
            f"&proyectoId={project_id}&email={cliente.get('Email', '')}&tipoRespuesta={code}"
        )
        buttons.append(f'<p><a href="{url}">{text}</a></p>')
    descripcion = config.get("proyecto", {}).get("descripcion", "")
    propietario = config.get("propietario", {})
    return f"""<!doctype html>
<html>
<body>
  <p>Hola {cliente.get('Cliente', '')},</p>
  <p>Te compartimos informacion sobre <strong>{project_name}</strong>.</p>
  <p>{descripcion}</p>
  {''.join(buttons)}
  <p>{propietario.get('nombre', '')}<br>{propietario.get('cargo', '')}<br>{propietario.get('telefono', '')}</p>
  <p style="font-size:12px;color:#666">Envio: {envio_id} | Tipo: {tipo_mensaje}</p>
</body>
</html>"""


def _build_gmail_message(sender: str, to: str, subject: str, html: str) -> dict[str, str]:
    message = EmailMessage()
    message["To"] = to
    message["From"] = sender
    message["Subject"] = subject
    message.set_content("Este correo requiere un cliente compatible con HTML.")
    message.add_alternative(html, subtype="html")
    raw = base64.urlsafe_b64encode(message.as_bytes()).decode("utf-8")
    return {"raw": raw}


def _get_gmail_service() -> Any:
    credentials_path = BASE_DIR / "credentials.json"
    token_path = BASE_DIR / "google_token.json"
    if not credentials_path.exists():
        raise FileNotFoundError("Falta credentials.json para usar Gmail API.")
    try:
        from google.auth.transport.requests import Request
        from google.oauth2.credentials import Credentials
        from google_auth_oauthlib.flow import InstalledAppFlow
        from googleapiclient.discovery import build
    except ImportError as exc:
        raise RuntimeError("Faltan librerias de Google. Instale requirements.txt con Python 3.11 o 3.12.") from exc

    creds = None
    if token_path.exists():
        creds = Credentials.from_authorized_user_file(str(token_path), GMAIL_SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file(str(credentials_path), GMAIL_SCOPES)
            creds = flow.run_local_server(port=0)
        token_path.write_text(creds.to_json(), encoding="utf-8")
    return build("gmail", "v1", credentials=creds)
