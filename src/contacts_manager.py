from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any

from config_manager import get_default_country_code
from excel_manager import get_sheet_rows
from logger_manager import write_csv_log, write_text_report
from utils import BASE_DIR, normalize_phone


CONTACTS_SCOPES = ["https://www.googleapis.com/auth/contacts"]


@dataclass(frozen=True)
class ContactsResult:
    created: int
    updated: int
    skipped: int
    errors: int
    log_path: Path | None
    report_path: Path


def create_google_contacts(config: dict[str, Any]) -> ContactsResult:
    if not config.get("googleContacts", {}).get("habilitado", True):
        raise ValueError("Google Contacts esta deshabilitado en config.json.")

    service = _get_people_service()
    group_name = config.get("googleContacts", {}).get("grupoNombre", "MutualistaP")
    country_code = get_default_country_code(config)
    contact_group = _ensure_contact_group(service, group_name)
    clientes = get_sheet_rows("Clientes")
    created = 0
    updated = 0
    skipped_rows: list[dict[str, Any]] = []
    error_rows: list[dict[str, Any]] = []
    log_rows: list[dict[str, Any]] = []

    for cliente in clientes:
        name = str(cliente.get("Cliente", "")).strip()
        phone = normalize_phone(cliente.get("Telefono", ""), country_code)
        if not name or not phone:
            skipped_rows.append({"Cliente": name, "Telefono": phone, "Motivo": "Sin nombre o telefono"})
            continue
        try:
            existing = _find_existing_contact(service, phone)
            if existing:
                _add_contact_to_group(service, contact_group, existing)
                updated += 1
                log_rows.append({"Cliente": name, "Telefono": phone, "Estado": "Actualizado", "Grupo": group_name})
                continue
            person = {
                "names": [{"givenName": name}],
                "phoneNumbers": [{"value": phone}],
            }
            created_person = service.people().createContact(body=person).execute()
            resource_name = created_person.get("resourceName")
            if resource_name:
                _add_contact_to_group(service, contact_group, resource_name)
            created += 1
            log_rows.append({"Cliente": name, "Telefono": phone, "Estado": "Creado", "Grupo": group_name})
        except Exception as exc:
            error_rows.append({"Cliente": name, "Telefono": phone, "Error": str(exc)})

    all_logs = log_rows + skipped_rows + error_rows
    log_path = write_csv_log("contactos_google", all_logs)
    report_path = write_text_report("resumen_contactos_google", [
        "REPORTE DE CONTACTOS GOOGLE",
        "",
        f"Grupo: {group_name}",
        f"Contactos creados: {created}",
        f"Contactos existentes actualizados: {updated}",
        f"Omitidos: {len(skipped_rows)}",
        f"Errores: {len(error_rows)}",
    ])
    return ContactsResult(created=created, updated=updated, skipped=len(skipped_rows), errors=len(error_rows), log_path=log_path, report_path=report_path)


def _ensure_contact_group(service: Any, group_name: str) -> str:
    groups = service.contactGroups().list(pageSize=200).execute().get("contactGroups", [])
    for group in groups:
        if group.get("name") == group_name:
            return group["resourceName"]
    created = service.contactGroups().create(body={"contactGroup": {"name": group_name}}).execute()
    return created["resourceName"]


def _find_existing_contact(service: Any, phone: str) -> str | None:
    try:
        result = service.people().searchContacts(
            query=phone,
            readMask="names,phoneNumbers,memberships",
            pageSize=10,
        ).execute()
    except Exception:
        return None
    for item in result.get("results", []):
        person = item.get("person", {})
        for phone_number in person.get("phoneNumbers", []):
            if str(phone_number.get("canonicalForm") or phone_number.get("value") or "").replace(" ", "") == phone.replace(" ", ""):
                return person.get("resourceName")
    return None


def _add_contact_to_group(service: Any, group_resource_name: str, person_resource_name: str) -> None:
    service.contactGroups().members().modify(
        resourceName=group_resource_name,
        body={"resourceNamesToAdd": [person_resource_name]},
    ).execute()


def _get_people_service() -> Any:
    credentials_path = BASE_DIR / "credentials.json"
    token_path = BASE_DIR / "google_token_contacts.json"
    if not credentials_path.exists():
        raise FileNotFoundError("Falta credentials.json para usar Google Contacts.")
    try:
        from google.auth.transport.requests import Request
        from google.oauth2.credentials import Credentials
        from google_auth_oauthlib.flow import InstalledAppFlow
        from googleapiclient.discovery import build
    except ImportError as exc:
        raise RuntimeError("Faltan librerias de Google. Instale requirements.txt con Python 3.11 o 3.12.") from exc

    creds = None
    if token_path.exists():
        creds = Credentials.from_authorized_user_file(str(token_path), CONTACTS_SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file(str(credentials_path), CONTACTS_SCOPES)
            creds = flow.run_local_server(port=0)
        token_path.write_text(creds.to_json(), encoding="utf-8")
    return build("people", "v1", credentials=creds)
