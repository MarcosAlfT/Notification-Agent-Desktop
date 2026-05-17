from __future__ import annotations

import shutil
from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from config_manager import get_default_country_code
from excel_manager import append_rows, get_sheet_rows
from logger_manager import write_csv_log, write_text_report
from utils import (
    IMPORTS_DIR,
    next_id,
    normalize_email,
    normalize_phone,
    normalize_text,
    now_local,
    timestamp_for_file,
)


REQUIRED_COLUMNS = {"Cliente"}
OPTIONAL_COLUMNS = {
    "Correo electrónico",
    "Correo electronico",
    "Email",
    "Telefono",
    "Teléfono",
    "Origen",
    "Propietario",
    "Creado en",
    "Detalles de cierre",
}


@dataclass(frozen=True)
class ImportResult:
    importacion_id: str
    total_rows: int
    new_clients: int
    existing_clients: int
    duplicates_review: int
    errors: int
    copied_file: Path
    report_path: Path


def import_clients_from_excel(file_path: Path, config: dict[str, Any], imported_by: str = "") -> ImportResult:
    if not file_path.exists():
        raise FileNotFoundError(f"No existe el archivo: {file_path}")

    max_rows = int(config.get("validacion", {}).get("maxFilasExcel", 100))
    country_code = get_default_country_code(config)
    IMPORTS_DIR.mkdir(parents=True, exist_ok=True)
    copied_file = IMPORTS_DIR / f"{file_path.stem}_{timestamp_for_file()}{file_path.suffix}"
    shutil.copy2(file_path, copied_file)

    rows = _read_excel_rows(copied_file)
    _validate_columns(rows)
    if len(rows) > max_rows:
        raise ValueError(f"El archivo tiene {len(rows)} filas. El maximo configurado es {max_rows}.")

    existing_clients = get_sheet_rows("Clientes")
    imports = get_sheet_rows("Importaciones")
    duplicate_reviews = get_sheet_rows("DuplicadosRevision")

    importacion_id = next_id("IMP", [str(row.get("ImportacionId", "")) for row in imports])
    next_client_values = [str(row.get("ClienteId", "")) for row in existing_clients]
    next_review_values = [str(row.get("RevisionId", "")) for row in duplicate_reviews]

    existing_by_email = {
        normalize_email(row.get("Email")): row
        for row in existing_clients
        if normalize_email(row.get("Email"))
    }
    existing_by_phone = {
        str(row.get("Telefono", "")).strip(): row
        for row in existing_clients
        if str(row.get("Telefono", "")).strip()
    }

    clients_to_insert: list[dict[str, Any]] = []
    reviews_to_insert: list[dict[str, Any]] = []
    errors_log: list[dict[str, Any]] = []
    existing_count = 0

    for idx, row in enumerate(rows, start=2):
        raw_name = str(row.get("Cliente", "") or "").strip()
        if not raw_name:
            errors_log.append({"Fila": idx, "Error": "Cliente vacio"})
            continue
        if "/" in raw_name:
            errors_log.append({
                "Fila": idx,
                "Cliente": raw_name,
                "Error": "La columna Cliente debe contener solamente el nombre del cliente.",
            })
            continue

        email = normalize_email(_first_value(row, ["Correo electrónico", "Correo electronico", "Email"]))
        phone = normalize_phone(_first_value(row, ["Telefono", "Teléfono"]), country_code)
        if email and email in existing_by_email:
            existing_count += 1
            continue
        if phone and phone in existing_by_phone:
            existing_count += 1
            continue

        probable = _find_probable_duplicate(raw_name, phone, email, existing_clients)
        if probable:
            review_id = next_id("REV", next_review_values)
            next_review_values.append(review_id)
            reviews_to_insert.append({
                "RevisionId": review_id,
                "TipoRevision": "Cliente",
                "ValorImportado": f"{raw_name} / {phone or email}",
                "ValorExistente": f"{probable.get('Cliente', '')} / {probable.get('Telefono', '') or probable.get('Email', '')}",
                "ClienteIdExistente": probable.get("ClienteId", ""),
                "DecisionUsuario": "",
                "Comentario": "Posible duplicado detectado durante importacion.",
            })
            continue

        client_id = next_id("CLI", next_client_values)
        next_client_values.append(client_id)
        new_client = {
            "ClienteId": client_id,
            "Cliente": raw_name,
            "Email": email,
            "Telefono": phone,
            "Origen": row.get("Origen", ""),
            "Propietario": row.get("Propietario", ""),
            "FechaCreacionOriginal": row.get("Creado en", ""),
            "FechaImportacion": now_local(),
            "EstadoGeneral": "Activo",
            "ComentarioGeneral": row.get("Detalles de cierre", ""),
        }
        clients_to_insert.append(new_client)
        if email:
            existing_by_email[email] = new_client
        if phone:
            existing_by_phone[phone] = new_client
        existing_clients.append(new_client)

    append_rows("Clientes", clients_to_insert)
    append_rows("DuplicadosRevision", reviews_to_insert)
    append_rows("Importaciones", [{
        "ImportacionId": importacion_id,
        "ArchivoOrigen": copied_file.name,
        "FechaImportacion": now_local(),
        "TotalFilas": len(rows),
        "ClientesNuevos": len(clients_to_insert),
        "ClientesExistentes": existing_count,
        "DuplicadosRevision": len(reviews_to_insert),
        "ImportadoPor": imported_by,
        "Comentario": f"Errores: {len(errors_log)}",
    }])

    write_csv_log("errores", errors_log)
    write_csv_log("duplicados_revision", reviews_to_insert)
    report_path = write_text_report("resumen_importacion", [
        "REPORTE DE IMPORTACION",
        "",
        f"Archivo: {copied_file.name}",
        f"Total filas: {len(rows)}",
        f"Clientes nuevos: {len(clients_to_insert)}",
        f"Clientes existentes: {existing_count}",
        f"Posibles duplicados enviados a revision: {len(reviews_to_insert)}",
        f"Errores: {len(errors_log)}",
    ])
    return ImportResult(
        importacion_id=importacion_id,
        total_rows=len(rows),
        new_clients=len(clients_to_insert),
        existing_clients=existing_count,
        duplicates_review=len(reviews_to_insert),
        errors=len(errors_log),
        copied_file=copied_file,
        report_path=report_path,
    )


def _read_excel_rows(path: Path) -> list[dict[str, Any]]:
    workbook = load_workbook(path, data_only=True)
    worksheet = workbook.active
    headers = [str(cell.value or "").strip() for cell in worksheet[1]]
    rows: list[dict[str, Any]] = []
    for values in worksheet.iter_rows(min_row=2, values_only=True):
        if not any(value not in (None, "") for value in values):
            continue
        rows.append(dict(zip(headers, values)))
    return rows


def _validate_columns(rows: list[dict[str, Any]]) -> None:
    if not rows:
        raise ValueError("El archivo Excel no tiene filas para importar.")
    columns = set(rows[0].keys())
    missing = REQUIRED_COLUMNS - columns
    if missing:
        raise ValueError(f"Faltan columnas requeridas: {', '.join(sorted(missing))}")


def _first_value(row: dict[str, Any], names: list[str]) -> Any:
    for name in names:
        if row.get(name) not in (None, ""):
            return row.get(name)
    return ""


def _find_probable_duplicate(name: str, phone: str, email: str, existing_clients: list[dict[str, Any]]) -> dict[str, Any] | None:
    normalized_name = normalize_text(name)
    for existing in existing_clients:
        existing_name = normalize_text(existing.get("Cliente"))
        if normalized_name and existing_name:
            score = SequenceMatcher(None, normalized_name, existing_name).ratio()
            same_contact_hint = bool(phone and str(existing.get("Telefono", "")).strip()[-7:] == phone[-7:])
            if score >= 0.88 or (score >= 0.72 and same_contact_hint):
                return existing
        if email and normalize_email(existing.get("Email")) == email:
            return existing
    return None
