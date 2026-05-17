from __future__ import annotations

import csv
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from urllib.request import urlopen

from excel_manager import append_rows, get_sheet_rows
from logger_manager import write_text_report
from utils import RESPONSES_DIR, next_id, now_local, timestamp_for_file


@dataclass(frozen=True)
class ResponseSyncResult:
    new_responses: int
    ignored: int
    urgent: int
    high: int
    medium: int
    low: int
    report_path: Path


def sync_responses(config: dict[str, Any], csv_path: Path | None = None) -> ResponseSyncResult:
    source_path = csv_path or _download_responses_csv(config)
    rows = _read_csv(source_path)
    envios = get_sheet_rows("CampañasEnvio")
    catalogos = get_sheet_rows("Catalogos")
    existing_responses = get_sheet_rows("Respuestas")

    envios_by_id = {str(row.get("EnvioId", "")): row for row in envios}
    catalog_by_code = {str(row.get("CodigoRespuesta", "")): row for row in catalogos}
    existing_keys = {
        (
            str(row.get("EnvioId", "")),
            str(row.get("TipoRespuesta", "")),
            str(row.get("FechaRespuesta", "")),
        )
        for row in existing_responses
    }
    next_response_values = [str(row.get("RespuestaId", "")) for row in existing_responses]
    responses_to_insert: list[dict[str, Any]] = []
    ignored = 0

    for row in rows:
        envio_id = str(_value(row, ["EnvioId", "envioId", "envio_id"])).strip()
        tipo = str(_value(row, ["TipoRespuesta", "tipoRespuesta", "tipo_respuesta"])).strip()
        timestamp = _value(row, ["Timestamp", "timestamp", "FechaRespuesta", "fecha"])
        key = (envio_id, tipo, str(timestamp))
        if not envio_id or not tipo or key in existing_keys:
            ignored += 1
            continue
        envio = envios_by_id.get(envio_id)
        catalog = catalog_by_code.get(tipo)
        if not envio or not catalog:
            ignored += 1
            continue
        response_id = next_id("RESP", next_response_values)
        next_response_values.append(response_id)
        responses_to_insert.append({
            "RespuestaId": response_id,
            "EnvioId": envio_id,
            "ClienteId": envio.get("ClienteId", _value(row, ["ClienteId", "clienteId"])),
            "ProyectoId": envio.get("ProyectoId", _value(row, ["ProyectoId", "proyectoId"])),
            "Email": envio.get("Email", _value(row, ["Email", "email"])),
            "Proyecto": envio.get("Proyecto", ""),
            "TipoRespuesta": tipo,
            "FechaRespuesta": timestamp or now_local(),
            "AccionSugerida": catalog.get("AccionSugerida", ""),
            "Prioridad": catalog.get("Prioridad", ""),
            "Gestionada": "No",
        })
        existing_keys.add(key)

    append_rows("Respuestas", responses_to_insert)
    priorities = [str(row.get("Prioridad", "")).lower() for row in responses_to_insert]
    report_path = write_text_report("resumen_respuestas", [
        "REPORTE DE SINCRONIZACION DE RESPUESTAS",
        "",
        f"Respuestas nuevas: {len(responses_to_insert)}",
        f"Ignoradas: {ignored}",
        f"Urgentes: {priorities.count('urgente')}",
        f"Alta: {priorities.count('alta')}",
        f"Media: {priorities.count('media')}",
        f"Baja: {priorities.count('baja')}",
    ])
    return ResponseSyncResult(
        new_responses=len(responses_to_insert),
        ignored=ignored,
        urgent=priorities.count("urgente"),
        high=priorities.count("alta"),
        medium=priorities.count("media"),
        low=priorities.count("baja"),
        report_path=report_path,
    )


def _download_responses_csv(config: dict[str, Any]) -> Path:
    url = config.get("googleAppsScript", {}).get("urlRespuestas", "")
    if not url:
        raise ValueError("Falta configurar googleAppsScript.urlRespuestas.")
    RESPONSES_DIR.mkdir(parents=True, exist_ok=True)
    path = RESPONSES_DIR / f"respuestas_{timestamp_for_file()}.csv"
    with urlopen(url, timeout=30) as response:
        path.write_bytes(response.read())
    return path


def _read_csv(path: Path) -> list[dict[str, str]]:
    with path.open("r", newline="", encoding="utf-8-sig") as handle:
        return list(csv.DictReader(handle))


def _value(row: dict[str, Any], names: list[str]) -> Any:
    for name in names:
        if row.get(name) not in (None, ""):
            return row.get(name)
    return ""
