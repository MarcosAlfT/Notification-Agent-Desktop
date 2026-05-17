from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.worksheet import Worksheet

from config_manager import get_response_options
from utils import TRACKING_FILE, backup_file, ensure_directories, now_local
from utils import next_id, normalize_text


SHEETS: dict[str, list[str]] = {
    "Clientes": [
        "ClienteId",
        "Cliente",
        "Email",
        "Telefono",
        "Origen",
        "Propietario",
        "FechaCreacionOriginal",
        "FechaImportacion",
        "EstadoGeneral",
        "ComentarioGeneral",
    ],
    "Proyectos": [
        "ProyectoId",
        "NombreProyecto",
        "NombreNormalizado",
        "Ubicacion",
        "Estado",
        "FechaCreacion",
        "Comentario",
    ],
    "CampañasEnvio": [
        "EnvioId",
        "ClienteId",
        "ProyectoId",
        "Email",
        "Proyecto",
        "TipoMensaje",
        "Canal",
        "FechaEnvio",
        "Enviado",
        "EstadoEnvio",
        "DetalleEstado",
    ],
    "Respuestas": [
        "RespuestaId",
        "EnvioId",
        "ClienteId",
        "ProyectoId",
        "Email",
        "Proyecto",
        "TipoRespuesta",
        "FechaRespuesta",
        "AccionSugerida",
        "Prioridad",
        "Gestionada",
        "FechaGestionada",
        "ComentarioGestion",
    ],
    "SeguimientoManual": [
        "SeguimientoId",
        "ClienteId",
        "ProyectoId",
        "Accion",
        "Canal",
        "Prioridad",
        "Estado",
        "FechaCreacion",
        "FechaGestion",
        "Comentario",
    ],
    "WhatsAppGeneraciones": [
        "WhatsAppGeneracionId",
        "ProyectoId",
        "Proyecto",
        "TipoMensaje",
        "FechaGeneracion",
        "DocumentoGenerado",
        "TotalClientesIncluidos",
        "GeneradoPor",
        "Comentario",
    ],
    "WhatsAppDetalle": [
        "WhatsAppGeneracionId",
        "ClienteId",
        "NombreCliente",
        "Telefono",
        "ProyectoId",
        "Proyecto",
        "MensajeGenerado",
        "WhatsAppEnviadoManual",
        "FechaEnvioManual",
        "ComentarioWhatsApp",
    ],
    "Catalogos": [
        "CodigoRespuesta",
        "DescripcionVisible",
        "AccionSugerida",
        "Prioridad",
    ],
    "Importaciones": [
        "ImportacionId",
        "ArchivoOrigen",
        "FechaImportacion",
        "TotalFilas",
        "ClientesNuevos",
        "ClientesExistentes",
        "DuplicadosRevision",
        "ImportadoPor",
        "Comentario",
    ],
    "DuplicadosRevision": [
        "RevisionId",
        "TipoRevision",
        "ValorImportado",
        "ValorExistente",
        "ClienteIdExistente",
        "ProyectoIdExistente",
        "DecisionUsuario",
        "FechaDecision",
        "Comentario",
    ],
}


@dataclass(frozen=True)
class WorkbookStatus:
    path: Path
    created: bool
    repaired_sheets: list[str]
    backup_path: Path | None = None


def ensure_tracking_workbook(config: dict[str, Any], path: Path = TRACKING_FILE) -> WorkbookStatus:
    ensure_directories()
    created = False
    repaired_sheets: list[str] = []
    backup_path: Path | None = None

    if path.exists():
        workbook = load_workbook(path)
    else:
        workbook = Workbook()
        created = True
        default_sheet = workbook.active
        workbook.remove(default_sheet)

    for sheet_name, columns in SHEETS.items():
        if sheet_name not in workbook.sheetnames:
            worksheet = workbook.create_sheet(sheet_name)
            _write_header(worksheet, columns)
            repaired_sheets.append(sheet_name)
            continue

        worksheet = workbook[sheet_name]
        if _headers(worksheet) != columns:
            if not backup_path:
                backup_path = backup_file(path)
            _reset_header_preserving_rows(worksheet, columns)
            repaired_sheets.append(sheet_name)
        else:
            _style_header(worksheet)

    _sync_catalogs(workbook["Catalogos"], config)
    workbook.save(path)
    return WorkbookStatus(path=path, created=created, repaired_sheets=repaired_sheets, backup_path=backup_path)


def get_sheet_rows(sheet_name: str, path: Path = TRACKING_FILE) -> list[dict[str, Any]]:
    if not path.exists():
        return []
    workbook = load_workbook(path, data_only=True)
    if sheet_name not in workbook.sheetnames:
        return []
    worksheet = workbook[sheet_name]
    columns = _headers(worksheet)
    rows: list[dict[str, Any]] = []
    for row in worksheet.iter_rows(min_row=2, values_only=True):
        if not any(value not in (None, "") for value in row):
            continue
        rows.append(dict(zip(columns, row)))
    return rows


def append_row(sheet_name: str, row: dict[str, Any], path: Path = TRACKING_FILE) -> None:
    workbook = load_workbook(path)
    worksheet = workbook[sheet_name]
    columns = _headers(worksheet)
    worksheet.append([row.get(column, "") for column in columns])
    workbook.save(path)


def append_rows(sheet_name: str, rows: list[dict[str, Any]], path: Path = TRACKING_FILE) -> None:
    if not rows:
        return
    workbook = load_workbook(path)
    worksheet = workbook[sheet_name]
    columns = _headers(worksheet)
    for row in rows:
        worksheet.append([row.get(column, "") for column in columns])
    workbook.save(path)


def ensure_project_from_config(config: dict[str, Any], path: Path = TRACKING_FILE) -> dict[str, Any]:
    project = config.get("proyecto", {})
    project_name = str(project.get("nombre", "")).strip() or "Proyecto sin nombre"
    normalized = normalize_text(project_name)
    rows = get_sheet_rows("Proyectos", path)
    for row in rows:
        if normalize_text(row.get("NombreProyecto")) == normalized or str(row.get("NombreNormalizado", "")) == normalized:
            return row

    project_id = next_id("PROY", [str(row.get("ProyectoId", "")) for row in rows])
    new_project = {
        "ProyectoId": project_id,
        "NombreProyecto": project_name,
        "NombreNormalizado": normalized,
        "Ubicacion": project.get("ubicacion", ""),
        "Estado": "Activo",
        "FechaCreacion": now_local(),
        "Comentario": project.get("descripcion", ""),
    }
    append_row("Proyectos", new_project, path)
    return new_project


def mark_response_managed(respuesta_id: str, comentario: str = "", path: Path = TRACKING_FILE) -> bool:
    workbook = load_workbook(path)
    worksheet = workbook["Respuestas"]
    columns = _headers(worksheet)
    id_idx = columns.index("RespuestaId") + 1
    managed_idx = columns.index("Gestionada") + 1
    date_idx = columns.index("FechaGestionada") + 1
    comment_idx = columns.index("ComentarioGestion") + 1

    for row_idx in range(2, worksheet.max_row + 1):
        if worksheet.cell(row_idx, id_idx).value == respuesta_id:
            worksheet.cell(row_idx, managed_idx).value = "Sí"
            worksheet.cell(row_idx, date_idx).value = now_local()
            worksheet.cell(row_idx, comment_idx).value = comentario
            workbook.save(path)
            return True
    return False


def _headers(worksheet: Worksheet) -> list[str]:
    return [str(cell.value or "") for cell in worksheet[1]]


def _write_header(worksheet: Worksheet, columns: list[str]) -> None:
    worksheet.append(columns)
    _style_header(worksheet)


def _style_header(worksheet: Worksheet) -> None:
    fill = PatternFill("solid", fgColor="D9EAF7")
    for cell in worksheet[1]:
        cell.font = Font(bold=True)
        cell.fill = fill
    worksheet.freeze_panes = "A2"
    for column_cells in worksheet.columns:
        header = str(column_cells[0].value or "")
        worksheet.column_dimensions[column_cells[0].column_letter].width = max(14, min(34, len(header) + 4))


def _reset_header_preserving_rows(worksheet: Worksheet, columns: list[str]) -> None:
    old_headers = _headers(worksheet)
    old_rows = []
    for row in worksheet.iter_rows(min_row=2, values_only=True):
        old_rows.append(dict(zip(old_headers, row)))

    worksheet.delete_rows(1, worksheet.max_row)
    _write_header(worksheet, columns)
    for row in old_rows:
        worksheet.append([row.get(column, "") for column in columns])


def _sync_catalogs(worksheet: Worksheet, config: dict[str, Any]) -> None:
    options = get_response_options(config)
    worksheet.delete_rows(1, worksheet.max_row)
    _write_header(worksheet, SHEETS["Catalogos"])
    for option in options:
        worksheet.append([
            option["codigo"],
            option["texto"],
            option["accionSugerida"],
            option["prioridad"],
        ])
