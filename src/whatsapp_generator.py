from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from docx import Document

from excel_manager import append_row, get_sheet_rows
from utils import WHATSAPP_DIR, next_id, now_local, timestamp_compact


@dataclass(frozen=True)
class WhatsAppGenerationResult:
    generation_id: str
    document_path: Path
    total_clients: int


def generate_whatsapp_document(project_id: str, project_name: str, tipo_mensaje: str, generado_por: str = "") -> WhatsAppGenerationResult:
    clientes = [row for row in get_sheet_rows("Clientes") if str(row.get("Telefono", "")).strip()]
    existing_generations = get_sheet_rows("WhatsAppGeneraciones")
    generation_id = next_id("WAG", [str(row.get("WhatsAppGeneracionId", "")) for row in existing_generations])
    WHATSAPP_DIR.mkdir(parents=True, exist_ok=True)
    document_path = WHATSAPP_DIR / f"mensajes_whatsapp_{timestamp_compact()}.docx"

    document = Document()
    document.add_heading(f"Mensajes WhatsApp - {project_name}", level=1)
    for cliente in clientes:
        nombre = str(cliente.get("Cliente", "")).strip()
        telefono = str(cliente.get("Telefono", "")).strip()
        mensaje = f"Hola {nombre}, te comparto informacion sobre {project_name}."
        document.add_paragraph(f"{nombre} | {telefono}")
        document.add_paragraph(mensaje)
        document.add_paragraph("")
        append_row("WhatsAppDetalle", {
            "WhatsAppGeneracionId": generation_id,
            "ClienteId": cliente.get("ClienteId", ""),
            "NombreCliente": nombre,
            "Telefono": telefono,
            "ProyectoId": project_id,
            "Proyecto": project_name,
            "MensajeGenerado": mensaje,
            "WhatsAppEnviadoManual": "No",
        })

    document.save(document_path)
    append_row("WhatsAppGeneraciones", {
        "WhatsAppGeneracionId": generation_id,
        "ProyectoId": project_id,
        "Proyecto": project_name,
        "TipoMensaje": tipo_mensaje,
        "FechaGeneracion": now_local(),
        "DocumentoGenerado": str(document_path),
        "TotalClientesIncluidos": len(clientes),
        "GeneradoPor": generado_por,
    })
    return WhatsAppGenerationResult(generation_id=generation_id, document_path=document_path, total_clients=len(clientes))
