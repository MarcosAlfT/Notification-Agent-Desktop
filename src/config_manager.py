from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from utils import BASE_DIR


CONFIG_PATH = BASE_DIR / "config.json"
EXAMPLE_CONFIG_PATH = BASE_DIR / "config.json.example"


class ConfigError(RuntimeError):
    pass


def load_config(path: Path = CONFIG_PATH) -> dict[str, Any]:
    if not path.exists():
        if EXAMPLE_CONFIG_PATH.exists():
            return json.loads(EXAMPLE_CONFIG_PATH.read_text(encoding="utf-8"))
        raise ConfigError(f"No existe el archivo de configuracion: {path}")

    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ConfigError(f"config.json no tiene JSON valido: {exc}") from exc


def get_default_country_code(config: dict[str, Any]) -> str:
    return (
        config.get("googleContacts", {})
        .get("codigoPaisPorDefecto", "+593")
    )


def get_response_options(config: dict[str, Any]) -> list[dict[str, str]]:
    options = config.get("opcionesRespuesta", [])
    if not isinstance(options, list):
        return []
    return [
        {
            "codigo": str(item.get("codigo", "")),
            "texto": str(item.get("texto", "")),
            "accionSugerida": str(item.get("accionSugerida", "")),
            "prioridad": str(item.get("prioridad", "")),
        }
        for item in options
        if isinstance(item, dict)
    ]
