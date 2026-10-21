"""
Capacidades de edición que añade el plugin premium (office_suite).

El visor gratuito solo muestra documentos. Cuando office_suite se carga (con
licencia del backend) registra aquí sus manejadores, p. ej. "pdf_edit"; el
puente comprueba en Python que la capacidad existe antes de ejecutar
cualquier operación de escritura (no basta con que la página la pida).
"""
from __future__ import annotations

from typing import Any, Dict, List

_caps: Dict[str, Any] = {}


def register(name: str, handler: Any) -> None:
    _caps[name] = handler


def unregister(name: str) -> None:
    _caps.pop(name, None)


def get(name: str):
    return _caps.get(name)


def names() -> List[str]:
    return sorted(_caps)
