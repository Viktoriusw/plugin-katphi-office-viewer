"""
Documentos abiertos: una sesión por pestaña, identificada por un token
aleatorio. La página del visor solo conoce su token; nunca recibe ni envía
rutas del disco.

La conversión (lenta y expuesta a archivos hostiles) se hace en un hilo
aparte; al terminar se avisa al hilo principal con una señal.
"""
from __future__ import annotations

from office_viewer_i18n import tr
import json
import logging
import os
import secrets
import shutil
import threading
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from typing import Dict, Optional

from PySide6.QtCore import QObject, Signal

from . import compat, detect
from .safety import UnsafeDocument

logger = logging.getLogger(__name__)


@dataclass
class DocumentSession:
    token: str
    path: str                 # archivo original del usuario
    name: str
    private: bool = False
    family: str = ""
    fmt: str = ""
    status: str = "loading"   # loading | ready | error
    error: str = ""
    model_json: bytes = b""
    view_path: str = ""       # archivo que se muestra (convertido si era antiguo)
    converted_from: str = ""
    macros: bool = False
    read_only: bool = False
    dirty: bool = False
    version: int = 0
    temp_dir: str = ""
    extra: dict = field(default_factory=dict)   # bridge, canal... (referencias Qt)

    def meta(self) -> dict:
        return {"token": self.token, "name": self.name, "family": self.family,
                "fmt": self.fmt, "status": self.status, "error": self.error,
                "version": self.version, "convertedFrom": self.converted_from,
                "macros": self.macros, "readOnly": self.read_only,
                "dirty": self.dirty, "private": self.private}


class _Notifier(QObject):
    finished = Signal(str)   # token


def build_model(session: DocumentSession) -> dict:
    """Detecta y convierte el archivo (se ejecuta en un hilo)."""
    det = detect.detect(session.path)
    session.family, session.fmt, session.macros = det.family, det.fmt, det.macros
    session.view_path = session.path
    try:
        session.read_only = not os.access(session.path, os.W_OK)
    except OSError:
        session.read_only = True
    warnings = []
    fmt = det.fmt
    if "." + fmt in detect.LEGACY:
        target = detect.LEGACY["." + fmt]
        if compat.available():
            import tempfile
            session.temp_dir = tempfile.mkdtemp(prefix="katphi-office-")
            session.view_path = compat.convert(session.path, target, session.temp_dir)
            session.converted_from = fmt
            fmt = target.lstrip(".")
            session.fmt = fmt
            warnings.append(tr("Archivo .{converted_from} convertido con LibreOffice para verlo; para editarlo se guardaría como .{fmt}.", converted_from=session.converted_from, fmt=fmt))
        elif fmt != "rtf":
            raise UnsafeDocument(
                tr("Los archivos .{fmt} (formato antiguo de Office) necesitan LibreOffice instalado para abrirse aquí. Puedes abrirlo con la aplicación del sistema.", fmt=fmt))
    if det.macros:
        warnings.append(tr("El documento contiene macros. Katphi nunca las ejecuta."))

    if session.family == "pdf":
        model = {"kind": "pdf"}
    elif session.family == "sheets":
        from . import sheets
        model = sheets.load(session.view_path, fmt)
    elif session.family == "document":
        from . import documents
        model = documents.load(session.view_path, fmt)
    elif session.family == "slides":
        from . import slides
        model = slides.load(session.view_path, fmt)
    else:
        raise UnsafeDocument("Formato no soportado")
    model["warnings"] = warnings + model.get("warnings", [])
    return model


class SessionStore:

    def __init__(self):
        self._sessions: Dict[str, DocumentSession] = {}
        self._lock = threading.Lock()
        self._pool = ThreadPoolExecutor(max_workers=2, thread_name_prefix="katphi-office")
        self.notifier = _Notifier()

    def create(self, path: str, private: bool = False) -> DocumentSession:
        token = secrets.token_urlsafe(24)
        s = DocumentSession(token=token, path=os.path.abspath(path),
                            name=os.path.basename(path), private=private)
        with self._lock:
            self._sessions[token] = s
        return s

    def create_new(self, name: str, family: str, fmt: str, private: bool = False) -> DocumentSession:
        """Documento nuevo, sin archivo todavía (se elige al guardar)."""
        token = secrets.token_urlsafe(24)
        s = DocumentSession(token=token, path="", name=name, private=private, family=family,
                            fmt=fmt, status="ready", version=1)
        s.extra["new"] = True
        s.model_json = json.dumps({"kind": family, "sheets": [], "warnings": []}).encode()
        with self._lock:
            self._sessions[token] = s
        return s

    def get(self, token: str) -> Optional[DocumentSession]:
        if not isinstance(token, str):
            return None
        with self._lock:
            return self._sessions.get(token)

    def sessions(self):
        with self._lock:
            return list(self._sessions.values())

    def load(self, session: DocumentSession) -> None:
        """Convierte en segundo plano y emite notifier.finished(token)."""
        session.status = "loading"
        self._pool.submit(self._run, session)

    def _run(self, session: DocumentSession) -> None:
        try:
            model = build_model(session)
            session.model_json = json.dumps(model, ensure_ascii=False,
                                            separators=(",", ":")).encode("utf-8")
            session.version += 1
            session.status = "ready"
        except UnsafeDocument as e:
            session.status, session.error = "error", str(e)
        except compat.ConversionError as e:
            session.status, session.error = "error", str(e)
        except Exception as e:
            logger.exception("[office] Error abriendo %s", session.path)
            session.status = "error"
            session.error = tr("No se pudo abrir el archivo ({name__}: {e})", name__=type(e).__name__, e=e)
        self.notifier.finished.emit(session.token)

    def close(self, token: str) -> None:
        with self._lock:
            s = self._sessions.pop(token, None)
        if s is None:
            return
        s.extra.clear()
        s.model_json = b""
        if s.temp_dir:
            shutil.rmtree(s.temp_dir, ignore_errors=True)


STORE = SessionStore()
