"""
Detección del tipo real de un documento por su contenido (firma), no por la
extensión: un .docx renombrado a .pdf se abre como documento, y un ejecutable
renombrado a .xlsx se rechaza.
"""
from __future__ import annotations

from office_viewer_i18n import tr
import os
import zipfile
from dataclasses import dataclass

from .safety import MAX_FILE_SIZE, UnsafeDocument

# Familias: sheets, document, slides, pdf
EXTENSIONS = {
    ".xlsx": "sheets", ".xlsm": "sheets", ".ods": "sheets", ".csv": "sheets",
    ".tsv": "sheets", ".xls": "sheets",
    ".docx": "document", ".docm": "document", ".odt": "document", ".txt": "document",
    ".md": "document", ".markdown": "document", ".rtf": "document", ".doc": "document",
    ".pptx": "slides", ".pptm": "slides", ".odp": "slides", ".ppt": "slides",
    ".pdf": "pdf",
}

MIME_TYPES = [
    "application/pdf",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "application/vnd.ms-excel.sheet.macroenabled.12",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    "application/vnd.oasis.opendocument.text",
    "application/vnd.oasis.opendocument.spreadsheet",
    "application/vnd.oasis.opendocument.presentation",
    "application/msword", "application/vnd.ms-excel", "application/vnd.ms-powerpoint",
    "application/rtf", "text/csv", "text/tab-separated-values", "text/markdown",
]

# Formatos antiguos que solo se abren convertidos con LibreOffice
LEGACY = {".doc": ".docx", ".xls": ".xlsx", ".ppt": ".pptx", ".odp": ".pptx",
          ".rtf": ".docx"}

_ODF_MIMES = {
    "application/vnd.oasis.opendocument.text": ("document", "odt"),
    "application/vnd.oasis.opendocument.spreadsheet": ("sheets", "ods"),
    "application/vnd.oasis.opendocument.presentation": ("slides", "odp"),
}


@dataclass
class Detected:
    family: str     # sheets | document | slides | pdf
    fmt: str        # xlsx, docx, pdf, csv, doc...
    macros: bool = False


def _ooxml_kind(zf: zipfile.ZipFile):
    names = set(zf.namelist())
    if "[Content_Types].xml" not in names:
        return None
    macros = any(n.lower().endswith("vbaproject.bin") for n in names)
    if any(n.startswith("word/") for n in names):
        return Detected("document", "docm" if macros else "docx", macros)
    if any(n.startswith("xl/") for n in names):
        return Detected("sheets", "xlsm" if macros else "xlsx", macros)
    if any(n.startswith("ppt/") for n in names):
        return Detected("slides", "pptm" if macros else "pptx", macros)
    return None


def detect(path: str) -> Detected:
    """Tipo real del archivo. Lanza UnsafeDocument si no es un formato soportado."""
    size = os.path.getsize(path)
    if size > MAX_FILE_SIZE:
        raise UnsafeDocument(tr("El archivo es demasiado grande para abrirlo aquí"))
    ext = os.path.splitext(path)[1].lower()
    with open(path, "rb") as f:
        head = f.read(2048)

    if head.startswith(b"%PDF-") or (b"%PDF-" in head[:1024] and ext == ".pdf"):
        return Detected("pdf", "pdf")
    if head.startswith(b"PK\x03\x04"):
        try:
            with zipfile.ZipFile(path) as zf:
                kind = _ooxml_kind(zf)
                if kind:
                    return kind
                if "mimetype" in zf.namelist():
                    mime = zf.read("mimetype")[:200].decode("ascii", "ignore").strip()
                    if mime in _ODF_MIMES:
                        fam, fmt = _ODF_MIMES[mime]
                        return Detected(fam, fmt)
        except zipfile.BadZipFile as e:
            raise UnsafeDocument(tr("El archivo está dañado ({e})", e=e)) from e
        raise UnsafeDocument(tr("Archivo ZIP que no es un documento de Office"))
    if head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        # OLE2: Word/Excel/PowerPoint 97-2003; la extensión dice cuál
        if ext in (".doc", ".xls", ".ppt"):
            return Detected(EXTENSIONS[ext], ext[1:])
        raise UnsafeDocument(tr("Documento de Office antiguo de tipo desconocido"))
    if head.lstrip().startswith(b"{\\rtf"):
        return Detected("document", "rtf")

    # Texto: CSV/TSV/TXT/MD por extensión, si de verdad parece texto
    if ext in (".csv", ".tsv", ".txt", ".md", ".markdown") and b"\x00" not in head:
        fmt = ext[1:] if ext != ".markdown" else "md"
        return Detected(EXTENSIONS[ext], fmt)
    raise UnsafeDocument("Formato no soportado")
