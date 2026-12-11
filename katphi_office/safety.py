"""
Defensas frente a documentos hostiles: bombas ZIP, rutas internas raras y XML
con entidades (XXE, "billion laughs").
"""
from __future__ import annotations

from office_viewer_i18n import tr
import zipfile

# Límites (un .xlsx de 100.000 filas real ronda 20-60 MB descomprimido)
MAX_FILE_SIZE = 300 * 1024 * 1024          # archivo en disco
MAX_UNCOMPRESSED = 500 * 1024 * 1024       # suma descomprimida del ZIP
MAX_ENTRIES = 20000
MAX_RATIO = 200                            # descomprimido / comprimido por entrada


class UnsafeDocument(Exception):
    """El archivo supera los límites o tiene una estructura sospechosa."""


def check_zip(path: str) -> zipfile.ZipFile:
    """Abre un ZIP comprobando tamaño, número de entradas, ratio y rutas."""
    try:
        zf = zipfile.ZipFile(path)
    except zipfile.BadZipFile as e:
        raise UnsafeDocument(tr("El archivo está dañado ({e})", e=e)) from e
    infos = zf.infolist()
    if len(infos) > MAX_ENTRIES:
        zf.close()
        raise UnsafeDocument(tr("El archivo tiene demasiadas partes internas"))
    total = 0
    for info in infos:
        name = info.filename
        if name.startswith(("/", "\\")) or ".." in name.replace("\\", "/").split("/"):
            zf.close()
            raise UnsafeDocument(tr("El archivo contiene rutas internas no válidas"))
        total += info.file_size
        if info.compress_size and info.file_size / info.compress_size > MAX_RATIO \
                and info.file_size > 10 * 1024 * 1024:
            zf.close()
            raise UnsafeDocument(tr("El archivo parece una bomba ZIP (compresión anómala)"))
    if total > MAX_UNCOMPRESSED:
        zf.close()
        raise UnsafeDocument(tr("El archivo descomprimido es demasiado grande"))
    return zf


def parse_xml(data: bytes):
    """ElementTree seguro (defusedxml): sin entidades ni DTD externas."""
    from defusedxml import ElementTree
    return ElementTree.fromstring(data, forbid_dtd=True)
