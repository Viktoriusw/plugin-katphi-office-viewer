"""
Motor de compatibilidad: LibreOffice headless, si está instalado, para abrir
formatos antiguos (.doc, .xls, .ppt, .rtf, .odp) convirtiéndolos a uno moderno.

No se distribuye LibreOffice: se usa el del sistema. Cada conversión corre en
un proceso aparte, con un perfil temporal (no toca el del usuario), sin
macros y con tiempo máximo.
"""
from __future__ import annotations

from office_viewer_i18n import tr
import glob
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

TIMEOUT = 90


def find_soffice() -> str:
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    candidates = []
    if sys.platform.startswith("win"):
        for base in (os.environ.get("ProgramFiles", r"C:\Program Files"),
                     os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")):
            candidates.append(os.path.join(base, "LibreOffice", "program", "soffice.exe"))
    elif sys.platform == "darwin":
        candidates.append(tr("/Applications/LibreOffice.app/Contents/MacOS/soffice"))
    else:
        candidates += ["/usr/lib/libreoffice/program/soffice", "/opt/libreoffice/program/soffice"]
        candidates += glob.glob("/opt/libreoffice*/program/soffice")
    for c in candidates:
        if os.path.isfile(c):
            return c
    return ""


def available() -> bool:
    return bool(find_soffice())


class ConversionError(Exception):
    pass


def convert(path: str, target_ext: str, out_dir: str = None) -> str:
    """Convierte con LibreOffice y devuelve la ruta del archivo nuevo."""
    soffice = find_soffice()
    if not soffice:
        raise ConversionError(tr("LibreOffice no está instalado"))
    target = target_ext.lstrip(".")
    out_dir = out_dir or tempfile.mkdtemp(prefix="katphi-office-")
    profile = tempfile.mkdtemp(prefix="katphi-lo-profile-")
    try:
        cmd = [soffice, f"-env:UserInstallation={Path(profile).as_uri()}",
               "--headless", "--norestore", "--nolockcheck", "--nodefault",
               "--convert-to", target, "--outdir", out_dir, path]
        flags = 0
        if sys.platform.startswith("win"):
            flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        try:
            proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                  timeout=TIMEOUT, creationflags=flags)
        except subprocess.TimeoutExpired as e:
            raise ConversionError(tr("LibreOffice tardó demasiado en convertir el archivo")) from e
        result = os.path.join(out_dir, Path(path).stem + "." + target)
        if proc.returncode != 0 or not os.path.isfile(result):
            err = (proc.stderr or b"").decode("utf-8", "replace")[-300:]
            raise ConversionError(f"LibreOffice no pudo convertir el archivo. {err}".strip())
        return result
    finally:
        shutil.rmtree(profile, ignore_errors=True)
