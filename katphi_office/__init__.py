"""
Katphi Office: núcleo común del visor gratuito (office_viewer) y del editor
premium (office_suite).

El nombre del paquete es único a propósito: los plugins comparten intérprete y
un paquete con nombre genérico ("core", "ui"...) choca con el de otro plugin.
"""
import os
import sys

PLUGIN_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WEB_DIR = os.path.join(PLUGIN_DIR, "web")
VENDOR_DIR = os.path.join(PLUGIN_DIR, "_vendor")

# Host del esquema katphi-app:// donde se sirven los editores
APP_HOST = "office"

# Librerías Python puras vendorizadas (python-docx, python-pptx, pypdf,
# defusedxml, XlsxWriter). Se añaden AL FINAL de sys.path: si el navegador ya
# trae una versión propia, se usa esa.
if os.path.isdir(VENDOR_DIR) and VENDOR_DIR not in sys.path:
    sys.path.append(VENDOR_DIR)
