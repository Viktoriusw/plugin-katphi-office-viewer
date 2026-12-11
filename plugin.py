#!/usr/bin/env python3
"""
Katphi Office - visor (plugin gratuito).

Abre PDF, .docx/.odt/.txt/.md/.rtf, .xlsx/.ods/.csv y .pptx en una pestaña
del navegador (katphi-app://office/). Los formatos antiguos (.doc, .xls,
.ppt) se abren convertidos con LibreOffice si está instalado. La edición la
añade el plugin premium office_suite.
"""

try:
    from office_viewer_i18n import tr
except ImportError:  # carpeta del plugin aún fuera de sys.path
    import os as _os, sys as _sys
    _sys.path.insert(0, _os.path.dirname(_os.path.abspath(__file__)))
    from office_viewer_i18n import tr
import os
import sys

# La carpeta del plugin en sys.path para importar el paquete katphi_office
_PLUGIN_DIR = os.path.dirname(os.path.abspath(__file__))
if _PLUGIN_DIR not in sys.path:
    sys.path.insert(0, _PLUGIN_DIR)

from plugins.plugin_base import PluginBase, PluginMetadata
from PySide6.QtCore import Qt
from PySide6.QtGui import QCursor, QKeySequence, QShortcut
from PySide6.QtWidgets import QMenu

SHORTCUT = "Ctrl+Shift+O"
PLUGIN_ID = "office_viewer"


class OfficeViewerPlugin(PluginBase):

    def __init__(self):
        super().__init__()
        self.browser = None
        self.sidebar_action = None
        self._shortcut = None

    def get_metadata(self) -> PluginMetadata:
        return PluginMetadata(
            id=PLUGIN_ID,
            name="Katphi Office (visor)",
            version="1.0.0",
            author="Katphi Team",
            description=tr("Visor de PDF, documentos, hojas de cálculo y presentaciones"),
            permissions=["file_system", "ui_modification"],
            tags=["office", "pdf", "docx", "xlsx", "pptx", "viewer"],
            min_browser_version="3.6.0",
        )

    def initialize(self, browser_instance) -> bool:
        import file_handlers
        from katphi_office import app

        self.browser = browser_instance
        app.register_host()
        file_handlers.register(
            PLUGIN_ID, app.EXTENSIONS, app.MIME_TYPES,
            lambda path: app.open_document(self.browser, path),
            label="Katphi Office", priority=10)

        if hasattr(browser_instance, "_make_strip_action"):
            self.sidebar_action = browser_instance._make_strip_action(
                "file-text", tr("Katphi Office: abrir documento"), self.show_menu)

        self._shortcut = QShortcut(QKeySequence(SHORTCUT), browser_instance)
        self._shortcut.setContext(Qt.ApplicationShortcut)
        self._shortcut.activated.connect(lambda: app.ask_open(self.browser))
        return True

    def show_menu(self):
        """Abrir… y archivos recientes."""
        from katphi_office import app
        menu = QMenu(self.browser)
        open_act = menu.addAction(tr("Abrir documento…  ({SHORTCUT})", SHORTCUT=SHORTCUT))
        open_act.triggered.connect(lambda: app.ask_open(self.browser))
        from katphi_office import capabilities
        if capabilities.get("sheets_edit") is not None:     # Katphi Office premium
            new_act = menu.addAction(tr("Nueva hoja de cálculo"))
            new_act.triggered.connect(lambda: app.new_document(self.browser, "sheets"))
        recents = app.recent_files()
        if recents:
            menu.addSeparator()
            head = menu.addAction(tr("Recientes"))
            head.setEnabled(False)
            for path in recents[:10]:
                act = menu.addAction(os.path.basename(path).replace("&", "&&"))
                act.setToolTip(path)
                act.triggered.connect(lambda _=False, p=path: app.open_document(self.browser, p))
        menu.exec(QCursor.pos())

    def get_sidebar_action(self):
        return self.sidebar_action

    def shutdown(self) -> bool:
        import file_handlers
        file_handlers.unregister(PLUGIN_ID)
        if self._shortcut is not None:
            self._shortcut.setEnabled(False)
            self._shortcut = None
        return True


_plugin_instance = None


def initialize_plugin():
    global _plugin_instance
    if _plugin_instance is None:
        _plugin_instance = OfficeViewerPlugin()
    return True


def get_plugin_instance():
    return _plugin_instance


def shutdown_plugin():
    global _plugin_instance
    if _plugin_instance is not None:
        _plugin_instance.shutdown()
        _plugin_instance = None
    return True


# El gestor de plugins de versiones anteriores busca `shutdown` en el módulo
shutdown = shutdown_plugin
