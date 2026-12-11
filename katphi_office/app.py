"""
Integración con el navegador: host katphi-app://office/, puente QWebChannel
por pestaña y apertura de documentos.

Rutas del host:
  /viewer.html, /viewer.js, /pdfjs/...   archivos estáticos (web/)
  /qwebchannel.js                        cliente del canal (recurso de Qt)
  /doc/<token>/model.json                modelo del documento (cuando está listo)
  /doc/<token>/raw                       bytes del archivo mostrado (PDF)
  /<montaje>/...                         archivos de otro plugin (p. ej. /suite/ del
                                         editor premium), ver register_mount()
"""
from __future__ import annotations

from office_viewer_i18n import tr
import base64
import json
import logging
import os
import shutil

from PySide6.QtCore import QFile, QIODevice, QObject, QSettings, Qt, QUrl, Signal, Slot
from PySide6.QtGui import QDesktopServices, QPalette
from PySide6.QtWidgets import QApplication, QFileDialog, QMessageBox

from . import APP_HOST, WEB_DIR, capabilities, detect
from .sessions import STORE

logger = logging.getLogger(__name__)

_FILTER = (tr("Documentos (*.pdf *.docx *.docm *.odt *.doc *.rtf *.txt *.md "
           "*.xlsx *.xlsm *.ods *.xls *.csv *.tsv *.pptx *.pptm *.odp *.ppt);;"
           "Todos los archivos (*)"))
_RECENTS_KEY = "recent_files"
_MAX_RECENTS = 15

# PDF.js necesita WebAssembly (decodificadores de imagen); sin red externa
OFFICE_CSP = ("default-src 'self'; script-src 'self' 'wasm-unsafe-eval'; "
              "style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; "
              "font-src 'self' data: blob:; connect-src 'self' data: blob:; "
              "worker-src 'self' blob:; object-src 'none'; frame-src 'none'; "
              "base-uri 'none'; form-action 'none'")

_qwc_js = b""
_mounts = {}   # prefijo → carpeta (archivos estáticos de otros plugins)


def _private_mode() -> bool:
    try:
        from constants import is_private_mode
        return bool(is_private_mode())
    except Exception:
        return False


def _qwebchannel_js() -> bytes:
    global _qwc_js
    if not _qwc_js:
        import PySide6.QtWebChannel  # noqa: F401  (registra el recurso)
        f = QFile(":/qtwebchannel/qwebchannel.js")
        if f.open(QIODevice.OpenModeFlag.ReadOnly):
            _qwc_js = bytes(f.readAll())
            f.close()
    return _qwc_js


def register_mount(prefix: str, folder) -> None:
    """Sirve `folder` en katphi-app://office/<prefix>/ (mismo origen que el visor)."""
    from pathlib import Path
    _mounts[prefix.strip("/")] = Path(folder).resolve()


def unregister_mount(prefix: str) -> None:
    _mounts.pop(prefix.strip("/"), None)


# Textos de web/viewer.js (L('...')); se traducen con tr() en /i18n.js.
JS_TEXTS = ['Abrir con la aplicación del sistema', 'Hoja de cálculo', 'Documento', 'Presentación', 'Solo lectura', 'Editar con Katphi Office', 'La edición se instala con el plugin Katphi Office (premium) desde la tienda de plugins', 'La edición de documentos de texto y presentaciones aún no está disponible', 'Imprimir (Ctrl+P)', 'Guardar una copia', 'Abriendo documento…', 'No se pudo abrir el documento', 'No se pudo leer el documento', 'Error al mostrar el documento: ', 'Alejar', 'Acercar', 'El libro no tiene hojas visibles', 'Abriendo el editor de hojas…', 'Diapositiva anterior', 'Diapositiva siguiente', 'Presentar (F5)', 'La presentación no tiene diapositivas', 'Buscar', 'Página anterior', 'Página siguiente', 'Ajustar al ancho', 'Hay cambios sin guardar en las anotaciones. Se guardarán antes de continuar. ¿Seguir?', 'Editar PDF', 'Seleccionar', 'Añadir texto', 'Dibujar o firmar a mano', 'Resaltar texto', 'Insertar imagen o firma escaneada', 'Guardar (Ctrl+S)', 'Guardar como…', 'Girar la página actual', 'Eliminar la página actual', 'Extraer páginas a un PDF nuevo', 'Añadir páginas de otros PDF al final',
            # editor de hojas (plugin office_suite)
            'No se pudo abrir el libro en el editor', 'Guardar como… (.xlsx o .csv)']


def _i18n_js() -> bytes:
    """window.KATPHI_I18N con los textos del visor en el idioma del navegador."""
    try:
        from i18n import get_language
        lang = get_language()
    except ImportError:
        lang = "es"
    table = {t: tr(t) for t in JS_TEXTS}
    table = {k: v for k, v in table.items() if v != k}
    js = ("window.KATPHI_I18N = " + json.dumps(table, ensure_ascii=False) + ";\n"
          "document.documentElement.lang = " + json.dumps(lang) + ";\n"
          "document.addEventListener('DOMContentLoaded', () => {\n"
          "  const st = document.getElementById('state');\n"
          "  if (st && window.KATPHI_I18N[st.textContent]) st.textContent = window.KATPHI_I18N[st.textContent];\n"
          "});\n")
    return js.encode("utf-8")


def _dynamic(path: str, job):
    """Contenido generado del host office (None → archivos estáticos)."""
    if path == "/qwebchannel.js":
        return "text/javascript", _qwebchannel_js()
    if path == "/i18n.js":
        return "text/javascript", _i18n_js()
    parts = path.strip("/").split("/")
    if parts and parts[0] in _mounts and len(parts) > 1:
        import app_scheme
        return app_scheme._AppSchemeHandler._static(_mounts[parts[0]], "/" + "/".join(parts[1:]))
    if len(parts) == 3 and parts[0] == "doc":
        session = STORE.get(parts[1])
        if session is None or session.status != "ready":
            return None
        if parts[2] == "model.json":
            return "application/json", session.model_json
        if parts[2] == "raw" and session.family == "pdf":
            with open(session.view_path, "rb") as f:
                return "application/pdf", f.read()
    return None


def register_host() -> None:
    import app_scheme
    app_scheme.register_app_host(APP_HOST, WEB_DIR, dynamic=_dynamic, csp=OFFICE_CSP)


# ---------------------------------------------------------------- puente

class OfficeBridge(QObject):
    """Objeto expuesto a la página del visor. Solo actúa sobre SU documento."""

    docReady = Signal(str)        # token: modelo listo (o error) → la página recarga

    def __init__(self, token: str, browser, main_window):
        super().__init__(browser)
        self._token = token
        self._browser = browser
        self._main = main_window

    def _session(self, token):
        if token != self._token:
            return None
        return STORE.get(token)

    @Slot(str, result=str)
    def status(self, token: str) -> str:
        s = self._session(token)
        return json.dumps(s.meta() if s else {"status": "error", "error": tr("Documento cerrado")})

    @Slot(str, result=str)
    def capabilities(self, token: str) -> str:
        s = self._session(token)
        if s is None:
            return "[]"
        return json.dumps(capabilities.names())

    @Slot(result=str)
    def theme(self) -> str:
        pal = QApplication.palette()
        c = lambda role: pal.color(role).name()
        return json.dumps({
            "bg": c(QPalette.Window), "surface": c(QPalette.Base),
            "text": c(QPalette.WindowText), "muted": c(QPalette.PlaceholderText),
            "accent": c(QPalette.Highlight), "accentText": c(QPalette.HighlightedText),
            "button": c(QPalette.Button), "border": c(QPalette.Mid),
            "dark": pal.color(QPalette.Window).lightness() < 128})

    @Slot(str, bool)
    def setDirty(self, token: str, dirty: bool) -> None:
        s = self._session(token)
        if s is None:
            return
        s.dirty = bool(dirty)
        tm = getattr(self._main, "tab_manager", None)
        if tm is not None and hasattr(tm, "set_app_tab_title"):
            tm.set_app_tab_title(self._browser, ("* " if s.dirty else "") + s.name)

    @Slot(str)
    def openExternally(self, token: str) -> None:
        s = self._session(token)
        if s is not None:
            QDesktopServices.openUrl(QUrl.fromLocalFile(s.path))

    @Slot(str)
    def saveCopy(self, token: str) -> None:
        s = self._session(token)
        if s is None:
            return
        dest, _ = QFileDialog.getSaveFileName(
            self._browser, tr("Guardar una copia"), os.path.join(os.path.expanduser("~"), s.name))
        if dest and os.path.abspath(dest) != s.path:
            try:
                shutil.copyfile(s.path, dest)
            except OSError as e:
                QMessageBox.warning(self._browser, tr("Katphi Office"), tr("No se pudo guardar: {e}", e=e))

    @Slot()
    def openStore(self) -> None:
        """Abre la tienda de plugins (para instalar la edición premium)."""
        if hasattr(self._main, "plugin_store_dock") and self._main.plugin_store_dock \
                and self._main.plugin_store_dock.isVisible():
            return
        if hasattr(self._main, "toggle_plugin_store"):
            self._main.toggle_plugin_store()

    @Slot(str)
    def printDoc(self, token: str) -> None:
        s = self._session(token)
        if s is not None:
            print_session(s, self._browser)

    @Slot(str)
    def reload(self, token: str) -> None:
        s = self._session(token)
        if s is not None:
            STORE.load(s)

    # ---- edición (solo si el plugin premium registró la capacidad)

    @Slot(str, str, bool, result=str)
    def pdfSave(self, token: str, data_b64: str, save_as: bool) -> str:
        s = self._session(token)
        handler = capabilities.get("pdf_edit")
        if s is None or handler is None or s.family != "pdf":
            return json.dumps({"ok": False, "error": tr("Edición de PDF no disponible")})
        try:
            data = base64.b64decode(data_b64, validate=True)
        except Exception:
            return json.dumps({"ok": False, "error": tr("Datos no válidos")})
        return json.dumps(handler.save(s, data, bool(save_as), self._browser))

    @Slot(str, result=str)
    def sheetsLoad(self, token: str) -> str:
        s = self._session(token)
        handler = capabilities.get("sheets_edit")
        if s is None or handler is None or s.family != "sheets":
            return json.dumps({"ok": False, "error": tr("Edición de hojas no disponible")})
        return json.dumps(handler.load(s), ensure_ascii=False, separators=(",", ":"))

    @Slot(str, str, bool, result=str)
    def sheetsSave(self, token: str, payload: str, save_as: bool) -> str:
        s = self._session(token)
        handler = capabilities.get("sheets_edit")
        if s is None or handler is None or s.family != "sheets":
            return json.dumps({"ok": False, "error": tr("Edición de hojas no disponible")})
        result = handler.save(s, payload, bool(save_as), self._browser)
        if result.get("ok"):
            self.setDirty(token, False)
            _add_recent(s.path)
        return json.dumps(result, ensure_ascii=False)

    @Slot(str, str, result=str)
    def pdfPageOp(self, token: str, op_json: str) -> str:
        s = self._session(token)
        handler = capabilities.get("pdf_pages")
        if s is None or handler is None or s.family != "pdf":
            return json.dumps({"ok": False, "error": tr("Operaciones de página no disponibles")})
        try:
            op = json.loads(op_json)
        except ValueError:
            return json.dumps({"ok": False, "error": tr("Operación no válida")})
        if not isinstance(op, dict):
            return json.dumps({"ok": False, "error": tr("Operación no válida")})
        return json.dumps(handler.page_op(s, op, self._browser))


def _on_finished(token: str) -> None:
    s = STORE.get(token)
    if s is None:
        return
    bridge = s.extra.get("bridge")
    if bridge is not None:
        try:
            bridge.docReady.emit(token)
        except RuntimeError:
            pass


STORE.notifier.finished.connect(_on_finished)


# ---------------------------------------------------------------- imprimir

def print_session(session, parent) -> None:
    from PySide6.QtPrintSupport import QPrintDialog, QPrinter
    printer = QPrinter(QPrinter.PrinterMode.HighResolution)
    dlg = QPrintDialog(printer, parent)
    if dlg.exec() != QPrintDialog.DialogCode.Accepted:
        return
    if session.family == "pdf":
        _print_pdf(session.view_path, printer)
    else:
        browser = session.extra.get("browser")
        if browser is not None:
            browser.print(printer)
            session.extra["printer"] = printer   # vivo hasta que termine


def _print_pdf(path: str, printer) -> None:
    """PDF con QtPdf (cada página a la resolución de la impresora)."""
    from PySide6.QtCore import QSize
    from PySide6.QtGui import QPainter
    from PySide6.QtPdf import QPdfDocument
    doc = QPdfDocument()
    doc.load(path)
    painter = QPainter()
    if not painter.begin(printer):
        return
    try:
        rect = printer.pageRect(printer.Unit.DevicePixel).toRect()
        first, last = 0, doc.pageCount() - 1
        if printer.fromPage() > 0:
            first, last = printer.fromPage() - 1, min(printer.toPage() - 1, last)
        for i in range(first, last + 1):
            if i > first:
                printer.newPage()
            size = doc.pagePointSize(i).toSize().scaled(rect.size(), Qt.AspectRatioMode.KeepAspectRatio)
            img = doc.render(i, QSize(size.width(), size.height()))
            painter.drawImage(0, 0, img)
    finally:
        painter.end()
        doc.close()


# ---------------------------------------------------------------- abrir

def recent_files() -> list:
    v = QSettings("Katphi", "Office").value(_RECENTS_KEY, [])
    if isinstance(v, str):
        v = [v]
    return [p for p in (v or []) if isinstance(p, str) and os.path.isfile(p)]


def _add_recent(path: str) -> None:
    if _private_mode():
        return
    items = [p for p in recent_files() if p != path]
    items.insert(0, path)
    QSettings("Katphi", "Office").setValue(_RECENTS_KEY, items[:_MAX_RECENTS])


def open_document(main_window, path: str) -> bool:
    """Abre `path` en una pestaña de Katphi Office."""
    if not os.path.isfile(path):
        return False
    return _open_session(main_window, STORE.create(path, private=_private_mode()))


def new_document(main_window, family: str = "sheets") -> bool:
    """Documento nuevo sin archivo (de momento, libros de cálculo del editor premium)."""
    if family != "sheets" or capabilities.get("sheets_edit") is None:
        return False
    n = 1 + sum(1 for s in STORE.sessions() if s.extra.get("new"))
    session = STORE.create_new(tr("Libro{n}.xlsx", n=n), "sheets", "xlsx", private=_private_mode())
    return _open_session(main_window, session)


def _open_session(main_window, session) -> bool:
    tm = getattr(main_window, "tab_manager", None)
    if tm is None or not hasattr(tm, "add_app_tab"):
        STORE.close(session.token)
        return False
    from PySide6.QtWebChannel import QWebChannel
    import app_scheme
    is_new = bool(session.extra.get("new"))

    def before_load(browser):
        bridge = OfficeBridge(session.token, browser, main_window)
        channel = QWebChannel(browser.page())
        channel.registerObject("office", bridge)
        browser.page().setWebChannel(channel)   # página propia: mundo principal
        session.extra.update(bridge=bridge, channel=channel, browser=browser)

    def on_close():
        if session.dirty:
            ans = QMessageBox.question(
                main_window, tr("Katphi Office"),
                tr("«{name}» tiene cambios sin guardar. ¿Cerrar y descartarlos?", name=session.name),
                QMessageBox.Discard | QMessageBox.Cancel, QMessageBox.Cancel)
            if ans != QMessageBox.Discard:
                return False
        STORE.close(session.token)
        return True

    icon = None
    try:
        from ui.core.strip_icons import build_nav_icon
        from PySide6.QtCore import QSize
        icon = build_nav_icon("file-text", None, QSize(16, 16))
    except Exception:
        pass
    url = app_scheme.app_url(APP_HOST, "viewer.html") + "#" + session.token
    browser = tm.add_app_tab(url, session.name, icon=icon, on_close=on_close,
                             display=session.path or session.name, before_load=before_load)
    if browser is None:
        STORE.close(session.token)
        return False
    if not is_new:
        STORE.load(session)
        _add_recent(session.path)
    return True


def ask_open(main_window) -> None:
    start = recent_files()[0] if recent_files() else os.path.expanduser("~")
    paths, _ = QFileDialog.getOpenFileNames(main_window, tr("Abrir documento"),
                                            os.path.dirname(start) if os.path.isfile(start) else start,
                                            _FILTER)
    for p in paths:
        open_document(main_window, p)


EXTENSIONS = sorted(detect.EXTENSIONS)
MIME_TYPES = detect.MIME_TYPES
