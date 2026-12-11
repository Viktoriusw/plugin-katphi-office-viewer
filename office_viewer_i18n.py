"""
Textos del plugin office_viewer en el idioma del navegador (español / inglés).

Los módulos del plugin importan ``from office_viewer_i18n import tr``. Con un
navegador con i18n (3.6.2+) se registra este catálogo y tr() traduce; con un
navegador anterior tr() devuelve el texto en español tal cual.
Catálogo generado: EN = español -> inglés, ES = inglés -> español.
"""

EN = {
    'Abriendo documento…': 'Opening document…',
    'Abriendo el editor de hojas…': 'Opening the sheet editor…',
    'Abrir con la aplicación del sistema': 'Open with the system application',
    'Abrir documento': 'Open document',
    'Abrir documento…  ({SHORTCUT})': 'Open document…  ({SHORTCUT})',
    'Acercar': 'Zoom in',
    'Ajustar al ancho': 'Fit to width',
    'Alejar': 'Zoom out',
    'Algunas imágenes muy grandes no se muestran': 'Some very large images are not shown',
    'Archivo .{converted_from} convertido con LibreOffice para verlo; para editarlo se guardaría como .{fmt}.': 'File .{converted_from} converted with LibreOffice to view it; editing it would save it as .{fmt}.',
    'Archivo ZIP que no es un documento de Office': 'ZIP file that is not an Office document',
    'Añadir páginas de otros PDF al final': 'Add pages from other PDFs at the end',
    'Añadir texto': 'Add text',
    'Buscar': 'Search',
    'Datos no válidos': 'Invalid data',
    'Diapositiva anterior': 'Previous slide',
    'Diapositiva siguiente': 'Next slide',
    'Dibujar o firmar a mano': 'Draw or sign by hand',
    'Documento': 'Document',
    'Documento cerrado': 'Document closed',
    'Documento de Office antiguo de tipo desconocido': 'Old Office document of unknown type',
    'Documentos (*.pdf *.docx *.docm *.odt *.doc *.rtf *.txt *.md *.xlsx *.xlsm *.ods *.xls *.csv *.tsv *.pptx *.pptm *.odp *.ppt);;Todos los archivos (*)': 'Documents (*.pdf *.docx *.docm *.odt *.doc *.rtf *.txt *.md *.xlsx *.xlsm *.ods *.xls *.csv *.tsv *.pptx *.pptm *.odp *.ppt);;All files (*)',
    'Edición de PDF no disponible': 'PDF editing not available',
    'Edición de hojas no disponible': 'Sheet editing not available',
    'Editar PDF': 'Edit PDF',
    'Editar con Katphi Office': 'Edit with Katphi Office',
    'El archivo contiene rutas internas no válidas': 'The file contains invalid internal paths',
    'El archivo descomprimido es demasiado grande': 'The uncompressed file is too large',
    'El archivo es demasiado grande para abrirlo aquí': 'The file is too large to open here',
    'El archivo está dañado ({e})': 'The file is damaged ({e})',
    'El archivo parece una bomba ZIP (compresión anómala)': 'The file looks like a ZIP bomb (abnormal compression)',
    'El archivo tiene demasiadas partes internas': 'The file has too many internal parts',
    'El documento contiene macros. Katphi nunca las ejecuta.': 'The document contains macros. Katphi never runs them.',
    'El libro no tiene hojas visibles': 'The workbook has no visible sheets',
    'Eliminar la página actual': 'Delete the current page',
    'Error al mostrar el documento: ': 'Error showing the document: ',
    'Extraer páginas a un PDF nuevo': 'Extract pages to a new PDF',
    'FALSO': 'FALSE',
    'Formato de documento no soportado: {fmt}': 'Unsupported document format: {fmt}',
    'Formato de hoja no soportado: {fmt}': 'Unsupported sheet format: {fmt}',
    'Formato de presentación no soportado: {fmt}': 'Unsupported presentation format: {fmt}',
    'Girar la página actual': 'Rotate the current page',
    'Guardar (Ctrl+S)': 'Save (Ctrl+S)',
    'Guardar como…': 'Save as…',
    'Guardar como… (.xlsx o .csv)': 'Save as… (.xlsx or .csv)',
    'Guardar una copia': 'Save a copy',
    'Hay cambios sin guardar en las anotaciones. Se guardarán antes de continuar. ¿Seguir?': 'There are unsaved changes in the annotations. They will be saved before continuing. Continue?',
    'Hoja de cálculo': 'Spreadsheet',
    'Hoja1': 'Sheet1',
    'Imprimir (Ctrl+P)': 'Print (Ctrl+P)',
    'Insertar imagen o firma escaneada': 'Insert image or scanned signature',
    'Katphi Office: abrir documento': 'Katphi Office: open document',
    'La edición de documentos de texto y presentaciones aún no está disponible': 'Editing text documents and presentations is not available yet',
    'La edición se instala con el plugin Katphi Office (premium) desde la tienda de plugins': 'Editing is installed with the Katphi Office plugin (premium) from the plugin store',
    'La hoja «{name}» se muestra recortada': 'The sheet «{name}» is shown truncated',
    'La hoja «{title}» se muestra hasta {max_r} filas y {max_c} columnas': 'The sheet «{title}» is shown up to {max_r} rows and {max_c} columns',
    'La presentación no tiene diapositivas': 'The presentation has no slides',
    'LibreOffice no está instalado': 'LibreOffice is not installed',
    'LibreOffice tardó demasiado en convertir el archivo': 'LibreOffice took too long to convert the file',
    'Libro{n}.xlsx': 'Book{n}.xlsx',
    'Los archivos .{fmt} (formato antiguo de Office) necesitan LibreOffice instalado para abrirse aquí. Puedes abrirlo con la aplicación del sistema.': '.{fmt} files (old Office format) need LibreOffice installed to open here. You can open it with the system application.',
    'No se pudo abrir el archivo ({name__}: {e})': 'Could not open the file ({name__}: {e})',
    'No se pudo abrir el documento': 'Could not open the document',
    'No se pudo abrir el libro en el editor': 'Could not open the workbook in the editor',
    'No se pudo guardar: {e}': 'Could not save: {e}',
    'No se pudo leer el documento': 'Could not read the document',
    'Nueva hoja de cálculo': 'New spreadsheet',
    'Operaciones de página no disponibles': 'Page operations not available',
    'Operación no válida': 'Invalid operation',
    'Presentación': 'Presentation',
    'Presentar (F5)': 'Present (F5)',
    'Página anterior': 'Previous page',
    'Página siguiente': 'Next page',
    'Recientes': 'Recent',
    'Resaltar texto': 'Highlight text',
    'Se muestran las primeras {MAX_ROWS} filas': 'Showing the first {MAX_ROWS} rows',
    'Se muestran las primeras {MAX_SLIDES} diapositivas': 'Showing the first {MAX_SLIDES} slides',
    'Seleccionar': 'Select',
    'Solo lectura': 'Read-only',
    'VERDADERO': 'TRUE',
    'Visor de PDF, documentos, hojas de cálculo y presentaciones': 'Viewer for PDFs, documents, spreadsheets and presentations',
    'Vista aproximada del RTF (sin formato). Instala LibreOffice para verlo con su formato.': 'Approximate RTF view (no formatting). Install LibreOffice to see it with its formatting.',
    '«{name}» tiene cambios sin guardar. ¿Cerrar y descartarlos?': '«{name}» has unsaved changes. Close and discard them?',
}

ES = {
}

try:
    from i18n import register_catalog as _register, tr  # noqa: F401
except ImportError:  # navegador sin i18n
    def tr(text, **kw):
        if not kw:
            return text
        try:
            return text.format(**kw)
        except (KeyError, IndexError, ValueError):
            return text
else:
    _register(EN, "en")
    _register(ES, "es")
