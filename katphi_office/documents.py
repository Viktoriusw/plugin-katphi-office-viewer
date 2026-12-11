"""
Documentos de texto → HTML para el visor.

El HTML se GENERA aquí a partir de la estructura del documento, con todo el
texto escapado: nada del archivo llega a la página como marcado. Además la
página tiene una CSP sin scripts en línea.

Modelo: {"kind": "document", "html": str, "warnings": [...], "text_len": int}
"""
from __future__ import annotations

from office_viewer_i18n import tr
import base64
import re
from html import escape

from .safety import check_zip, parse_xml

MAX_IMAGE_BYTES = 8 * 1024 * 1024
MAX_IMAGES_TOTAL = 60 * 1024 * 1024
_IMAGE_TYPES = {"image/png", "image/jpeg", "image/gif", "image/bmp", "image/webp"}
_SAFE_LINK = re.compile(r"^(https?://|mailto:)", re.I)


def _link(href: str, inner: str) -> str:
    if href and _SAFE_LINK.match(href):
        return (f'<a href="{escape(href, quote=True)}" target="_blank" '
                f'rel="noopener noreferrer">{inner}</a>')
    return inner


# ---------------------------------------------------------------- docx

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_A_BLIP = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
_R_EMBED = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"


class _DocxRenderer:

    def __init__(self, doc):
        self.doc = doc
        self.images_bytes = 0
        self.warnings = []

    def image(self, run_el, part) -> str:
        out = []
        for blip in run_el.iter(_A_BLIP):
            rid = blip.get(_R_EMBED)
            if not rid:
                continue
            try:
                img_part = part.related_parts[rid]
            except KeyError:
                continue
            ctype = getattr(img_part, "content_type", "")
            blob = getattr(img_part, "blob", b"")
            if ctype not in _IMAGE_TYPES:
                continue
            if len(blob) > MAX_IMAGE_BYTES or self.images_bytes + len(blob) > MAX_IMAGES_TOTAL:
                if "img" not in self.warnings:
                    self.warnings.append("img")
                continue
            self.images_bytes += len(blob)
            data = base64.b64encode(blob).decode("ascii")
            out.append(f'<img src="data:{ctype};base64,{data}" alt="">')
        return "".join(out)

    def run_html(self, run, part) -> str:
        text = escape(run.text or "").replace("\n", "<br>").replace("\t", "&emsp;")
        el = run._element
        if el.find(f".//{_W}br[@{_W}type='page']") is not None:
            text += '<hr class="page-break">'
        text += self.image(el, part)
        if not text:
            return ""
        styles = []
        try:
            f = run.font
            if f.color is not None and f.color.rgb is not None and str(f.color.rgb) != "000000":
                styles.append(f"color:#{f.color.rgb}")
            if f.size is not None:
                styles.append(f"font-size:{f.size.pt:.1f}pt")
            if f.highlight_color is not None:
                styles.append("background:#fff59d")
        except Exception:
            pass
        if run.bold:
            text = f"<strong>{text}</strong>"
        if run.italic:
            text = f"<em>{text}</em>"
        if run.underline:
            text = f"<u>{text}</u>"
        try:
            if run.font.strike:
                text = f"<s>{text}</s>"
            if run.font.superscript:
                text = f"<sup>{text}</sup>"
            elif run.font.subscript:
                text = f"<sub>{text}</sub>"
        except Exception:
            pass
        if styles:
            text = f'<span style="{";".join(styles)}">{text}</span>'
        return text

    def paragraph_inner(self, p) -> str:
        parts = []
        try:
            items = list(p.iter_inner_content())
        except AttributeError:
            items = list(p.runs)
        for item in items:
            if hasattr(item, "runs") and hasattr(item, "address"):   # Hyperlink
                inner = "".join(self.run_html(r, p.part) for r in item.runs)
                parts.append(_link(item.address or "", inner))
            else:
                parts.append(self.run_html(item, p.part))
        return "".join(parts)

    @staticmethod
    def _list_kind(p):
        """None, 'ul' u 'ol' según la numeración del párrafo."""
        ppr = p._element.pPr
        style = (p.style.name if p.style is not None else "") or ""
        if ppr is not None and ppr.numPr is not None:
            return "ol" if "number" in style.lower() else "ul"
        if style.lower().startswith("list number"):
            return "ol"
        if style.lower().startswith("list"):
            return "ul"
        return None

    def paragraph(self, p) -> tuple:
        """(html, list_kind)"""
        inner = self.paragraph_inner(p) or "&nbsp;"
        style = (p.style.name if p.style is not None else "") or ""
        align = ""
        try:
            if p.alignment is not None:
                a = str(p.alignment).split(".")[-1].split(" ")[0].lower()
                if a in ("center", "right", "justify"):
                    align = f' style="text-align:{a}"'
        except Exception:
            pass
        m = re.match(r"heading (\d)", style.lower())
        if style.lower() == "title":
            return f"<h1 class=\"title\"{align}>{inner}</h1>", None
        if m:
            level = min(int(m.group(1)), 6)
            return f"<h{level}{align}>{inner}</h{level}>", None
        kind = self._list_kind(p)
        if kind:
            return f"<li{align}>{inner}</li>", kind
        cls = ' class="quote"' if "quote" in style.lower() else ""
        return f"<p{cls}{align}>{inner}</p>", None

    def table(self, t, depth=0) -> str:
        if depth > 3:
            return ""
        rows = []
        for row in t.rows:
            cells = []
            seen = set()
            for cell in row.cells:
                if id(cell._tc) in seen:     # celdas combinadas se repiten
                    continue
                seen.add(id(cell._tc))
                span = cell._tc.grid_span if hasattr(cell._tc, "grid_span") else 1
                attr = f' colspan="{span}"' if span and span > 1 else ""
                cells.append(f"<td{attr}>{self.blocks(cell, depth + 1)}</td>")
            rows.append("<tr>" + "".join(cells) + "</tr>")
        return '<table class="doc-table">' + "".join(rows) + "</table>"

    def blocks(self, container, depth=0) -> str:
        from docx.table import Table
        from docx.text.paragraph import Paragraph
        out, open_list = [], None
        for child in container._element.iterchildren():
            tag = child.tag
            if tag == f"{_W}p":
                html_p, kind = self.paragraph(Paragraph(child, container))
                if kind != open_list:
                    if open_list:
                        out.append(f"</{open_list}>")
                    if kind:
                        out.append(f"<{kind}>")
                    open_list = kind
                out.append(html_p)
            elif tag == f"{_W}tbl":
                if open_list:
                    out.append(f"</{open_list}>")
                    open_list = None
                out.append(self.table(Table(child, container), depth))
        if open_list:
            out.append(f"</{open_list}>")
        return "".join(out)


def load_docx(path: str) -> dict:
    check_zip(path).close()
    import docx
    document = docx.Document(path)
    r = _DocxRenderer(document)
    body = r.blocks(document._body)     # w:body (Document._element es w:document)
    header = footer = ""
    try:
        sec = document.sections[0]
        if not sec.header.is_linked_to_previous:
            header = r.blocks(sec.header)
        if not sec.footer.is_linked_to_previous:
            footer = r.blocks(sec.footer)
    except Exception:
        pass
    html_out = ""
    if header.strip():
        html_out += f'<header class="doc-header">{header}</header>'
    html_out += body
    if footer.strip():
        html_out += f'<footer class="doc-footer">{footer}</footer>'
    warnings = []
    if "img" in r.warnings:
        warnings.append(tr("Algunas imágenes muy grandes no se muestran"))
    text_len = sum(len(p.text) for p in document.paragraphs)
    return {"kind": "document", "html": html_out, "warnings": warnings, "text_len": text_len}


# ---------------------------------------------------------------- odt

_ODT = {
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "xlink": "http://www.w3.org/1999/xlink",
}


def _o(prefix, tag):
    return "{%s}%s" % (_ODT[prefix], tag)


def _odt_styles(root) -> dict:
    """Estilos automáticos de texto: nombre → (negrita, cursiva, subrayado)."""
    out = {}
    for st in root.iter(_o("style", "style")):
        tp = st.find(_o("style", "text-properties"))
        if tp is None:
            continue
        out[st.get(_o("style", "name"))] = (
            tp.get(_o("fo", "font-weight")) == "bold",
            tp.get(_o("fo", "font-style")) == "italic",
            tp.get(_o("style", "text-underline-style"), "none") != "none")
    return out


def _odt_inline(el, styles) -> str:
    parts = [escape(el.text or "")]
    for child in el:
        tag = child.tag
        if tag == _o("text", "span"):
            inner = _odt_inline(child, styles)
            b, i, u = styles.get(child.get(_o("text", "style-name")), (False, False, False))
            if b:
                inner = f"<strong>{inner}</strong>"
            if i:
                inner = f"<em>{inner}</em>"
            if u:
                inner = f"<u>{inner}</u>"
            parts.append(inner)
        elif tag == _o("text", "a"):
            parts.append(_link(child.get(_o("xlink", "href"), ""), _odt_inline(child, styles)))
        elif tag == _o("text", "line-break"):
            parts.append("<br>")
        elif tag == _o("text", "tab"):
            parts.append("&emsp;")
        elif tag == _o("text", "s"):
            parts.append("&nbsp;" * min(int(child.get(_o("text", "c"), "1") or 1), 50))
        else:
            parts.append(_odt_inline(child, styles))
        parts.append(escape(child.tail or ""))
    return "".join(parts)


def _odt_blocks(el, styles, depth=0) -> str:
    out = []
    for child in el:
        tag = child.tag
        if tag == _o("text", "h"):
            lvl = min(int(child.get(_o("text", "outline-level"), "1") or 1), 6)
            out.append(f"<h{lvl}>{_odt_inline(child, styles)}</h{lvl}>")
        elif tag == _o("text", "p"):
            out.append(f"<p>{_odt_inline(child, styles) or '&nbsp;'}</p>")
        elif tag == _o("text", "list") and depth < 8:
            items = "".join(f"<li>{_odt_blocks(li, styles, depth + 1)}</li>"
                            for li in child if li.tag == _o("text", "list-item"))
            out.append(f"<ul>{items}</ul>")
        elif tag == _o("table", "table") and depth < 4:
            rows = []
            for row in child.iter(_o("table", "table-row")):
                cells = "".join(f"<td>{_odt_blocks(c, styles, depth + 1)}</td>"
                                for c in row if c.tag == _o("table", "table-cell"))
                rows.append(f"<tr>{cells}</tr>")
            out.append('<table class="doc-table">' + "".join(rows) + "</table>")
        elif tag in (_o("text", "section"), _o("office", "text")):
            out.append(_odt_blocks(child, styles, depth))
    return "".join(out)


def load_odt(path: str) -> dict:
    with check_zip(path) as zf:
        root = parse_xml(zf.read("content.xml"))
    styles = _odt_styles(root)
    body = root.find(_o("office", "body"))
    text = body.find(_o("office", "text")) if body is not None else None
    html_out = _odt_blocks(text, styles) if text is not None else ""
    return {"kind": "document", "html": html_out, "warnings": [],
            "text_len": len(re.sub(r"<[^>]+>", "", html_out))}


# ---------------------------------------------------------------- texto

def _read_text(path: str) -> str:
    from .sheets import _decode_text
    with open(path, "rb") as f:
        return _decode_text(f.read(20 * 1024 * 1024))


def load_txt(path: str) -> dict:
    text = _read_text(path)
    return {"kind": "document", "html": tr("<pre class=\"plain\">{value}</pre>", value=escape(text)),
            "warnings": [], "text_len": len(text)}


def _md_inline(text: str) -> str:
    t = escape(text)
    t = re.sub(r"`([^`]+)`", r"<code>\1</code>", t)
    t = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", t)
    t = re.sub(r"(?<![*\w])\*([^*]+)\*(?!\w)", r"<em>\1</em>", t)

    def link(m):
        label, href = m.group(1), m.group(2).replace("&amp;", "&")
        return _link(href, label)
    return re.sub(r"\[([^\]]+)\]\(([^)\s]+)\)", link, t)


def load_md(path: str) -> dict:
    text = _read_text(path)
    out, para, lst, code = [], [], None, None
    def flush():
        nonlocal para
        if para:
            out.append("<p>" + _md_inline(" ".join(para)) + "</p>")
            para = []
    def close_list():
        nonlocal lst
        if lst:
            out.append(f"</{lst}>")
            lst = None
    for line in text.splitlines():
        if code is not None:
            if line.strip().startswith("```"):
                out.append(tr("<pre><code>") + escape("\n".join(code)) + tr("</code></pre>"))
                code = None
            else:
                code.append(line)
            continue
        if line.strip().startswith("```"):
            flush(); close_list()
            code = []
            continue
        m = re.match(r"^(#{1,6})\s+(.*)", line)
        if m:
            flush(); close_list()
            n = len(m.group(1))
            out.append(f"<h{n}>{_md_inline(m.group(2))}</h{n}>")
            continue
        m = re.match(r"^\s*([-*+]|\d+[.)])\s+(.*)", line)
        if m:
            flush()
            kind = "ol" if m.group(1)[0].isdigit() else "ul"
            if lst != kind:
                close_list()
                out.append(f"<{kind}>")
                lst = kind
            out.append(f"<li>{_md_inline(m.group(2))}</li>")
            continue
        if line.startswith(">"):
            flush(); close_list()
            out.append(f'<p class="quote">{_md_inline(line.lstrip("> "))}</p>')
            continue
        if not line.strip():
            flush(); close_list()
            continue
        if re.match(r"^\s*(-{3,}|\*{3,})\s*$", line):
            flush(); close_list()
            out.append("<hr>")
            continue
        para.append(line.strip())
    if code is not None:
        out.append(tr("<pre><code>") + escape("\n".join(code)) + tr("</code></pre>"))
    flush(); close_list()
    return {"kind": "document", "html": "".join(out), "warnings": [], "text_len": len(text)}


def rtf_to_text(path: str) -> str:
    """Texto aproximado de un RTF (sin LibreOffice)."""
    raw = _read_text(path)
    raw = re.sub(r"\\'([0-9a-fA-F]{2})", lambda m: bytes([int(m.group(1), 16)]).decode("cp1252", "replace"), raw)
    raw = re.sub(r"\\par[d]?\b ?", "\n", raw)
    raw = re.sub(r"\{\\\*[^{}]*\}", "", raw)
    raw = re.sub(r"\\[a-zA-Z]+-?\d* ?", "", raw)
    return re.sub(r"[{}]", "", raw).strip()


def load(path: str, fmt: str) -> dict:
    if fmt in ("docx", "docm"):
        return load_docx(path)
    if fmt == "odt":
        return load_odt(path)
    if fmt == "md":
        return load_md(path)
    if fmt == "txt":
        return load_txt(path)
    if fmt == "rtf":
        text = rtf_to_text(path)
        return {"kind": "document", "html": tr("<pre class=\"plain\">{value}</pre>", value=escape(text)),
                "warnings": [tr("Vista aproximada del RTF (sin formato). Instala LibreOffice "
                             "para verlo con su formato.")], "text_len": len(text)}
    raise ValueError(tr("Formato de documento no soportado: {fmt}", fmt=fmt))
