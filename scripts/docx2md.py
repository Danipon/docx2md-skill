#!/usr/bin/env python3
"""
docx2md — Convert DOCX to Markdown with high fidelity.

Usage:
    python docx2md.py input.docx output.md [options]

Options:
    --images-dir DIR   Folder for extracted images (default: <output_stem>_images/)
    --embed-images     Embed images as base64 data URIs instead of saving files
    --no-images        Skip all images
"""

from __future__ import annotations

import argparse
import base64
import re
import sys
import textwrap
from pathlib import Path
from typing import Optional

try:
    import docx.text.paragraph
    import docx.text.run
    import docx.table
    from docx import Document
    from docx.oxml.ns import qn
except ImportError:
    sys.exit("Missing dependency. Install with:\n  pip install python-docx")


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _local(tag: str) -> str:
    """Strip namespace URI from a qualified tag name."""
    return tag.split('}')[-1] if '}' in tag else tag


def _style_level(style_name: str) -> int:
    """Return 0-based indent level from style names like 'List Bullet 2'."""
    m = re.search(r'(\d+)$', style_name)
    return max(0, int(m.group(1)) - 1) if m else 0


def _rpr_flag(rPr, qname: str) -> bool:
    """Return True if a boolean run-property element is present and not explicitly set to false."""
    el = rPr.find(qn(qname))
    if el is None:
        return False
    val = el.get(qn('w:val'), '1')
    return val not in ('0', 'false')


CODE_FONTS = frozenset({
    'courier new', 'courier', 'consolas', 'lucida console',
    'monaco', 'menlo', 'fixedsys', 'dejavu sans mono', 'source code pro',
})


def _is_code_font(rPr) -> bool:
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        return False
    for attr in (qn('w:ascii'), qn('w:hAnsi'), qn('w:cs')):
        if rFonts.get(attr, '').lower() in CODE_FONTS:
            return True
    return False


def _has_border(para) -> bool:
    """True if the paragraph has a bottom border (used as a horizontal rule)."""
    pPr = para._element.find(qn('w:pPr'))
    if pPr is None:
        return False
    pBdr = pPr.find(qn('w:pBdr'))
    if pBdr is None:
        return False
    return pBdr.find(qn('w:bottom')) is not None


def _escape(text: str) -> str:
    """Escape markdown special characters in plain text runs.

    We deliberately do NOT escape [ and ] because:
    - A bare [ without a following ](url) renders as a literal bracket in
      CommonMark, so escaping is unnecessary.
    - Escaping them produces \\[...\\] which many renderers (Typora, Obsidian,
      VS Code with math) interpret as a LaTeX display-math block, causing
      links and URLs inside headings to render as giant math formulas.
    """
    text = text.replace('\\', '\\\\')
    text = text.replace('`',  '\\`')
    text = text.replace('*',  '\\*')
    text = text.replace('_',  '\\_')
    text = text.replace('#',  '\\#')
    text = text.replace('|',  '\\|')
    return text


def _apply_fmt(text: str, fmt: Optional[tuple]) -> str:
    """Wrap text in markdown inline markers given (bold, italic, strike)."""
    bold, italic, strike = fmt if fmt else (False, False, False)

    if not (bold or italic or strike):
        return _escape(text)

    # Move leading/trailing whitespace outside the markers so CommonMark
    # doesn't reject the delimiter (e.g. `*# *` has a space before `*`).
    inner    = text.strip()
    leading  = text[: len(text) - len(text.lstrip())]
    trailing = text[len(text.rstrip()) :]

    if not inner:
        return _escape(text)   # only whitespace — no markers needed

    inner = _escape(inner)

    if strike:
        inner = f'~~{inner}~~'
    if bold and italic:
        return leading + f'***{inner}***' + trailing
    if bold:
        return leading + f'**{inner}**' + trailing
    if italic:
        return leading + f'*{inner}*' + trailing
    return leading + inner + trailing


CONTENT_TYPE_EXT = {
    'image/jpeg':   'jpg',
    'image/jpg':    'jpg',
    'image/png':    'png',
    'image/gif':    'gif',
    'image/bmp':    'bmp',
    'image/tiff':   'tiff',
    'image/webp':   'webp',
    'image/svg+xml':'svg',
    'image/x-wmf':  'wmf',
    'image/x-emf':  'emf',
    'image/emf':    'emf',
    'image/wmf':    'wmf',
}


def _ext(content_type: str) -> str:
    return CONTENT_TYPE_EXT.get(content_type.lower(),
           content_type.split('/')[-1].split('+')[0])


# ---------------------------------------------------------------------------
# Converter
# ---------------------------------------------------------------------------

class Converter:
    def __init__(
        self,
        docx_path: str,
        images_dir: Optional[Path] = None,
        embed_images: bool = False,
        no_images: bool = False,
    ):
        self.doc = Document(docx_path)
        self.images_dir = images_dir
        self.embed_images = embed_images
        self.no_images = no_images
        self._image_counter = 0
        self._rid_to_src: dict[str, str] = {}
        # (numId, ilvl) -> current count for ordered lists
        self._list_counters: dict[tuple[int, int], int] = {}
        self._prev_numId: Optional[int] = None

    # ------------------------------------------------------------------
    # Top-level conversion
    # ------------------------------------------------------------------

    def convert(self) -> str:
        chunks: list[str] = []
        self._collect(self.doc.element.body, chunks)
        text = '\n'.join(chunks)
        text = re.sub(r'\n{3,}', '\n\n', text)
        return text.strip() + '\n'

    def _collect(self, parent, chunks: list[str]) -> None:
        """Append Markdown lines from direct children of *parent* into *chunks*.

        Handles p, tbl, and sdt (content controls) recursively.
        """
        prev_blank = chunks and chunks[-1].strip() == ''

        for child in parent:
            tag = _local(child.tag)

            if tag == 'p':
                para = docx.text.paragraph.Paragraph(child, self.doc)
                line = self._para(para)
                if line is None:
                    continue
                is_blank = line.strip() == ''
                if is_blank and prev_blank:
                    continue
                chunks.append(line)
                prev_blank = is_blank

            elif tag == 'tbl':
                table = docx.table.Table(child, self.doc)
                if chunks and chunks[-1].strip():
                    chunks.append('')
                chunks.extend(self._table(table))
                chunks.append('')
                prev_blank = True

            elif tag == 'sdt':
                sdt_content = child.find(qn('w:sdtContent'))
                if sdt_content is not None:
                    self._collect(sdt_content, chunks)
                    prev_blank = chunks and chunks[-1].strip() == ''

    # ------------------------------------------------------------------
    # Paragraph dispatch
    # ------------------------------------------------------------------

    def _para(self, para) -> Optional[str]:
        style = para.style.name if para.style else 'Normal'

        # --- Heading ---
        m = re.match(r'[Hh]eading\s+(\d+)', style)
        if m:
            level = min(int(m.group(1)), 6)
            text = self._inline(para)
            if not text.strip():
                return None
            self._reset_list()
            return '#' * level + ' ' + text

        # --- Title / Subtitle ---
        if style.lower() == 'title':
            text = self._inline(para)
            self._reset_list()
            return '# ' + text if text.strip() else None

        if style.lower() == 'subtitle':
            text = self._inline(para)
            self._reset_list()
            return '## ' + text if text.strip() else None

        # --- Numbered / Bullet list via numPr (the canonical OOXML way) ---
        num_info = self._get_numpr(para)
        if num_info:
            num_id, ilvl = num_info
            # Reset lower-level counters when numId changes at level 0
            if num_id != self._prev_numId:
                self._list_counters.clear()
            self._prev_numId = num_id
            text = self._inline(para)
            if not text.strip():
                return None
            indent = '  ' * ilvl
            if self._is_bullet_list(num_id, ilvl):
                return f'{indent}- {text}'
            else:
                self._list_counters[(num_id, ilvl)] = \
                    self._list_counters.get((num_id, ilvl), 0) + 1
                n = self._list_counters[(num_id, ilvl)]
                return f'{indent}{n}. {text}'

        self._reset_list()

        # --- Named list styles (fallback for non-numPr lists) ---
        if re.search(r'[Ll]ist\s*[Bb]ullet', style):
            level = _style_level(style)
            text = self._inline(para)
            return ('  ' * level + '- ' + text) if text.strip() else None

        if re.search(r'[Ll]ist\s*[Nn]umber', style):
            level = _style_level(style)
            text = self._inline(para)
            return ('  ' * level + '1. ' + text) if text.strip() else None

        # --- Preformatted / Code block ---
        if re.search(r'\bcode\b|pre[- ]?formatted|verbatim|monospace', style, re.I):
            return '    ' + para.text

        # --- Block quote ---
        if re.search(r'[Qq]uote|[Bb]lock\s*[Tt]ext|[Ii]ntense\s*[Qq]uote', style):
            text = self._inline(para)
            return ('> ' + text) if text.strip() else '>'

        # --- Horizontal rule ---
        if style.lower() in ('horizontal line', 'horizontal rule') or _has_border(para):
            return '\n---\n'

        # --- Normal / everything else ---
        return self._inline(para)

    # ------------------------------------------------------------------
    # Inline content (runs, hyperlinks, images)
    # ------------------------------------------------------------------

    def _inline(self, para) -> str:
        # Collect raw run segments so we can merge adjacent same-formatted runs
        # before wrapping in markers (avoids **D****UPLICA** artifacts).
        # Non-text items (images, hyperlinks, breaks) act as flush barriers.
        parts: list[str] = []
        pending_text = ''
        pending_fmt: Optional[tuple] = None  # (bold, italic, strike)

        def flush() -> None:
            nonlocal pending_text, pending_fmt
            if pending_text:
                parts.append(_apply_fmt(pending_text, pending_fmt))
            pending_text = ''
            pending_fmt = None

        def add_run(r_el) -> None:
            nonlocal pending_text, pending_fmt
            seg = self._run_segment(r_el, para)
            if seg is None:
                return
            if isinstance(seg, tuple):
                text, fmt = seg
                if fmt == pending_fmt:
                    pending_text += text   # same formatting → merge
                else:
                    flush()
                    pending_text = text
                    pending_fmt = fmt
            else:
                flush()
                parts.append(seg)          # passthrough (image, break, etc.)

        for child in para._element:
            tag = _local(child.tag)
            if tag == 'r':
                add_run(child)
            elif tag == 'hyperlink':
                flush()
                parts.append(self._hyperlink(child, para))
            elif tag == 'ins':
                for r in child.findall('.//' + qn('w:r')):
                    add_run(r)
            elif tag in ('oMath', 'oMathPara'):
                flush()
                parts.append(self._omath_render(child))
            # 'del' (tracked deletion) intentionally skipped

        flush()
        return ''.join(parts)

    def _run_segment(self, r_el, para):
        """Return a (text, fmt_tuple) for text runs, or a plain string for
        non-text runs (images, breaks). Returns None on empty content."""
        # Inline image?
        drawing = r_el.find('.//' + qn('w:drawing'))
        if drawing is not None:
            return self._img_drawing(drawing, para)
        pict = r_el.find('.//' + qn('w:pict'))
        if pict is not None:
            return self._img_pict(pict, para)

        # Line break or tab
        br = r_el.find(qn('w:br'))
        if br is not None:
            return '\n\n---\n\n' if br.get(qn('w:type')) == 'page' else '  \n'
        if r_el.find(qn('w:tab')) is not None and r_el.find(qn('w:t')) is None:
            return '\t'

        # Text
        texts = [el.text or '' for el in r_el.findall(qn('w:t'))]
        text = ''.join(texts)
        if not text:
            return None

        rPr = r_el.find(qn('w:rPr'))
        if rPr is None:
            return (text, (False, False, False))

        if _is_code_font(rPr):
            return '`' + text + '`'   # code runs never merge

        bold   = _rpr_flag(rPr, 'w:b')
        italic = _rpr_flag(rPr, 'w:i')
        strike = _rpr_flag(rPr, 'w:strike')
        return (text, (bold, italic, strike))

    # _run is kept for the few callers outside _inline (none currently, but
    # keeps the interface stable if subclasses override it)
    def _run(self, r_el, para) -> str:
        seg = self._run_segment(r_el, para)
        if seg is None:
            return ''
        if isinstance(seg, tuple):
            text, fmt = seg
            return _apply_fmt(text, fmt)
        return seg

    def _hyperlink(self, el, para) -> str:
        r_id = el.get(qn('r:id'))
        url = ''
        if r_id:
            try:
                url = para.part.rels[r_id].target_ref
            except (KeyError, AttributeError):
                pass

        text_parts: list[str] = []
        for r in el.findall('.//' + qn('w:r')):
            for t in r.findall(qn('w:t')):
                if t.text:
                    text_parts.append(t.text)
        text = ''.join(text_parts)

        if not text:
            return ''
        return f'[{text}]({url})' if url else text

    # ------------------------------------------------------------------
    # OMML (Office Math) renderer
    # ------------------------------------------------------------------

    _M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'

    # Property/control elements that carry no renderable content
    _OMATH_SKIP = frozenset({
        'rPr', 'fPr', 'sPr', 'sSubSupPr', 'dPr', 'naryPr',
        'radPr', 'ctrlPr', 'oMathParaPr', 'argSz', 'argPr', 'groupChrPr',
    })

    def _omath_render(self, el) -> str:
        tag = _local(el.tag)

        if tag in ('oMathPara', 'oMath', 'e', 'num', 'den',
                   'sub', 'sup', 'deg', 'lim', 'limloc'):
            return ''.join(self._omath_render(ch) for ch in el
                           if _local(ch.tag) not in self._OMATH_SKIP)

        if tag == 'r':
            return ''.join(t.text or '' for t in el.findall(f'{{{self._M_NS}}}t'))

        if tag == 'f':
            num_el = el.find(f'{{{self._M_NS}}}num')
            den_el = el.find(f'{{{self._M_NS}}}den')
            num = (self._omath_render(num_el) if num_el is not None else '').strip()
            den = (self._omath_render(den_el) if den_el is not None else '').strip()
            return f'({num}) / ({den})'

        if tag == 'sSub':
            e_el  = el.find(f'{{{self._M_NS}}}e')
            sub_el = el.find(f'{{{self._M_NS}}}sub')
            base = self._omath_render(e_el)  if e_el  is not None else ''
            sub  = self._omath_render(sub_el) if sub_el is not None else ''
            return f'{base}_{sub}'

        if tag == 'sSup':
            e_el  = el.find(f'{{{self._M_NS}}}e')
            sup_el = el.find(f'{{{self._M_NS}}}sup')
            base = self._omath_render(e_el)  if e_el  is not None else ''
            sup  = self._omath_render(sup_el) if sup_el is not None else ''
            return f'{base}^{sup}'

        if tag == 'sSubSup':
            e_el   = el.find(f'{{{self._M_NS}}}e')
            sub_el = el.find(f'{{{self._M_NS}}}sub')
            sup_el = el.find(f'{{{self._M_NS}}}sup')
            base = self._omath_render(e_el)   if e_el   is not None else ''
            sub  = self._omath_render(sub_el) if sub_el is not None else ''
            sup  = self._omath_render(sup_el) if sup_el is not None else ''
            return f'{base}_{sub}^{sup}'

        if tag == 'd':
            dPr = el.find(f'{{{self._M_NS}}}dPr')
            beg = end = ''
            if dPr is not None:
                b = dPr.find(f'{{{self._M_NS}}}begChr')
                e = dPr.find(f'{{{self._M_NS}}}endChr')
                beg = b.get(f'{{{self._M_NS}}}val', '(') if b is not None else '('
                end = e.get(f'{{{self._M_NS}}}val', ')') if e is not None else ')'
            else:
                beg, end = '(', ')'
            inner = ''.join(self._omath_render(ch) for ch in el
                            if _local(ch.tag) == 'e')
            return f'{beg}{inner}{end}'

        if tag == 'rad':
            deg_el = el.find(f'{{{self._M_NS}}}deg')
            e_el   = el.find(f'{{{self._M_NS}}}e')
            base = self._omath_render(e_el)   if e_el   is not None else ''
            deg  = self._omath_render(deg_el) if deg_el is not None else ''
            return f'{deg.strip()}√({base})' if deg.strip() else f'√({base})'

        if tag == 'nary':
            nPr = el.find(f'{{{self._M_NS}}}naryPr')
            chr_el = nPr.find(f'{{{self._M_NS}}}chr') if nPr is not None else None
            op = chr_el.get(f'{{{self._M_NS}}}val', '∑') if chr_el is not None else '∑'
            sub_el = el.find(f'{{{self._M_NS}}}sub')
            sup_el = el.find(f'{{{self._M_NS}}}sup')
            e_el   = el.find(f'{{{self._M_NS}}}e')
            sub  = self._omath_render(sub_el) if sub_el is not None else ''
            sup  = self._omath_render(sup_el) if sup_el is not None else ''
            base = self._omath_render(e_el)   if e_el   is not None else ''
            result = op
            if sub.strip(): result += f'_{sub}'
            if sup.strip(): result += f'^{sup}'
            return result + base

        if tag in self._OMATH_SKIP:
            return ''

        # Unknown element — recurse into children
        return ''.join(self._omath_render(ch) for ch in el
                       if _local(ch.tag) not in self._OMATH_SKIP)

    # ------------------------------------------------------------------
    # Image extraction
    # ------------------------------------------------------------------

    # wp namespace URI for extent element
    _WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'

    def _drawing_width_px(self, drawing_el) -> Optional[int]:
        """Return display width in pixels from wp:extent, or None if absent."""
        for container in ('inline', 'anchor'):
            extent = drawing_el.find(
                f'{{{self._WP_NS}}}{container}/{{{self._WP_NS}}}extent'
            )
            if extent is not None:
                cx = extent.get('cx')
                if cx:
                    return round(int(cx) / 914400 * 96)
        return None

    _WPC_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas'
    _WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
    _A_NS   = 'http://schemas.openxmlformats.org/drawingml/2006/main'

    def _img_drawing(self, drawing_el, para) -> str:
        # Regular raster image — also catches SmartArt/Chart fallback PNGs
        # that Word bakes into mc:Fallback as an a:blip.
        blip = drawing_el.find('.//' + qn('a:blip'))
        if blip is not None:
            embed = blip.get(qn('r:embed'))
            if embed:
                alt = ''
                nvPicPr = drawing_el.find('.//' + qn('pic:nvPicPr'))
                if nvPicPr is not None:
                    cNvPr = nvPicPr.find(qn('pic:cNvPr'))
                    if cNvPr is not None:
                        alt = cNvPr.get('descr') or cNvPr.get('name') or ''
                width_px = self._drawing_width_px(drawing_el)
                return self._emit_image(embed, alt, para, width_px=width_px)

        # Drawing canvas (WPC) — floating shapes with no raster fallback.
        # Extract text box labels in left-to-right reading order.
        wpc = drawing_el.find(f'.//{{{self._WPC_NS}}}wpc')
        if wpc is not None:
            return self._wpc_placeholder(wpc)

        return ''

    def _wpc_placeholder(self, wpc_el) -> str:
        """Render a WPC drawing canvas as a labelled diagram placeholder."""
        W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

        shapes: list[tuple[int, str]] = []
        for wsp in wpc_el.findall(f'.//{{{self._WPS_NS}}}wsp'):
            txbx = wsp.find(f'.//{{{self._WPS_NS}}}txbx')
            if txbx is None:
                continue  # connector, not a text box

            # Sort by horizontal position so we follow reading order.
            x = 0
            xfrm = wsp.find(f'.//{{{self._A_NS}}}xfrm')
            if xfrm is not None:
                off = xfrm.find(f'{{{self._A_NS}}}off')
                if off is not None:
                    try:
                        x = int(off.get('x', 0))
                    except (ValueError, TypeError):
                        pass

            lines = [
                ''.join(t.text or '' for t in p.findall(f'.//{{{W}}}t')).strip()
                for p in txbx.findall(f'.//{{{W}}}p')
            ]
            label = ' / '.join(ln for ln in lines if ln)
            if label:
                shapes.append((x, label))

        shapes.sort(key=lambda s: s[0])
        labels = [label for _, label in shapes]
        if not labels:
            return ''
        return '\n> **[Diagram]** ' + ' → '.join(labels) + '\n'

    def _img_pict(self, pict_el, para) -> str:
        imagedata = pict_el.find('.//' + qn('v:imagedata'))
        if imagedata is None:
            return ''
        r_id = imagedata.get(qn('r:id'))
        if not r_id:
            return ''
        # VML shape size lives in the style attribute of the parent v:shape
        width_px: Optional[int] = None
        shape = pict_el if pict_el.tag.endswith('}shape') else pict_el.find('.//' + qn('v:shape'))
        if shape is None:
            shape = pict_el.getparent()
        if shape is not None:
            style = shape.get('style', '')
            m = re.search(r'width\s*:\s*([\d.]+)\s*(pt|px|in|cm)', style)
            if m:
                val, unit = float(m.group(1)), m.group(2)
                if unit == 'pt':
                    width_px = round(val * 96 / 72)
                elif unit == 'px':
                    width_px = round(val)
                elif unit == 'in':
                    width_px = round(val * 96)
                elif unit == 'cm':
                    width_px = round(val * 96 / 2.54)
        return self._emit_image(r_id, '', para, width_px=width_px)

    def _emit_image(self, r_id: str, alt: str, para, width_px: Optional[int] = None) -> str:
        if self.no_images:
            return ''

        if r_id in self._rid_to_src:
            src = self._rid_to_src[r_id]
            return '\n' + self._img_tag(alt, src, width_px) + '\n'

        try:
            image_part = para.part.rels[r_id].target_part
            blob = image_part.blob
            ct = image_part.content_type
        except (KeyError, AttributeError):
            return ''

        self._image_counter += 1
        filename = f'image_{self._image_counter:03d}.{_ext(ct)}'

        if self.embed_images:
            b64 = base64.b64encode(blob).decode('ascii')
            src = f'data:{ct};base64,{b64}'
        elif self.images_dir:
            (self.images_dir / filename).write_bytes(blob)
            src = self.images_dir.name + '/' + filename
        else:
            src = filename

        self._rid_to_src[r_id] = src
        if not alt:
            alt = filename
        return '\n' + self._img_tag(alt, src, width_px) + '\n'

    def _img_tag(self, alt: str, src: str, width_px: Optional[int]) -> str:
        if width_px:
            alt_safe = alt.replace('"', '&quot;')
            return f'<img src="{src}" alt="{alt_safe}" width="{width_px}">'
        return f'![{alt}]({src})'

    # ------------------------------------------------------------------
    # Table conversion
    # ------------------------------------------------------------------

    def _table(self, table) -> list[str]:
        rows: list[list[str]] = []
        for row in table.rows:
            seen: set[int] = set()
            cells: list[str] = []
            for cell in row.cells:
                if id(cell) in seen:
                    continue  # skip merged-cell repetitions
                seen.add(id(cell))
                cell_text = ' '.join(
                    self._inline(p).strip()
                    for p in cell.paragraphs
                ).strip()
                cell_text = cell_text.replace('|', r'\|').replace('\n', ' ')
                cells.append(cell_text)
            rows.append(cells)

        if not rows:
            return []

        col_n = max(len(r) for r in rows)
        for r in rows:
            r += [''] * (col_n - len(r))

        lines: list[str] = []
        for i, row in enumerate(rows):
            lines.append('| ' + ' | '.join(row) + ' |')
            if i == 0:
                lines.append('| ' + ' | '.join(['---'] * col_n) + ' |')
        return lines

    # ------------------------------------------------------------------
    # Numbering helpers
    # ------------------------------------------------------------------

    def _get_numpr(self, para) -> Optional[tuple[int, int]]:
        pPr = para._element.find(qn('w:pPr'))
        if pPr is None:
            return None
        numPr = pPr.find(qn('w:numPr'))
        if numPr is None:
            return None
        numId_el = numPr.find(qn('w:numId'))
        if numId_el is None:
            return None
        num_id = int(numId_el.get(qn('w:val'), 0))
        if num_id == 0:
            return None
        ilvl_el = numPr.find(qn('w:ilvl'))
        ilvl = int(ilvl_el.get(qn('w:val'), 0)) if ilvl_el is not None else 0
        return (num_id, ilvl)

    def _is_bullet_list(self, num_id: int, ilvl: int) -> bool:
        """Return True if this list level uses bullet (non-ordered) formatting."""
        try:
            numbering_el = self.doc.part.numbering_part.numbering_definitions._element
        except AttributeError:
            return True

        abstract_id: Optional[int] = None
        for num in numbering_el.findall(qn('w:num')):
            if int(num.get(qn('w:numId'))) == num_id:
                a = num.find(qn('w:abstractNumId'))
                if a is not None:
                    abstract_id = int(a.get(qn('w:val')))
                break

        if abstract_id is None:
            return True

        for abstract in numbering_el.findall(qn('w:abstractNum')):
            if int(abstract.get(qn('w:abstractNumId'))) == abstract_id:
                for lvl in abstract.findall(qn('w:lvl')):
                    if int(lvl.get(qn('w:ilvl'))) == ilvl:
                        fmt = lvl.find(qn('w:numFmt'))
                        if fmt is not None:
                            return fmt.get(qn('w:val')) == 'bullet'

        return True

    def _reset_list(self) -> None:
        self._list_counters.clear()
        self._prev_numId = None


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main() -> None:
    ap = argparse.ArgumentParser(
        prog='docx2md',
        description='Convert a DOCX file to Markdown.',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=textwrap.dedent("""\
            examples:
              docx2md.py report.docx report.md
              docx2md.py report.docx report.md --images-dir ./assets
              docx2md.py report.docx report.md --embed-images
              docx2md.py report.docx report.md --no-images
        """),
    )
    ap.add_argument('input',  help='Input .docx file')
    ap.add_argument('output', help='Output .md file')
    ap.add_argument('--images-dir', metavar='DIR',
                    help='Directory to save extracted images '
                         '(default: <output_stem>_images/)')
    ap.add_argument('--embed-images', action='store_true',
                    help='Embed images as base64 data URIs (no external files)')
    ap.add_argument('--no-images', action='store_true',
                    help='Omit all images from output')
    args = ap.parse_args()

    inp = Path(args.input)
    out = Path(args.output)

    if not inp.exists():
        sys.exit(f'Error: file not found: {inp}')
    if inp.suffix.lower() != '.docx':
        print(f'Warning: {inp.name} does not have a .docx extension', file=sys.stderr)

    images_dir: Optional[Path] = None
    if not args.no_images and not args.embed_images:
        images_dir = (
            Path(args.images_dir) if args.images_dir
            else out.parent / (out.stem + '_images')
        )
        images_dir.mkdir(parents=True, exist_ok=True)

    conv = Converter(
        str(inp),
        images_dir=images_dir,
        embed_images=args.embed_images,
        no_images=args.no_images,
    )
    markdown = conv.convert()
    out.write_text(markdown, encoding='utf-8')

    print(f'{inp} -> {out}')
    n = conv._image_counter
    if n:
        if args.embed_images:
            print(f'  {n} image(s) embedded as base64')
        elif images_dir:
            print(f'  {n} image(s) saved to {images_dir}')
        if images_dir and images_dir.exists() and not any(images_dir.iterdir()):
            images_dir.rmdir()  # clean up empty images folder


if __name__ == '__main__':
    main()
