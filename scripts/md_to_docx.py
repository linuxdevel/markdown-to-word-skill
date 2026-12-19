#!/usr/bin/env python3
"""
md_to_docx.py

Convert Markdown files into a professional Microsoft Word .docx document.

Dependencies:
    pip install -r requirements.txt
    Optional: LibreOffice (soffice) for precomputed page numbers and --pdf.

Usage:
    python scripts/md_to_docx.py input.md --output output.docx
    python scripts/md_to_docx.py a.md b.md --output combined.docx --toc
    python scripts/md_to_docx.py input.md --output output.docx --pdf
"""

from __future__ import annotations

import argparse
import json
import os
import re
import hashlib
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from collections.abc import Iterable
from urllib.parse import unquote

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.image.image import Image
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Inches, Mm, Pt, RGBColor

# (name, pattern). A pattern with a 'value' group is skipped when the value is an
# obvious reference (environment variable, template placeholder) rather than a secret.
SECRET_PATTERNS = [
    ('private-key', re.compile(r"-----BEGIN [A-Z0-9 ]*PRIVATE KEY")),
    ('credential-assignment', re.compile(
        r"(?i)(api[_-]?key|access[_-]?token|secret|password)[\"']?\s*[:=]\s*['\"]?(?P<value>[^\s'\"]{8,})")),
    ('bearer-token', re.compile(r"(?i)\bbearer\s+[a-z0-9._\-]{16,}")),
    ('url-credentials', re.compile(r"(?i)\b[a-z][a-z0-9+.\-]*://[^/\s:@]+:(?P<value>[^@\s/]+)@")),
    ('github-token', re.compile(r"\b(?:gh[pousr]_[A-Za-z0-9]{36,}|github_pat_[A-Za-z0-9_]{22,})")),
    ('aws-access-key', re.compile(r"\b(?:AKIA|ASIA)[0-9A-Z]{16}\b")),
    ('slack-token', re.compile(r"\bxox[abposr]-[A-Za-z0-9-]{10,}")),
    ('google-api-key', re.compile(r"\bAIza[0-9A-Za-z_\-]{35}\b")),
]
SECRET_PATTERN_NAMES = [name for name, _ in SECRET_PATTERNS]

_REFERENCE_RE = re.compile(
    r"^(?:os\.environ|os\.getenv|getenv\(|process\.env|System\.getenv|ENV\[|"
    r"\$\{|\$\(|\$[A-Za-z_]|%\(|\{\{|<[^>]*>)"
)


def find_possible_secrets(text: str, allowed: Iterable[str] = ()) -> list[tuple[int, str]]:
    """Return (line number, pattern name) for every line that looks like it holds a secret."""
    allowed = set(allowed)
    hits = []
    for lineno, line in enumerate(text.splitlines(), 1):
        for name, pattern in SECRET_PATTERNS:
            if name in allowed:
                continue
            for match in pattern.finditer(line):
                value = match.groupdict().get('value')
                if value and _REFERENCE_RE.match(value):
                    continue
                hits.append((lineno, name))
                break
    return hits


def contains_possible_secret(text: str) -> list[str]:
    """Names of the secret patterns found in text (kept for backwards compatibility)."""
    return sorted({name for _, name in find_possible_secrets(text)})


def warn(message: str):
    print(f'warning: {message}', file=sys.stderr)


def set_cell_shading(cell, fill: str):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), fill)
    tc_pr.append(shd)


def set_table_borders(table):
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        tag = OxmlElement(f'w:{edge}')
        tag.set(qn('w:val'), 'single')
        tag.set(qn('w:sz'), '4')
        tag.set(qn('w:space'), '0')
        tag.set(qn('w:color'), 'D9E2EC')
        borders.append(tag)
    tbl_pr.append(borders)


def heading_slug(text: str) -> str:
    """GitHub-style anchor for a heading: lowercase, punctuation dropped, spaces to '-'."""
    return re.sub(r"[^\w\- ]", '', text.strip().lower()).replace(' ', '-')


def bookmark_name(slug: str) -> str:
    """Word bookmark name for a heading anchor (hidden, letters/digits/'_', max 40 chars)."""
    name = '_md_' + re.sub(r'[^A-Za-z0-9_]', '_', slug)
    if len(name) > 40:
        name = name[:31] + '_' + hashlib.sha1(slug.encode('utf-8')).hexdigest()[:8]
    return name


def _doc_state(part) -> dict:
    state = getattr(part, '_md_to_docx_state', None)
    if state is None:
        state = {'slugs': {}, 'next_bookmark_id': 1}
        part._md_to_docx_state = state
    return state


def add_heading_bookmark(paragraph):
    """Bookmark a heading so '[text](#heading-slug)' links resolve inside Word."""
    state = _doc_state(paragraph.part)
    slug = heading_slug(paragraph.text)
    count = state['slugs'].get(slug, 0)
    state['slugs'][slug] = count + 1
    if count:
        slug = f'{slug}-{count}'
    bookmark_id = str(state['next_bookmark_id'])
    state['next_bookmark_id'] += 1
    start = OxmlElement('w:bookmarkStart')
    start.set(qn('w:id'), bookmark_id)
    start.set(qn('w:name'), bookmark_name(slug))
    end = OxmlElement('w:bookmarkEnd')
    end.set(qn('w:id'), bookmark_id)
    p = paragraph._p
    p.insert(1 if p.pPr is not None else 0, start)
    p.append(end)


def add_hyperlink(paragraph, text, url):
    hyperlink = OxmlElement('w:hyperlink')
    if url.startswith('#'):
        # In-document link: point at the heading bookmark instead of an external URL.
        hyperlink.set(qn('w:anchor'), bookmark_name(unquote(url[1:]).lower()))
    else:
        r_id = paragraph.part.relate_to(
            url, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', is_external=True)
        hyperlink.set(qn('r:id'), r_id)
    new_run = OxmlElement('w:r')
    r_pr = OxmlElement('w:rPr')
    color = OxmlElement('w:color')
    color.set(qn('w:val'), '0563C1')
    underline = OxmlElement('w:u')
    underline.set(qn('w:val'), 'single')
    r_pr.append(color)
    r_pr.append(underline)
    new_run.append(r_pr)
    text_el = OxmlElement('w:t')
    text_el.text = text
    new_run.append(text_el)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


_UNESCAPE_RE = re.compile(r"\\([#*_`~\[\]<>|\\.])")


def _unescape(s: str) -> str:
    # Undo pandoc/GFM backslash escaping so it does not show up literally in Word.
    return _UNESCAPE_RE.sub(r"\1", s)


# Ordered inline handling: inline code, bold, images, then links.
# Italic single-'*' is intentionally NOT parsed to avoid mangling globs (*.md);
# underscores are left untouched so VLAN names like HS_Prod_HSMGW survive intact.
# Image/link matches stop at '(' - the destination is parsed by parse_link_destination.
_INLINE_RE = re.compile(
    r"(?P<code>`[^`]+`)"
    r"|(?P<bold>\*\*.+?\*\*)"
    r"|(?P<image>!\[(?P<alt>[^\]]*)\]\()"
    r"|(?P<link>\[(?P<label>[^\]]+)\]\()"
)
_SCHEME_RE = re.compile(r'^(?:[a-z][a-z0-9+.\-]*:|//)', re.I)


def parse_link_destination(text: str, start: int) -> tuple[str, int] | None:
    """Parse '<dest> "title")' starting just after '('.

    Allows balanced parentheses in the destination and an optional quoted or
    parenthesised title. Returns (destination, index after ')') or None.
    """
    n, i = len(text), start
    while i < n and text[i] in ' \t':
        i += 1
    if i < n and text[i] == '<':
        close = text.find('>', i + 1)
        if close == -1:
            return None
        dest, i = text[i + 1:close], close + 1
    else:
        depth, j = 0, i
        while j < n:
            c = text[j]
            if c == '\\' and j + 1 < n:
                j += 2
                continue
            if c == '(':
                depth += 1
            elif c == ')':
                if depth == 0:
                    break
                depth -= 1
            elif c in ' \t':
                break
            j += 1
        dest, i = text[i:j], j
    while i < n and text[i] in ' \t':
        i += 1
    if i < n and text[i] in '"\'(':
        close = text.find(')' if text[i] == '(' else text[i], i + 1)
        if close == -1:
            return None
        i = close + 1
        while i < n and text[i] in ' \t':
            i += 1
    if i < n and text[i] == ')':
        return _unescape(dest), i + 1
    return None


def _emit_run(paragraph, text: str, bold: bool):
    run = paragraph.add_run(_unescape(text))
    if bold:
        run.bold = True
    return run


def _image_placeholder(paragraph, alt: str, target: str, reason: str, source: Path | None):
    where = f'{source}: ' if source else ''
    warn(f'{where}image not embedded ({reason}): {target}')
    run = paragraph.add_run(f'[Image not embedded: {alt or target} ({reason})]')
    run.italic = True


def add_image(paragraph, alt: str, target: str, source: Path | None):
    """Embed a local image, scaled to fit the page; anything else gets a visible placeholder.

    Only files inside the Markdown file's folder are embedded, so a document cannot pull
    arbitrary local files (e.g. ../../.ssh/id_rsa) into a .docx that will be shared.
    """
    if not target or _SCHEME_RE.match(target):
        _image_placeholder(paragraph, alt, target, 'remote images are not downloaded', source)
        return
    base = (source.parent if source else Path.cwd()).resolve()
    path = (base / unquote(target)).resolve()
    if not path.is_relative_to(base):
        _image_placeholder(paragraph, alt, target, "outside the Markdown file's folder", source)
        return
    if not path.is_file():
        _image_placeholder(paragraph, alt, target, 'file not found', source)
        return
    try:
        image = Image.from_file(str(path))
    except Exception:
        _image_placeholder(paragraph, alt, target, 'unsupported image format', source)
        return
    section = paragraph.part.document.sections[-1]
    max_width = section.page_width - section.left_margin - section.right_margin
    max_height = section.page_height - section.top_margin - section.bottom_margin - Pt(24)
    scale = min(max_width / image.width, max_height / image.height, 1)
    run = paragraph.add_run()
    run.add_picture(str(path), width=int(image.width * scale), height=int(image.height * scale))
    for doc_pr in run._r.xpath('.//wp:docPr'):
        doc_pr.set('descr', alt)


def add_inline_markdown(paragraph, text: str, bold: bool = False, source: Path | None = None):
    # Handles inline code, **bold**, images and [text](url) links; unescapes the rest.
    pos = search = 0
    while True:
        match = _INLINE_RE.search(text, search)
        if match is None:
            break
        end = match.end()
        if match.group('image') is not None or match.group('link') is not None:
            parsed = parse_link_destination(text, match.end())
            if parsed is None:  # '[x](' without a valid destination is just text
                search = match.start() + 1
                continue
            dest, end = parsed
        if match.start() > pos:
            _emit_run(paragraph, text[pos:match.start()], bold)
        if match.group('code') is not None:
            run = paragraph.add_run(match.group('code')[1:-1])
            run.font.name = 'Consolas'
            if not paragraph.style.name.startswith(('Heading', 'Title')):
                run.font.size = Pt(9)  # headings keep their own size for inline code
            if bold:
                run.bold = True
        elif match.group('bold') is not None:
            add_inline_markdown(paragraph, match.group('bold')[2:-2], bold=True, source=source)
        elif match.group('image') is not None:
            add_image(paragraph, _unescape(match.group('alt')), dest, source)
        elif dest:
            add_hyperlink(paragraph, _unescape(match.group('label')), dest)
        else:
            _emit_run(paragraph, match.group('label'), bold)
        pos = search = end
    if pos < len(text):
        _emit_run(paragraph, text[pos:], bold)


def configure_styles(doc: Document):
    styles = doc.styles
    normal = styles['Normal']
    normal.font.name = 'Aptos'
    normal.font.size = Pt(10.5)

    for name, size, color in [
        ('Title', 24, '1F4E79'),
        ('Heading 1', 18, '1F4E79'),
        ('Heading 2', 14, '2F5597'),
        ('Heading 3', 12, '365F91'),
        ('Heading 4', 11, '404040'),
    ]:
        style = styles[name]
        style.font.name = 'Aptos Display' if name in ('Title', 'Heading 1') else 'Aptos'
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string(color)
        style.font.bold = True

    if 'Code Block' not in styles:
        code = styles.add_style('Code Block', WD_STYLE_TYPE.PARAGRAPH)
        code.font.name = 'Consolas'
        code.font.size = Pt(9)
        code.paragraph_format.left_indent = Inches(0.25)
        code.paragraph_format.space_before = Pt(4)
        code.paragraph_format.space_after = Pt(4)

    if 'Quote' in styles:
        quote = styles['Quote']
        quote.font.italic = True
        quote.font.color.rgb = RGBColor(80, 80, 80)

    if 'Footer' in styles:
        # The template's tab stops are for Letter with 1" margins; add_footer sets real ones.
        styles['Footer'].paragraph_format.tab_stops.clear_all()


# --- Document layout: language, front page, footer, table of contents ----------------

LANGUAGES = {
    'en': {'tag': 'en-US', 'page': 'Page {page} of {total}', 'toc': 'Table of Contents',
           'author': 'Author', 'version': 'Version', 'classification': 'Classification', 'date': 'Date'},
    'nb': {'tag': 'nb-NO', 'page': 'Side {page} av {total}', 'toc': 'Innholdsfortegnelse',
           'author': 'Forfatter', 'version': 'Versjon', 'classification': 'Klassifisering', 'date': 'Dato'},
    'sv': {'tag': 'sv-SE', 'page': 'Sida {page} av {total}', 'toc': 'Innehållsförteckning',
           'author': 'Författare', 'version': 'Version', 'classification': 'Klassificering', 'date': 'Datum'},
    'da': {'tag': 'da-DK', 'page': 'Side {page} af {total}', 'toc': 'Indholdsfortegnelse',
           'author': 'Forfatter', 'version': 'Version', 'classification': 'Klassifikation', 'date': 'Dato'},
    'de': {'tag': 'de-DE', 'page': 'Seite {page} von {total}', 'toc': 'Inhaltsverzeichnis',
           'author': 'Autor', 'version': 'Version', 'classification': 'Klassifizierung', 'date': 'Datum'},
    'fr': {'tag': 'fr-FR', 'page': 'Page {page} sur {total}', 'toc': 'Table des matières',
           'author': 'Auteur', 'version': 'Version', 'classification': 'Classification', 'date': 'Date'},
    'es': {'tag': 'es-ES', 'page': 'Página {page} de {total}', 'toc': 'Índice',
           'author': 'Autor', 'version': 'Versión', 'classification': 'Clasificación', 'date': 'Fecha'},
    'nl': {'tag': 'nl-NL', 'page': 'Pagina {page} van {total}', 'toc': 'Inhoudsopgave',
           'author': 'Auteur', 'version': 'Versie', 'classification': 'Classificatie', 'date': 'Datum'},
    'fi': {'tag': 'fi-FI', 'page': 'Sivu {page}/{total}', 'toc': 'Sisällysluettelo',
           'author': 'Tekijä', 'version': 'Versio', 'classification': 'Luokitus', 'date': 'Päivämäärä'},
    'it': {'tag': 'it-IT', 'page': 'Pagina {page} di {total}', 'toc': 'Sommario',
           'author': 'Autore', 'version': 'Versione', 'classification': 'Classificazione', 'date': 'Data'},
    'pt': {'tag': 'pt-PT', 'page': 'Página {page} de {total}', 'toc': 'Índice',
           'author': 'Autor', 'version': 'Versão', 'classification': 'Classificação', 'date': 'Data'},
}
LANGUAGE_ALIASES = {'no': 'nb'}
PAPER_SIZES = {'a4': (Mm(210), Mm(297)), 'letter': (Inches(8.5), Inches(11))}
TOC_INSTRUCTION = r'TOC \o "1-3" \h \z \u'


def resolve_language(code: str | None) -> dict:
    """Localised strings for a language code such as 'en', 'nb', 'nb-NO' or 'de_AT'."""
    code = (code or 'en').replace('_', '-')
    base, _, region = code.partition('-')
    base = LANGUAGE_ALIASES.get(base.lower(), base.lower())
    if base not in LANGUAGES:
        raise SystemExit(f'Unsupported --language {code!r}. Supported: {", ".join(sorted(LANGUAGES))}.')
    strings = dict(LANGUAGES[base])
    if region:
        strings['tag'] = f'{base}-{region.upper()}'
    return strings


def set_language(doc: Document, tag: str):
    """Proofing language for the whole document (document defaults, Normal style, theme fonts)."""
    for rpr in [*doc.styles.element.xpath('./w:docDefaults/w:rPrDefault/w:rPr'),
                doc.styles['Normal'].element.get_or_add_rPr()]:
        for old in rpr.findall(qn('w:lang')):
            rpr.remove(old)
        lang = OxmlElement('w:lang')
        lang.set(qn('w:val'), tag)
        rpr.insert_element_before(lang, 'w:eastAsianLayout', 'w:specVanish', 'w:oMath')
    theme = doc.settings.element.find(qn('w:themeFontLang'))
    if theme is not None:
        theme.set(qn('w:val'), tag)


def text_width(section) -> int:
    return section.page_width - section.left_margin - section.right_margin


def _run(text: str | None = None, child: str | None = None):
    run = OxmlElement('w:r')
    if child:
        run.append(OxmlElement(child))
    if text is not None:
        t = OxmlElement('w:t')
        t.set(qn('xml:space'), 'preserve')
        t.text = text
        run.append(t)
    return run


def _field_char(kind: str):
    run = OxmlElement('w:r')
    char = OxmlElement('w:fldChar')
    char.set(qn('w:fldCharType'), kind)
    run.append(char)
    return run


def _instruction(text: str):
    run = OxmlElement('w:r')
    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = text
    run.append(instr)
    return run


def add_simple_field(paragraph, instruction: str, result: str):
    """Append a field (e.g. PAGE); returns the <w:t> holding its displayed result."""
    field = OxmlElement('w:fldSimple')
    field.set(qn('w:instr'), f' {instruction} ')
    run = _run(result)
    field.append(run)
    paragraph._p.append(field)
    return run.find(qn('w:t'))


def add_front_page(doc: Document, title: str, details: list[tuple[str, str]]):
    """Title page in its own section, so it carries no footer; returns the body section."""
    title_paragraph = doc.add_paragraph(style='Title')
    title_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_paragraph.paragraph_format.space_before = Inches(2.5)
    title_paragraph.paragraph_format.space_after = Pt(36)
    title_paragraph.add_run(title)
    for label, value in details:
        line = doc.add_paragraph()
        line.alignment = WD_ALIGN_PARAGRAPH.CENTER
        line.add_run(f'{label}: ').bold = True
        line.add_run(value)
    return doc.add_section(WD_SECTION.NEW_PAGE)


def restart_page_numbering(section, start: int = 1):
    sect_pr = section._sectPr
    for old in sect_pr.findall(qn('w:pgNumType')):
        sect_pr.remove(old)
    numbering = OxmlElement('w:pgNumType')
    numbering.set(qn('w:start'), str(start))
    sect_pr.insert_element_before(numbering, 'w:cols', 'w:formProt', 'w:vAlign', 'w:noEndnote', 'w:titlePg',
                                  'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid', 'w:printerSettings',
                                  'w:sectPrChange')


def add_footer(section, name: str, classification: str | None, strings: dict):
    """Footer: classification left, document name centred, 'Page X of Y' right.

    Y is SECTIONPAGES - the pages of the body section - so a front page is not counted and
    the last page reads 'Page Y of Y'. Returns the <w:t> of Y's displayed (cached) value.
    """
    footer = section.footer
    footer.is_linked_to_previous = False
    paragraph = footer.paragraphs[0]
    width = text_width(section)
    paragraph.paragraph_format.tab_stops.add_tab_stop(Emu(width // 2), WD_TAB_ALIGNMENT.CENTER)
    paragraph.paragraph_format.tab_stops.add_tab_stop(Emu(width), WD_TAB_ALIGNMENT.RIGHT)
    if classification:
        paragraph.add_run(classification)
    paragraph.add_run(f'\t{name}\t')
    total = None
    for part in re.split(r'(\{page\}|\{total\})', strings['page']):
        if part == '{page}':
            add_simple_field(paragraph, 'PAGE', '1')
        elif part == '{total}':
            total = add_simple_field(paragraph, 'SECTIONPAGES', '1')
        elif part:
            paragraph.add_run(part)
    return total


def configure_toc_styles(doc: Document, width: int):
    """Word's built-in 'toc 1'-'toc 3' styles: indented entries, dotted leader to a right tab."""
    for level in (1, 2, 3):
        name = f'toc {level}'
        if name in doc.styles:
            style = doc.styles[name]
        else:
            style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            style.base_style = doc.styles['Normal']
        fmt = style.paragraph_format
        fmt.left_indent = Inches(0.25 * (level - 1))
        fmt.space_after = Pt(3)
        fmt.tab_stops.clear_all()
        fmt.tab_stops.add_tab_stop(Emu(width), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        style.font.bold = level == 1


def add_toc(doc: Document, title: str):
    """TOC title plus the paragraph that will close the TOC field; fill_toc adds the entries."""
    doc.add_paragraph(title, style='TOC Heading')  # outline level 9: never lists itself
    return doc.add_paragraph()


def fill_toc(doc: Document, anchor) -> list:
    """Write the TOC field's result from the document's level 1-3 headings.

    Each entry links to its heading bookmark and carries a PAGEREF field, so Word can
    recompute the numbers. Returns [(bookmark name, <w:t> of its page number)].
    """
    entries = []
    for paragraph in doc.paragraphs:
        level = re.fullmatch(r'Heading ([1-3])', paragraph.style.name)
        names = paragraph._p.xpath('./w:bookmarkStart/@w:name')
        if level and names and paragraph.text.strip():
            entries.append((int(level.group(1)), paragraph.text, names[0]))

    page_numbers, first = [], None
    for level, text, name in entries:
        entry = anchor.insert_paragraph_before(style=f'toc {level}')
        first = first if first is not None else entry
        link = OxmlElement('w:hyperlink')
        link.set(qn('w:anchor'), name)
        link.set(qn('w:history'), '1')
        number = _run('')
        for element in (_run(text), _run(child='w:tab'), _field_char('begin'),
                        _instruction(f' PAGEREF {name} \\h '), _field_char('separate'), number, _field_char('end')):
            link.append(element)
        entry._p.append(link)
        page_numbers.append((name, number.find(qn('w:t'))))

    start = (first if first is not None else anchor)._p
    index = 1 if start.pPr is not None else 0
    for offset, element in enumerate((_field_char('begin'), _instruction(f' {TOC_INSTRUCTION} '),
                                      _field_char('separate'))):
        start.insert(index + offset, element)
    anchor._p.append(_field_char('end'))
    return page_numbers


def request_field_update(doc: Document):
    """Ask Word to refresh fields (TOC, page numbers) when the document is opened."""
    settings = doc.settings.element
    if settings.find(qn('w:updateFields')) is not None:
        return
    update = OxmlElement('w:updateFields')
    update.set(qn('w:val'), 'true')
    settings.insert_element_before(
        update, 'w:hdrShapeDefaults', 'w:footnotePr', 'w:endnotePr', 'w:compat', 'w:docVars', 'w:rsids',
        'm:mathPr', 'w:attachedSchema', 'w:themeFontLang', 'w:clrSchemeMapping', 'w:doNotIncludeSubdocsInStats',
        'w:doNotAutoCompressPictures', 'w:forceUpgrade', 'w:captions', 'w:readModeInkLockDown', 'w:smartTagType',
        'sl:schemaLibrary', 'w:shapeDefaults', 'w:doNotEmbedSmartTags', 'w:decimalSymbol', 'w:listSeparator')


def libreoffice_executable() -> str | None:
    return shutil.which('soffice') or shutil.which('libreoffice')


def render_pdf(docx_path: Path, pdf_path: Path, options: dict[str, bool]):
    """Render a .docx to PDF with headless LibreOffice (private profile, no network use).

    The PDF is written to a temporary folder first, so a failure never leaves a partial
    file at pdf_path. Raises RuntimeError when rendering is not possible.
    """
    soffice = libreoffice_executable()
    if soffice is None:
        raise RuntimeError('LibreOffice (soffice) is not installed')
    filter_options = json.dumps({key: {'type': 'boolean', 'value': 'true' if value else 'false'}
                                 for key, value in options.items()})
    with tempfile.TemporaryDirectory(prefix='md-to-docx-pdf-') as directory:
        root = Path(directory)
        try:
            subprocess.run(
                [soffice, f'-env:UserInstallation={(root / "profile").as_uri()}', '--headless', '--norestore',
                 '--convert-to', f'pdf:writer_pdf_Export:{filter_options}', '--outdir', str(root),
                 str(docx_path)],
                check=True, capture_output=True, timeout=300,
            )
        except subprocess.TimeoutExpired:
            raise RuntimeError('LibreOffice timed out after 300 seconds') from None
        except (OSError, subprocess.CalledProcessError):
            raise RuntimeError('LibreOffice could not render the document') from None
        rendered = root / f'{docx_path.stem}.pdf'
        if not rendered.is_file() or rendered.stat().st_size == 0:
            raise RuntimeError('LibreOffice produced no PDF')
        pdf_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(rendered), str(pdf_path))


def paginate_with_libreoffice(docx_path: Path) -> tuple[dict[str, int], int]:
    """Lay the document out with LibreOffice; return ({bookmark: 0-based page index}, page count).

    LibreOffice exports Word bookmarks as PDF named destinations, which pypdf maps to pages.
    Raises RuntimeError when that is not possible.
    """
    try:
        from pypdf import PdfReader
    except ImportError:
        raise RuntimeError('the pypdf package is not installed') from None
    with tempfile.TemporaryDirectory(prefix='md-to-docx-layout-') as directory:
        pdf = Path(directory) / 'layout.pdf'
        render_pdf(docx_path, pdf, {'ExportBookmarksToPDFDestination': True})
        reader = PdfReader(str(pdf))
        pages = {str(name).lstrip('/'): reader.get_destination_page_number(destination)
                 for name, destination in reader.named_destinations.items()}
        return pages, len(reader.pages)


def export_pdf(docx_path: Path, pdf_path: Path) -> Path:
    """Optional third step: the finished .docx as PDF, with a heading outline and live links."""
    try:
        render_pdf(docx_path, pdf_path, {'ExportBookmarks': True, 'ExportLinksRelativeFsys': False})
    except RuntimeError as error:
        raise SystemExit(f'{docx_path} was created, but the PDF was not: {error}.') from None
    return pdf_path


def _destination_candidates(bookmark: str) -> list[str]:
    # LibreOffice writes characters other than letters and digits as hex: '_' -> '5F'.
    return [bookmark, ''.join(c if c.isalnum() else f'{ord(c):02X}' for c in bookmark)]


def apply_pagination(doc: Document, page_numbers: list, total, body_start: int, mode: str, toc: bool):
    """Store real page numbers in the TOC entries and the footer total.

    Word recomputes them anyway; this makes them right in viewers that only show stored
    field results (LibreOffice, PDF export, previews).
    """
    if mode == 'off':
        return
    if mode == 'auto' and libreoffice_executable() is None:
        if toc:
            warn('LibreOffice not found: TOC page numbers are filled in when Word updates fields on opening.')
        return
    with tempfile.TemporaryDirectory(prefix='md-to-docx-draft-') as directory:
        draft = Path(directory) / 'draft.docx'
        doc.save(draft)
        try:
            pages, count = paginate_with_libreoffice(draft)
        except RuntimeError as error:
            if mode == 'libreoffice':
                raise SystemExit(f'Could not calculate page numbers: {error}.') from None
            warn(f'page numbers not precomputed ({error}); Word fills them in when it updates fields.')
            return
    if total is not None:
        total.text = str(max(count - body_start, 1))
    missing = []
    for name, number in page_numbers:
        index = next((pages[c] for c in _destination_candidates(name) if c in pages), None)
        if index is None:
            missing.append(name)
        else:
            number.text = str(index - body_start + 1)
    if missing:
        warn(f'{len(missing)} TOC page number(s) could not be calculated; Word fills them in on opening.')


def split_table_row(line: str, code_spans: bool = True) -> list[str]:
    """Split a GFM table row on unescaped pipes that are outside inline code."""
    s = line.strip()
    if s.startswith('|'):
        s = s[1:]
    if s.endswith('|') and not s.endswith('\\|'):
        s = s[:-1]
    cells, buf, code_len, i = [], [], 0, 0
    while i < len(s):
        c = s[i]
        if c == '\\' and s[i + 1:i + 2] == '|':
            buf.append('|')  # GFM: '\|' is a literal pipe, even inside code
            i += 2
            continue
        if c == '`' and code_spans:
            j = i
            while j < len(s) and s[j] == '`':
                j += 1
            if code_len == 0:
                code_len = j - i
            elif code_len == j - i:
                code_len = 0
            buf.append(s[i:j])
            i = j
            continue
        if c == '|' and code_len == 0:
            cells.append(''.join(buf).strip())
            buf = []
        else:
            buf.append(c)
        i += 1
    if code_len:  # unclosed backticks are literal text, so their pipes still split
        return split_table_row(line, code_spans=False)
    cells.append(''.join(buf).strip())
    return cells


def parse_table(lines: list[str], start: int):
    if start + 1 >= len(lines) or '|' not in lines[start] or '|' not in lines[start + 1]:
        return None, start
    header = split_table_row(lines[start])
    delimiter = split_table_row(lines[start + 1])
    if len(delimiter) != len(header) or not all(
            re.fullmatch(r':?-+:?', c.replace(' ', '')) for c in delimiter):
        return None, start
    rows = [header]
    i = start + 2
    while i < len(lines) and lines[i].strip() and '|' in lines[i]:
        cells = split_table_row(lines[i])
        rows.append((cells + [''] * len(header))[:len(header)])
        i += 1
    return rows, i


def add_mermaid(doc: Document, source: str, location: str, cli: str):
    executable = shutil.which(cli)
    if executable is None and cli == 'mmdc':
        local_bin = str(Path(__file__).resolve().parent.parent / 'node_modules' / '.bin')
        executable = shutil.which(cli, path=local_bin)

    if executable is None:
        raise SystemExit(
            f'{location}: Mermaid CLI not found. Ask for approval before installing '
            'local Mermaid CLI/browser dependencies, or use --mermaid-cli PATH.'
        )

    env = os.environ.copy()
    if 'PUPPETEER_CACHE_DIR' not in env:
        exec_path = Path(executable).resolve()
        candidate_roots = [
            exec_path.parent.parent,
            exec_path.parent.parent.parent,
            Path(__file__).resolve().parent.parent,
        ]
        for r in candidate_roots:
            p_cache = r / '.cache' / 'puppeteer'
            if p_cache.is_dir():
                env['PUPPETEER_CACHE_DIR'] = str(p_cache)
                break

    with tempfile.TemporaryDirectory(prefix='md-to-docx-mermaid-') as directory:
        root = Path(directory)
        input_path = root / 'diagram.mmd'
        output_path = root / 'diagram.png'
        config_path = root / 'mermaid.json'
        input_path.write_text(source, encoding='utf-8')
        config_path.write_text(json.dumps({'securityLevel': 'strict'}), encoding='utf-8')
        try:
            subprocess.run(
                [executable, '-i', str(input_path), '-o', str(output_path),
                 '-c', str(config_path), '-s', '2', '-b', 'white', '-q'],
                check=True, capture_output=True, timeout=120, env=env,
            )
        except subprocess.TimeoutExpired:
            raise SystemExit(f'{location}: Mermaid rendering timed out after 120 seconds.') from None
        except (OSError, subprocess.CalledProcessError):
            raise SystemExit(
                f'{location}: Mermaid rendering failed. Check diagram syntax and the '
                'local CLI/browser installation. Browser sandboxing must remain enabled.'
            ) from None

        try:
            image = Image.from_file(str(output_path))
            if image.content_type != 'image/png':
                raise ValueError('Expected PNG')
            section = doc.sections[-1]
            max_width = section.page_width - section.left_margin - section.right_margin
            # Reserve space for the inline paragraph baseline and spacing.
            max_height = section.page_height - section.top_margin - section.bottom_margin - Pt(24)
            scale = min(max_width / image.width, max_height / image.height, 1)
            width, height = int(image.width * scale), int(image.height * scale)
            paragraph = doc.add_paragraph()
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.add_run().add_picture(str(output_path), width=width, height=height)
        except Exception:
            # Image parser errors can contain paths or renderer-generated content.
            raise SystemExit(f'{location}: Mermaid renderer did not produce a usable PNG image.') from None


_LIST_ITEM_RE = re.compile(r'^\s*(?:(?P<bullet>[-*+])|(?P<number>\d+)[.)])\s+(?P<text>.*)$')
_FENCE_RE = re.compile(r'^(`{3,}|~{3,})(.*)$')
_HEADING_RE = re.compile(r'^(#{1,6})(?:\s+(.*?))?\s*$')
_RULES = ('---', '***', '___')


def _indent(line: str) -> int:
    expanded = line.expandtabs(4)
    return len(expanded) - len(expanded.lstrip())


def starts_block(lines: list[str], j: int) -> bool:
    """True if lines[j] is blank or opens a block, i.e. cannot continue a paragraph."""
    s = lines[j].strip()
    return (not s or bool(_FENCE_RE.match(s)) or bool(_HEADING_RE.match(s)) or s in _RULES
            or s.startswith('>') or bool(_LIST_ITEM_RE.match(s)) or parse_table(lines, j)[0] is not None)


def join_lines(parts: list[str]) -> str:
    """Join the source lines of one paragraph: soft breaks become spaces,
    hard breaks (two trailing spaces or a trailing backslash) become line breaks."""
    out = []
    for k, raw in enumerate(parts):
        text = raw.strip()
        if k == len(parts) - 1:
            out.append(text)
        elif raw.endswith('  '):
            out.append(text + '\n')
        elif text.endswith('\\') and not text.endswith('\\\\'):
            out.append(text[:-1] + '\n')
        else:
            out.append(text + ' ')
    return ''.join(out)


def collect_paragraph(lines: list[str], i: int) -> tuple[list[str], int]:
    """Lines i.. that belong to one paragraph (lines[i] is always included)."""
    j = i + 1
    while j < len(lines) and not starts_block(lines, j):
        j += 1
    return lines[i:j], j


def new_list_numbering(doc: Document, style_name: str, start: int) -> int:
    """A fresh numbering instance for one list, so each list restarts at its own start value."""
    numbering = doc.part.numbering_part.element
    style_num_id = doc.styles[style_name].element.pPr.numPr.numId.val
    abstract_id = numbering.num_having_numId(style_num_id).abstractNumId.val
    num = numbering.add_num(abstract_id)
    num.add_lvlOverride(ilvl=0).add_startOverride(start)
    return num.numId


def set_numbering(paragraph, num_id: int):
    num_pr = paragraph._p.get_or_add_pPr().get_or_add_numPr()
    num_pr.get_or_add_ilvl().val = 0
    num_pr.get_or_add_numId().val = num_id


def add_markdown_file(doc: Document, path: Path, mermaid_cli: str = 'mmdc',
                      allow_secrets: Iterable[str] = ()):
    # utf-8-sig drops a byte-order mark so the first line still parses as Markdown.
    text = path.read_text(encoding='utf-8-sig')
    secret_hits = find_possible_secrets(text, allow_secrets)
    if secret_hits:
        listing = '\n'.join(f'  {path}:{line}: {name}' for line, name in secret_hits)
        raise SystemExit(
            f'Possible secret(s) detected; review before converting:\n{listing}\n'
            'If these are false positives, re-run with --allow-secret NAME for each pattern name.')

    lines = text.splitlines()
    in_code = False
    fence = ''
    language = ''
    opening_line = 0
    code_buffer: list[str] = []
    list_indents: list[int] = []  # indent of each open list level, outermost first
    list_nums: dict[int, int] = {}  # level -> numbering instance of the open numbered list
    i = 0

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        if (not in_code and stripped and list_indents and not _LIST_ITEM_RE.match(stripped)
                and _indent(line) <= list_indents[0]):
            list_indents = []  # an unindented block ends the list; blank lines do not
            list_nums = {}

        if in_code:
            if re.fullmatch(re.escape(fence[0]) + '{' + str(len(fence)) + ',}', stripped):
                if language == 'mermaid':
                    add_mermaid(doc, '\n'.join(code_buffer), f'{path}:{opening_line}', mermaid_cli)
                else:
                    p = doc.add_paragraph(style='Code Block')
                    p.add_run('\n'.join(code_buffer))
                in_code = False
            else:
                code_buffer.append(line)
            i += 1
            continue

        opening = _FENCE_RE.match(stripped)
        if opening:
            fence = opening.group(1)
            info = opening.group(2).strip().split()
            language = info[0].lower() if info else ''
            opening_line = i + 1
            in_code = True
            code_buffer = []
            i += 1
            continue

        if not stripped:
            i += 1
            continue

        maybe_table, next_i = parse_table(lines, i)
        if maybe_table:
            table = doc.add_table(rows=len(maybe_table), cols=len(maybe_table[0]))
            table.style = 'Table Grid'
            set_table_borders(table)
            for r_idx, row in enumerate(maybe_table):
                for c_idx, cell_text in enumerate(row):
                    cell = table.cell(r_idx, c_idx)
                    para = cell.paragraphs[0]
                    add_inline_markdown(para, cell_text, source=path)
                    if r_idx == 0:
                        set_cell_shading(cell, 'EAF2F8')
                        for run in para.runs:
                            run.bold = True
            doc.add_paragraph()
            i = next_i
            continue

        heading = _HEADING_RE.match(stripped)
        if heading:
            level = min(len(heading.group(1)), 4)
            # Drop an optional closing '#' sequence ('## Title ##'), but keep 'C#'.
            heading_text = re.sub(r'(?:^|\s+)#+$', '', heading.group(2) or '')
            p = doc.add_heading('', level=level)
            add_inline_markdown(p, heading_text, source=path)
            add_heading_bookmark(p)
            i += 1
            continue

        if stripped in _RULES:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run('-----')
            i += 1
            continue

        item = _LIST_ITEM_RE.match(line)
        if item:
            level = list_level(list_indents, line)
            for deeper in [k for k in list_nums if k > level]:
                del list_nums[deeper]
            base = 'List Bullet' if item.group('bullet') else 'List Number'
            style = base if level == 0 else f'{base} {level + 1}'
            p = doc.add_paragraph(style=style)
            if item.group('number') is not None:
                if level not in list_nums:
                    list_nums[level] = new_list_numbering(doc, style, int(item.group('number')))
                set_numbering(p, list_nums[level])
            else:
                list_nums.pop(level, None)
            # Lines that follow without a blank line (indented or lazy) belong to the item.
            parts, i = collect_paragraph(lines, i)
            add_inline_markdown(p, join_lines([item.group('text'), *parts[1:]]), source=path)
            continue

        if stripped.startswith('>'):
            groups: list[list[str]] = [[]]
            while i < len(lines) and lines[i].strip().startswith('>'):
                content = re.sub(r'^\s*(?:>\s?)+', '', lines[i])
                if content.strip():
                    groups[-1].append(content)
                elif groups[-1]:
                    groups.append([])  # a bare '>' separates paragraphs inside the quote
                i += 1
            for group in groups:
                if group:
                    p = doc.add_paragraph(style='Quote')
                    add_inline_markdown(p, join_lines(group), source=path)
            continue

        parts, i = collect_paragraph(lines, i)
        if list_indents:
            # Indented paragraph after a blank line inside a list: continuation of the item.
            depth = min(sum(1 for d in list_indents if d < _indent(line)), MAX_LIST_LEVEL + 1)
            p = doc.add_paragraph(style='List Continue' if depth <= 1 else f'List Continue {depth}')
        else:
            p = doc.add_paragraph()
        add_inline_markdown(p, join_lines(parts), source=path)

    if in_code:
        if language == 'mermaid':
            raise SystemExit(f'{path}:{opening_line}: Unclosed Mermaid fence.')
        p = doc.add_paragraph(style='Code Block')
        p.add_run('\n'.join(code_buffer))


MAX_LIST_LEVEL = 2  # Word's built-in 'List Bullet 3' / 'List Number 3'


def list_level(list_indents: list[int], line: str) -> int:
    """Nesting level of a list item from its indent, relative to the open list levels.

    A deeper indent than the current level opens a new level, so both 2-space bullets
    and 3-space items under "1. " nest by one. Updates list_indents in place.
    """
    indent = _indent(line)
    while list_indents and list_indents[-1] > indent:
        list_indents.pop()
    if not list_indents or list_indents[-1] < indent:
        list_indents.append(indent)
    return min(len(list_indents) - 1, MAX_LIST_LEVEL)


def set_core_properties(doc: Document, args, title: str):
    """Word document properties (File > Info) from the arguments, not the template's defaults."""
    props = doc.core_properties
    props.title = title
    props.author = args.author or ''
    props.last_modified_by = args.author or ''
    props.version = args.version or ''
    props.category = args.classification or ''
    props.comments = ''
    props.revision = 1
    now = datetime.now(timezone.utc).replace(tzinfo=None, microsecond=0)
    props.created = now
    props.modified = now


def document_title(args) -> str:
    """--title, or a readable name from the first input file ('design-notes.md' -> 'Design Notes')."""
    return args.title or Path(args.inputs[0]).stem.replace('_', ' ').replace('-', ' ').title()


def build_doc(args):
    strings = resolve_language(getattr(args, 'language', None))
    title = document_title(args)
    front_page = not getattr(args, 'no_front_page', False)

    doc = Document()
    configure_styles(doc)
    set_language(doc, strings['tag'])
    set_core_properties(doc, args, title)

    section = doc.sections[0]
    section.page_width, section.page_height = PAPER_SIZES[getattr(args, 'paper', None) or 'a4']
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.7)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)

    details = [(strings[key], getattr(args, key)) for key in ('author', 'version', 'classification')
               if getattr(args, key)]
    if front_page:
        date = getattr(args, 'date', None) or datetime.now().date().isoformat()
        body = add_front_page(doc, title, [*details, (strings['date'], date)])
        restart_page_numbering(body)
    else:
        body = section
        if args.title:
            doc.add_paragraph(style='Title').add_run(args.title)
        if details:
            doc.add_paragraph().add_run(' | '.join(f'{label}: {value}' for label, value in details))
        if args.title or details:
            doc.add_paragraph()
    total = add_footer(body, title, args.classification, strings)

    toc_anchor = None
    if args.toc:
        configure_toc_styles(doc, text_width(section))
        toc_anchor = add_toc(doc, strings['toc'])
        doc.add_page_break()

    allow_secrets = getattr(args, 'allow_secret', None) or ()
    for idx, input_file in enumerate(args.inputs):
        path = Path(input_file)
        if not path.exists():
            raise SystemExit(f'Input file not found: {path}')
        if len(args.inputs) > 1:
            add_heading_bookmark(
                doc.add_heading(path.stem.replace('_', ' ').replace('-', ' ').title(), level=1))
        add_markdown_file(doc, path, getattr(args, 'mermaid_cli', 'mmdc'), allow_secrets)
        if idx < len(args.inputs) - 1:
            doc.add_page_break()

    page_numbers = []
    if toc_anchor is not None:
        page_numbers = fill_toc(doc, toc_anchor)
        request_field_update(doc)
    # Programmatic callers get no LibreOffice run unless they ask; the CLI defaults to 'auto'.
    apply_pagination(doc, page_numbers, total, 1 if front_page else 0,
                     getattr(args, 'paginate', None) or 'off', bool(args.toc))

    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out)
    return out


def main():
    parser = argparse.ArgumentParser(description='Convert Markdown files to Microsoft Word .docx')
    parser.add_argument('inputs', nargs='+', help='Markdown input files')
    parser.add_argument('--output', '-o', required=True, help='Output .docx file')
    parser.add_argument('--title', help='Document title (default: derived from the first input file name)')
    parser.add_argument('--author', help='Document author')
    parser.add_argument('--version', help='Document version')
    parser.add_argument('--classification', help='Document classification (front page and footer)')
    parser.add_argument('--date', help='Date on the front page (default: today, YYYY-MM-DD)')
    parser.add_argument('--toc', action='store_true', help='Add a table of contents after the front page')
    parser.add_argument('--language', default='en',
                        help=f'Language for labels, page numbers and proofing (default: en; one of: '
                             f'{", ".join(sorted(LANGUAGES))}; region allowed, e.g. nb-NO)')
    parser.add_argument('--paper', choices=sorted(PAPER_SIZES), default='a4', help='Paper size (default: a4)')
    parser.add_argument('--no-front-page', action='store_true',
                        help='Start the document on page 1 without a front page')
    parser.add_argument('--paginate', choices=['auto', 'libreoffice', 'off'], default='auto',
                        help='Precompute TOC page numbers and the page total with LibreOffice: auto (if '
                             'installed), libreoffice (required) or off. Word always recalculates them.')
    parser.add_argument('--pdf', nargs='?', const='', metavar='PATH',
                        help='Also save a PDF via LibreOffice (default path: the output with .pdf)')
    parser.add_argument('--mermaid-cli', default='mmdc', help='Installed Mermaid CLI executable (default: mmdc)')
    parser.add_argument('--allow-secret', action='append', choices=SECRET_PATTERN_NAMES, metavar='NAME',
                        help='Skip one secret-detection pattern after reviewing its matches '
                             f'(repeatable; one of: {", ".join(SECRET_PATTERN_NAMES)})')
    args = parser.parse_args()
    out = build_doc(args)
    if out.exists() and out.stat().st_size > 0:
        print(f'Created {out} ({out.stat().st_size} bytes)')
    else:
        raise SystemExit('Output file was not created or is empty')
    if args.pdf is not None:
        pdf = export_pdf(out, Path(args.pdf) if args.pdf else out.with_suffix('.pdf'))
        print(f'Created {pdf} ({pdf.stat().st_size} bytes)')


if __name__ == '__main__':
    main()
