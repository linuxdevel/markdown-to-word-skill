#!/usr/bin/env python3
"""
md_to_docx.py

Convert Markdown files into a professional Microsoft Word .docx document.

Dependencies:
    pip install python-docx markdown-it-py

Usage:
    python scripts/md_to_docx.py input.md --output output.docx
    python scripts/md_to_docx.py a.md b.md --output combined.docx --toc
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import List, Optional

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.image.image import Image
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

SECRET_PATTERNS = [
    re.compile(r"-----BEGIN (RSA |EC |OPENSSH |DSA |)?PRIVATE KEY-----", re.I),
    re.compile(r"(?i)(api[_-]?key|access[_-]?token|secret|password)\s*[:=]\s*['\"]?[^\s'\"]{8,}"),
    re.compile(r"(?i)bearer\s+[a-z0-9._\-]{16,}"),
]


def contains_possible_secret(text: str) -> List[str]:
    hits = []
    for pattern in SECRET_PATTERNS:
        if pattern.search(text):
            hits.append(pattern.pattern)
    return hits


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


def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(url, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', is_external=True)
    hyperlink = OxmlElement('w:hyperlink')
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


# Ordered inline handling: inline code, bold, then links.
# Italic single-'*' is intentionally NOT parsed to avoid mangling globs (*.md);
# underscores are left untouched so VLAN names like HS_Prod_HSMGW survive intact.
_INLINE_RE = re.compile(
    r"(?P<code>`[^`]+`)"
    r"|(?P<bold>\*\*.+?\*\*)"
    r"|(?P<link>\[[^\]]+\]\([^)]+\))"
)


def _emit_run(paragraph, text: str, bold: bool):
    run = paragraph.add_run(_unescape(text))
    if bold:
        run.bold = True
    return run


def add_inline_markdown(paragraph, text: str, bold: bool = False):
    # Handles inline code, **bold**, and [text](url) links; unescapes the rest.
    pos = 0
    for match in _INLINE_RE.finditer(text):
        if match.start() > pos:
            _emit_run(paragraph, text[pos:match.start()], bold)
        if match.group('code') is not None:
            run = paragraph.add_run(match.group('code')[1:-1])
            run.font.name = 'Consolas'
            run.font.size = Pt(9)
            if bold:
                run.bold = True
        elif match.group('bold') is not None:
            add_inline_markdown(paragraph, match.group('bold')[2:-2], bold=True)
        elif match.group('link') is not None:
            link = re.match(r"\[([^\]]+)\]\(([^)]+)\)", match.group('link'))
            add_hyperlink(paragraph, link.group(1), link.group(2))
        pos = match.end()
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


def add_toc(paragraph):
    run = paragraph.add_run()
    fld_begin = OxmlElement('w:fldChar')
    fld_begin.set(qn('w:fldCharType'), 'begin')
    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = r'TOC \o "1-3" \h \z \u'
    fld_sep = OxmlElement('w:fldChar')
    fld_sep.set(qn('w:fldCharType'), 'separate')
    fld_text = OxmlElement('w:t')
    fld_text.text = 'Right-select and update field in Word to refresh the table of contents.'
    fld_end = OxmlElement('w:fldChar')
    fld_end.set(qn('w:fldCharType'), 'end')
    run._r.extend([fld_begin, instr, fld_sep, fld_text, fld_end])


def parse_table(lines: List[str], start: int):
    rows = []
    i = start
    while i < len(lines) and '|' in lines[i].strip():
        raw = lines[i].strip().strip('|')
        cells = [c.strip() for c in raw.split('|')]
        rows.append(cells)
        i += 1
    if len(rows) >= 2 and all(re.fullmatch(r':?-{3,}:?', c.replace(' ', '')) for c in rows[1]):
        return [rows[0]] + rows[2:], i
    return None, start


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


def add_markdown_file(doc: Document, path: Path, mermaid_cli: str = 'mmdc'):
    text = path.read_text(encoding='utf-8')
    secret_hits = contains_possible_secret(text)
    if secret_hits:
        raise SystemExit(f"Possible secret detected in {path}. Review manually before conversion.")

    lines = text.splitlines()
    in_code = False
    fence = ''
    language = ''
    opening_line = 0
    code_buffer: List[str] = []
    list_indents: List[int] = []  # indent of each open list level, outermost first
    i = 0

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        if not in_code and stripped and not re.match(r'^([-*+]|\d+[.)])\s+', stripped):
            list_indents = []  # any other block ends the list; blank lines do not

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

        opening = re.match(r'^(`{3,}|~{3,})(.*)$', stripped)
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
            table = doc.add_table(rows=len(maybe_table), cols=max(len(r) for r in maybe_table))
            table.style = 'Table Grid'
            set_table_borders(table)
            for r_idx, row in enumerate(maybe_table):
                for c_idx, cell_text in enumerate(row):
                    cell = table.cell(r_idx, c_idx)
                    para = cell.paragraphs[0]
                    add_inline_markdown(para, cell_text)
                    if r_idx == 0:
                        set_cell_shading(cell, 'EAF2F8')
                        for run in para.runs:
                            run.bold = True
            doc.add_paragraph()
            i = next_i
            continue

        heading = re.match(r'^(#{1,6})\s+(.*)$', stripped)
        if heading:
            level = min(len(heading.group(1)), 4)
            heading_text = _unescape(heading.group(2).strip()).replace('**', '')
            doc.add_heading(heading_text, level=level)
            i += 1
            continue

        if stripped in ('---', '***', '___'):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run('-----')
            i += 1
            continue

        bullet = re.match(r'^[-*+]\s+(.*)$', stripped)
        numbered = None if bullet else re.match(r'^\d+[.)]\s+(.*)$', stripped)
        if bullet or numbered:
            level = list_level(list_indents, line)
            base = 'List Bullet' if bullet else 'List Number'
            p = doc.add_paragraph(style=base if level == 0 else f'{base} {level + 1}')
            add_inline_markdown(p, (bullet or numbered).group(1))
            i += 1
            continue

        if stripped.startswith('>'):
            p = doc.add_paragraph(style='Quote')
            add_inline_markdown(p, stripped.lstrip('>').strip())
            i += 1
            continue

        p = doc.add_paragraph()
        add_inline_markdown(p, stripped)
        i += 1

    if in_code:
        if language == 'mermaid':
            raise SystemExit(f'{path}:{opening_line}: Unclosed Mermaid fence.')
        p = doc.add_paragraph(style='Code Block')
        p.add_run('\n'.join(code_buffer))


MAX_LIST_LEVEL = 2  # Word's built-in 'List Bullet 3' / 'List Number 3'


def list_level(list_indents: List[int], line: str) -> int:
    """Nesting level of a list item from its indent, relative to the open list levels.

    A deeper indent than the current level opens a new level, so both 2-space bullets
    and 3-space items under "1. " nest by one. Updates list_indents in place.
    """
    indent = len(line.expandtabs(4)) - len(line.expandtabs(4).lstrip())
    while list_indents and list_indents[-1] > indent:
        list_indents.pop()
    if not list_indents or list_indents[-1] < indent:
        list_indents.append(indent)
    return min(len(list_indents) - 1, MAX_LIST_LEVEL)


def build_doc(args):
    doc = Document()
    configure_styles(doc)

    section = doc.sections[0]
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.7)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)

    if args.title:
        p = doc.add_paragraph(style='Title')
        p.add_run(args.title)
        if args.author or args.version or args.classification:
            meta = doc.add_paragraph()
            entries = []
            if args.author:
                entries.append(f'Author: {args.author}')
            if args.version:
                entries.append(f'Version: {args.version}')
            if args.classification:
                entries.append(f'Classification: {args.classification}')
            meta.add_run(' | '.join(entries))
        doc.add_paragraph()

    if args.toc:
        doc.add_heading('Table of contents', level=1)
        add_toc(doc.add_paragraph())
        doc.add_page_break()

    for idx, input_file in enumerate(args.inputs):
        path = Path(input_file)
        if not path.exists():
            raise SystemExit(f'Input file not found: {path}')
        if len(args.inputs) > 1:
            doc.add_heading(path.stem.replace('_', ' ').replace('-', ' ').title(), level=1)
        add_markdown_file(doc, path, getattr(args, 'mermaid_cli', 'mmdc'))
        if idx < len(args.inputs) - 1:
            doc.add_page_break()

    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out)
    return out


def main():
    parser = argparse.ArgumentParser(description='Convert Markdown files to Microsoft Word .docx')
    parser.add_argument('inputs', nargs='+', help='Markdown input files')
    parser.add_argument('--output', '-o', required=True, help='Output .docx file')
    parser.add_argument('--title', help='Document title')
    parser.add_argument('--author', help='Document author')
    parser.add_argument('--version', help='Document version')
    parser.add_argument('--classification', help='Document classification')
    parser.add_argument('--toc', action='store_true', help='Add a Word table of contents field')
    parser.add_argument('--mermaid-cli', default='mmdc', help='Installed Mermaid CLI executable (default: mmdc)')
    args = parser.parse_args()
    out = build_doc(args)
    if out.exists() and out.stat().st_size > 0:
        print(f'Created {out} ({out.stat().st_size} bytes)')
    else:
        raise SystemExit('Output file was not created or is empty')


if __name__ == '__main__':
    main()
