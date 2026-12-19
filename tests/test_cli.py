"""End-to-end tests of the command-line script; synthetic input only."""

import os
from pathlib import Path
import shutil
import struct
import subprocess
import sys
import zlib

import pytest
from docx import Document


SCRIPT = Path(__file__).parents[1] / 'scripts' / 'md_to_docx.py'

SAMPLE = """\ufeff# Sample `code` heading ##

Wrapped paragraph that
continues here. See [part two](#part-two) and [wiki](https://en.wikipedia.org/wiki/Foo_(bar) "Title").

1. one
   1. sub
2. two

Between

3. three
4. four

- bullet
  continued bullet

> quote line one
> quote line two

|a|b|
|-|:-:|
| x \\| y | `p|q` |

![a picture](pic.png)

## Part Two

End.
"""


def png(width=60, height=30):
    def chunk(kind, data):
        return (struct.pack('!I', len(data)) + kind + data
                + struct.pack('!I', zlib.crc32(kind + data)))
    return (b'\x89PNG\r\n\x1a\n'
            + chunk(b'IHDR', struct.pack('!2I5B', width, height, 8, 2, 0, 0, 0))
            + chunk(b'IDAT', zlib.compress((b'\0' + b'\x30\x90\xff' * width) * height))
            + chunk(b'IEND', b''))


def run(*args, cwd):
    return subprocess.run([sys.executable, str(SCRIPT), *args], cwd=cwd,
                          capture_output=True, text=True, timeout=120, check=False)


@pytest.fixture
def sample(tmp_path):
    (tmp_path / 'pic.png').write_bytes(png())
    path = tmp_path / 'sample.md'
    path.write_text(SAMPLE, encoding='utf-8')
    return path


def test_cli_converts_a_full_document(tmp_path, sample):
    result = run('sample.md', '-o', 'out/sample.docx', '--title', 'Sample', '--author', 'Tester',
                 '--version', '1.0', '--classification', 'Internal', '--toc', cwd=tmp_path)
    assert result.returncode == 0, result.stderr
    assert 'Created' in result.stdout
    doc = Document(tmp_path / 'out' / 'sample.docx')
    texts = [p.text for p in doc.paragraphs]
    assert texts[:4] == ['Sample', 'Author: Tester', 'Version: 1.0', 'Classification: Internal']
    assert len(doc.sections) == 2  # front page + body
    assert 'Sample code heading' in texts
    assert 'Wrapped paragraph that continues here. See part two and wiki.' in texts
    assert 'bullet continued bullet' in texts
    assert 'quote line one quote line two' in texts
    assert len(doc.tables) == 1 and len(doc.inline_shapes) == 1
    assert doc.core_properties.title == 'Sample'


def test_cli_multiple_inputs(tmp_path, sample):
    (tmp_path / 'second-part.md').write_text('# Second\n\nMore.\n', encoding='utf-8')
    result = run('sample.md', 'second-part.md', '-o', 'combined.docx', cwd=tmp_path)
    assert result.returncode == 0, result.stderr
    texts = [p.text for p in Document(tmp_path / 'combined.docx').paragraphs]
    assert 'Sample' in texts and 'Second Part' in texts


def test_cli_missing_input_fails(tmp_path):
    result = run('nope.md', '-o', 'out.docx', cwd=tmp_path)
    assert result.returncode != 0
    assert 'Input file not found' in result.stderr
    assert not (tmp_path / 'out.docx').exists()


def test_cli_secret_blocks_conversion_and_reports_location(tmp_path):
    (tmp_path / 'runbook.md').write_text('# Runbook\nkey: AKIAABCDEFGHIJKLMNOP\n', encoding='utf-8')
    result = run('runbook.md', '-o', 'out.docx', cwd=tmp_path)
    assert result.returncode != 0
    assert 'runbook.md:2: aws-access-key' in result.stderr
    assert 'AKIAABCDEFGHIJKLMNOP' not in result.stderr
    assert not (tmp_path / 'out.docx').exists()
    allowed = run('runbook.md', '-o', 'out.docx', '--allow-secret', 'aws-access-key', cwd=tmp_path)
    assert allowed.returncode == 0, allowed.stderr


def test_cli_rejects_unknown_secret_pattern_name(tmp_path, sample):
    result = run('sample.md', '-o', 'out.docx', '--allow-secret', 'everything', cwd=tmp_path)
    assert result.returncode == 2
    assert 'invalid choice' in result.stderr


def test_cli_warns_about_images_it_cannot_embed(tmp_path):
    (tmp_path / 'doc.md').write_text('![remote](https://example.com/x.png)\n', encoding='utf-8')
    result = run('doc.md', '-o', 'out.docx', cwd=tmp_path)
    assert result.returncode == 0
    assert 'remote images are not downloaded' in result.stderr


def libreoffice():
    return shutil.which('soffice') or shutil.which('libreoffice')


@pytest.mark.skipif(not (libreoffice() or os.environ.get('REQUIRE_LIBREOFFICE')),
                    reason='LibreOffice not installed (CI sets REQUIRE_LIBREOFFICE=1)')
def test_output_opens_and_renders_in_libreoffice(tmp_path, sample):
    """An independent office suite must open the file: catches invalid WordprocessingML."""
    soffice = libreoffice()
    assert soffice, 'REQUIRE_LIBREOFFICE is set but soffice was not found'
    assert run('sample.md', '-o', 'sample.docx', '--toc', cwd=tmp_path).returncode == 0
    profile = (tmp_path / 'lo-profile').as_uri()
    subprocess.run([soffice, f'-env:UserInstallation={profile}', '--headless', '--convert-to', 'txt:Text',
                    '--outdir', str(tmp_path / 'rendered'), str(tmp_path / 'sample.docx')],
                   capture_output=True, timeout=180, check=True)
    text = (tmp_path / 'rendered' / 'sample.txt').read_text(encoding='utf-8-sig')
    for expected in ('Sample code heading', 'Wrapped paragraph that continues here.',
                     'Part Two', 'quote line one quote line two'):
        assert expected in text


@pytest.mark.skipif(not (libreoffice() or os.environ.get('REQUIRE_LIBREOFFICE')),
                    reason='LibreOffice not installed (CI sets REQUIRE_LIBREOFFICE=1)')
def test_toc_page_numbers_and_footer_match_the_rendered_pages(tmp_path):
    """Real layout: front page, TOC on page 1, then one page per input file (page breaks)."""
    from pypdf import PdfReader

    soffice = libreoffice()
    assert soffice, 'REQUIRE_LIBREOFFICE is set but soffice was not found'
    for name, heading in (('alpha', 'Alpha'), ('beta', 'Beta'), ('gamma', 'Gamma')):
        (tmp_path / f'{name}.md').write_text(f'# {heading} heading\n\nText.\n', encoding='utf-8')
    result = run('alpha.md', 'beta.md', 'gamma.md', '-o', 'book.docx', '--title', 'Handbook', '--toc',
                 '--language', 'nb', '--paginate', 'libreoffice', cwd=tmp_path)
    assert result.returncode == 0, result.stderr

    doc = Document(tmp_path / 'book.docx')
    toc = {p.text.split('\t')[0]: p.text.split('\t')[-1] for p in doc.paragraphs if p.style.name.startswith('toc ')}
    assert toc == {'Alpha': '2', 'Alpha heading': '2', 'Beta': '3', 'Beta heading': '3',
                   'Gamma': '4', 'Gamma heading': '4'}

    profile = (tmp_path / 'lo-profile').as_uri()
    subprocess.run([soffice, f'-env:UserInstallation={profile}', '--headless', '--convert-to', 'pdf',
                    '--outdir', str(tmp_path / 'pdf'), str(tmp_path / 'book.docx')],
                   capture_output=True, timeout=180, check=True)
    pages = [page.extract_text() for page in PdfReader(str(tmp_path / 'pdf' / 'book.pdf')).pages]
    assert len(pages) == 5
    assert 'Handbook' in pages[0] and 'Side' not in pages[0]  # front page has no footer
    assert 'Innholdsfortegnelse' in pages[1]
    for number, page in enumerate(pages[1:], start=1):
        assert f'Side {number} av 4' in page
        assert 'Handbook' in page  # document name in the footer


@pytest.mark.skipif(not (libreoffice() or os.environ.get('REQUIRE_LIBREOFFICE')),
                    reason='LibreOffice not installed (CI sets REQUIRE_LIBREOFFICE=1)')
def test_pdf_export_has_pages_outline_and_links(tmp_path, sample):
    from pypdf import PdfReader

    assert libreoffice(), 'REQUIRE_LIBREOFFICE is set but soffice was not found'
    result = run('sample.md', '-o', 'sample.docx', '--toc', '--pdf', cwd=tmp_path)
    assert result.returncode == 0, result.stderr
    assert 'sample.pdf' in result.stdout
    reader = PdfReader(str(tmp_path / 'sample.pdf'))
    assert len(reader.pages) >= 3  # front page, TOC, content
    assert [item.title for item in reader.outline if not isinstance(item, list)][:1] == ['Sample code heading']
    uris = [annotation.get_object().get('/A', {}).get('/URI') for page in reader.pages
            for annotation in page.get('/Annots') or []]
    assert 'https://en.wikipedia.org/wiki/Foo_(bar)' in uris
    assert 'Page 1 of' in reader.pages[1].extract_text()
