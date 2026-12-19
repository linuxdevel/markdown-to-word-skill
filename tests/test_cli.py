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
    assert 'Author: Tester | Version: 1.0 | Classification: Internal' in texts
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
