"""Synthetic conversion tests; no workspace documents are used."""

import argparse
import os
from pathlib import Path
import struct
import subprocess
import sys
from unittest.mock import patch
import zlib
import zipfile

import pytest
from docx import Document


SCRIPT = Path(__file__).parents[1] / 'scripts' / 'md_to_docx.py'
sys.path.insert(0, str(SCRIPT.parent))
import md_to_docx as converter  # noqa: E402


def png(width=20, height=10):
    def chunk(kind, data):
        return (struct.pack('!I', len(data)) + kind + data
                + struct.pack('!I', zlib.crc32(kind + data)))
    return (b'\x89PNG\r\n\x1a\n'
            + chunk(b'IHDR', struct.pack('!2I5B', width, height, 8, 2, 0, 0, 0))
            + chunk(b'IDAT', zlib.compress((b'\0' + b'\xff' * width * 3) * height))
            + chunk(b'IEND', b''))


def source(tmp_path, text):
    path = tmp_path / 'example.md'
    path.write_text(text, encoding='utf-8')
    return path


def render_stub(paths, image=None):
    def render(command, **kwargs):
        input_path = Path(command[command.index('-i') + 1])
        output_path = Path(command[command.index('-o') + 1])
        assert input_path.read_text() == 'graph TD\n  A --> B'
        assert kwargs.get('shell', False) is False
        assert kwargs['timeout'] > 0
        paths.append(input_path.parent)
        output_path.write_bytes(png() if image is None else image)
        return subprocess.CompletedProcess(command, 0)
    return render


@pytest.mark.parametrize('fence', ['```', '~~~~'])
def test_mermaid_is_embedded_in_order_and_temp_files_removed(tmp_path, fence):
    path = source(tmp_path, f'# Before\n{fence}mermaid\ngraph TD\n  A --> B\n{fence}\nAfter')
    doc = Document()
    paths = []
    converter.configure_styles(doc)
    with patch('shutil.which', return_value='/tools/mmdc'), patch('subprocess.run', side_effect=render_stub(paths)):
        converter.add_markdown_file(doc, path)
    assert len(doc.inline_shapes) == 1
    assert doc.paragraphs[0].text == 'Before'
    assert doc.paragraphs[1]._p.xpath('.//w:drawing')
    assert doc.paragraphs[2].text == 'After'
    assert paths and all(not p.exists() for p in paths)
    output = tmp_path / 'result.docx'
    doc.save(output)
    with zipfile.ZipFile(output) as archive:
        assert len([name for name in archive.namelist() if name.startswith('word/media/')]) == 1
    assert len(Document(output).inline_shapes) == 1


@pytest.mark.parametrize('size', [(2000, 10), (10, 2000)])
def test_image_fits_page_without_distortion(tmp_path, size):
    path = source(tmp_path, '```mermaid\ngraph TD\n  A --> B\n```')
    doc = Document()
    converter.configure_styles(doc)
    stub = render_stub([], png(*size))
    with patch('shutil.which', return_value='/tools/mmdc'), patch('subprocess.run', side_effect=stub):
        converter.add_markdown_file(doc, path)
    assert len(doc.inline_shapes) == 1
    shape = doc.inline_shapes[0]
    section = doc.sections[-1]
    assert shape.width <= section.page_width - section.left_margin - section.right_margin
    assert shape.height <= section.page_height - section.top_margin - section.bottom_margin
    assert shape.width / shape.height == pytest.approx(size[0] / size[1], rel=0.001)


def test_ordinary_markdown_needs_no_renderer(tmp_path):
    path = source(tmp_path, '# Heading\n```python\nprint(1)\n```\n- Item\n\n| A | B |\n| --- | --- |\n| 1 | 2 |')
    doc = Document()
    converter.configure_styles(doc)
    with patch('subprocess.run') as run:
        converter.add_markdown_file(doc, path)
    run.assert_not_called()
    assert any(p.text == 'print(1)' and p.style.name == 'Code Block' for p in doc.paragraphs)
    assert doc.tables[0].cell(1, 1).text == '2'


def test_missing_cli_reports_source_line(tmp_path):
    path = source(tmp_path, '# Heading\n```mermaid\ngraph TD\n```')
    doc = Document()
    converter.configure_styles(doc)
    with patch('shutil.which', return_value=None), pytest.raises(SystemExit, match=r'example.md:2.*Mermaid CLI'):
        converter.add_markdown_file(doc, path)


@pytest.mark.parametrize('failure', ['exit', 'timeout', 'missing', 'invalid'])
def test_render_errors_are_sanitized_and_cleaned_up(tmp_path, failure):
    path = source(tmp_path, '```mermaid\ngraph TD\n  A --> B\n```')
    doc = Document()
    converter.configure_styles(doc)
    paths = []

    def fail(command, **kwargs):
        paths.append(Path(command[command.index('-i') + 1]).parent)
        if failure == 'exit':
            raise subprocess.CalledProcessError(1, command, stderr=b'PRIVATE-DIAGRAM-CONTENT')
        if failure == 'timeout':
            raise subprocess.TimeoutExpired(command, 120, stderr=b'PRIVATE-DIAGRAM-CONTENT')
        if failure == 'invalid':
            Path(command[command.index('-o') + 1]).write_bytes(b'not an image')
        return subprocess.CompletedProcess(command, 0)

    with patch('shutil.which', return_value='/tools/mmdc'), patch('subprocess.run', side_effect=fail), \
            pytest.raises(SystemExit, match=r'example.md:1.*Mermaid') as error:
        converter.add_markdown_file(doc, path)
    assert 'PRIVATE-DIAGRAM-CONTENT' not in str(error.value)
    assert paths and all(not p.exists() for p in paths)


def test_unclosed_mermaid_is_not_silently_dropped(tmp_path):
    path = source(tmp_path, '```mermaid\ngraph TD\n  A --> B')
    with pytest.raises(SystemExit, match='Unclosed Mermaid'):
        converter.add_markdown_file(Document(), path)


def test_multiple_inputs_and_cli_override(tmp_path):
    path = source(tmp_path, '```mermaid\ngraph TD\n  A --> B\n```')
    args = argparse.Namespace(inputs=[str(path), str(path)], output=str(tmp_path / 'combined.docx'),
                              title=None, author=None, version=None, classification=None,
                              toc=False, mermaid_cli='/approved/mmdc')
    with patch('shutil.which', return_value='/approved/mmdc') as which, \
            patch('subprocess.run', side_effect=render_stub([])):
        output = converter.build_doc(args)
    assert which.call_args.args == ('/approved/mmdc',)
    assert len(Document(output).inline_shapes) == 2


def test_render_failure_preserves_existing_output(tmp_path):
    path = source(tmp_path, '```mermaid\ngraph TD\n```')
    output = tmp_path / 'existing.docx'
    original = Document()
    original.add_paragraph('Existing output')
    original.save(output)
    before = output.read_bytes()
    args = argparse.Namespace(inputs=[str(path)], output=str(output), title=None,
                              author=None, version=None, classification=None, toc=False)
    with patch('shutil.which', return_value=None), pytest.raises(SystemExit):
        converter.build_doc(args)
    assert output.read_bytes() == before


def test_shorter_fence_inside_code_is_preserved(tmp_path):
    path = source(tmp_path, '````text\n```mermaid\ngraph TD\n```\n````\nAfter')
    doc = Document()
    converter.configure_styles(doc)
    with patch('subprocess.run') as run:
        converter.add_markdown_file(doc, path)
    run.assert_not_called()
    assert doc.paragraphs[0].text == '```mermaid\ngraph TD\n```'
    assert doc.paragraphs[1].text == 'After'


@pytest.mark.skipif(not os.environ.get('MERMAID_SMOKE_CLI'),
                    reason='Set MERMAID_SMOKE_CLI for an approved local renderer')
def test_real_mermaid_smoke(tmp_path):
    path = source(tmp_path, '# Synthetic smoke test\n```mermaid\ngraph TD\n  A --> B\n```\nAfter')
    args = argparse.Namespace(inputs=[str(path)], output=str(tmp_path / 'smoke.docx'),
                              title=None, author=None, version=None, classification=None,
                              toc=False, mermaid_cli=os.environ['MERMAID_SMOKE_CLI'])
    output = converter.build_doc(args)
    doc = Document(output)
    assert len(doc.inline_shapes) == 1
    assert doc.paragraphs[-1].text == 'After'
