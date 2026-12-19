"""Conversion fidelity tests; synthetic input only."""

import argparse
from pathlib import Path
import struct
import sys
import zlib

import pytest
from docx import Document


SCRIPT = Path(__file__).parents[1] / 'scripts' / 'md_to_docx.py'
sys.path.insert(0, str(SCRIPT.parent))
import md_to_docx as converter  # noqa: E402

HYPERLINK = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'


def png(width=40, height=20):
    def chunk(kind, data):
        return (struct.pack('!I', len(data)) + kind + data
                + struct.pack('!I', zlib.crc32(kind + data)))
    return (b'\x89PNG\r\n\x1a\n'
            + chunk(b'IHDR', struct.pack('!2I5B', width, height, 8, 2, 0, 0, 0))
            + chunk(b'IDAT', zlib.compress((b'\0' + b'\xff' * width * 3) * height))
            + chunk(b'IEND', b''))


def write(tmp_path, text, name='doc.md'):
    path = tmp_path / name
    path.write_text(text, encoding='utf-8')
    return path


def convert(tmp_path, text, **kwargs):
    doc = Document()
    converter.configure_styles(doc)
    converter.add_markdown_file(doc, write(tmp_path, text), **kwargs)
    return doc


def paragraphs(doc):
    return [(p.style.name, p.text) for p in doc.paragraphs if p.text]


def num_id(paragraph):
    return paragraph._p.pPr.numPr.numId.val


def start_value(doc, nid):
    num = doc.part.numbering_part.element.num_having_numId(nid)
    return int(num.xpath('./w:lvlOverride/w:startOverride/@w:val')[0])


def hyperlink_targets(doc):
    return [r.target_ref for r in doc.part.rels.values() if r.reltype == HYPERLINK]


def args(tmp_path, inputs, **overrides):
    values = {'inputs': [str(p) for p in inputs], 'output': str(tmp_path / 'out.docx'), 'title': None,
              'author': None, 'version': None, 'classification': None, 'toc': False, 'mermaid_cli': 'mmdc'}
    values.update(overrides)
    return argparse.Namespace(**values)


# --- Numbered lists ---------------------------------------------------------------

def test_separate_numbered_lists_restart_at_one(tmp_path):
    doc = convert(tmp_path, '1. a\n2. b\n\nText\n\n1. x\n2. y\n')
    a, b, _, x, y = doc.paragraphs
    assert num_id(a) == num_id(b)
    assert num_id(x) == num_id(y) != num_id(a)
    assert start_value(doc, num_id(a)) == 1
    assert start_value(doc, num_id(x)) == 1


def test_numbered_list_keeps_its_start_value(tmp_path):
    doc = convert(tmp_path, '5. five\n6. six\n')
    assert start_value(doc, num_id(doc.paragraphs[0])) == 5
    assert num_id(doc.paragraphs[0]) == num_id(doc.paragraphs[1])


def test_nested_numbered_list_restarts_under_each_parent(tmp_path):
    doc = convert(tmp_path, '1. a\n   1. x\n2. b\n   1. y\n')
    a, x, b, y = doc.paragraphs
    assert num_id(a) == num_id(b)
    assert num_id(x) != num_id(y)
    assert [p.style.name for p in (a, x, b, y)] == ['List Number', 'List Number 2', 'List Number', 'List Number 2']


# --- List continuation --------------------------------------------------------------

def test_continuation_line_stays_in_the_item(tmp_path):
    doc = convert(tmp_path, '- a\n  more about a\n  - a1\n')
    assert paragraphs(doc) == [('List Bullet', 'a more about a'), ('List Bullet 2', 'a1')]


def test_lazy_continuation_line_stays_in_the_item(tmp_path):
    doc = convert(tmp_path, '- a\nlazy text\n- b\n')
    assert paragraphs(doc) == [('List Bullet', 'a lazy text'), ('List Bullet', 'b')]


def test_indented_paragraph_after_blank_continues_the_list(tmp_path):
    doc = convert(tmp_path, '1. one\n\n   more about one\n2. two\n')
    one, more, two = doc.paragraphs
    assert (more.style.name, more.text) == ('List Continue', 'more about one')
    assert num_id(one) == num_id(two)


# --- Paragraphs and quotes ----------------------------------------------------------

def test_soft_wrapped_lines_form_one_paragraph(tmp_path):
    doc = convert(tmp_path, 'This tool converts\nMarkdown into Word.\n\nSecond paragraph.\n')
    assert paragraphs(doc) == [('Normal', 'This tool converts Markdown into Word.'),
                               ('Normal', 'Second paragraph.')]


def test_hard_line_breaks_are_kept(tmp_path):
    doc = convert(tmp_path, 'line one  \nline two\\\nline three\n')
    assert paragraphs(doc) == [('Normal', 'line one\nline two\nline three')]


def test_multi_line_blockquote_is_one_quote_paragraph(tmp_path):
    doc = convert(tmp_path, '> quoted line one\n> quoted line two\n>\n> next quote paragraph\n')
    assert paragraphs(doc) == [('Quote', 'quoted line one quoted line two'),
                               ('Quote', 'next quote paragraph')]


def test_paragraph_stops_at_next_block(tmp_path):
    doc = convert(tmp_path, 'Intro text\n# Heading\n- item\n')
    assert paragraphs(doc) == [('Normal', 'Intro text'), ('Heading 1', 'Heading'), ('List Bullet', 'item')]


# --- Headings --------------------------------------------------------------------

def test_heading_renders_inline_markdown(tmp_path):
    doc = convert(tmp_path, '## The `parse()` function\n')
    heading = doc.paragraphs[0]
    assert heading.text == 'The parse() function'
    code = [run for run in heading.runs if run.text == 'parse()']
    assert code[0].font.name == 'Consolas'
    assert code[0].font.size is None  # inherits the heading size instead of 9 pt


def test_heading_link_and_closing_hashes(tmp_path):
    doc = convert(tmp_path, '## See [API](https://example.com/api)\n### Title ##\n# C#\n')
    assert [p.text for p in doc.paragraphs] == ['See API', 'Title', 'C#']
    assert hyperlink_targets(doc) == ['https://example.com/api']


def test_utf8_bom_does_not_break_first_heading(tmp_path):
    path = tmp_path / 'bom.md'
    path.write_bytes('\ufeff# Title\nBody\n'.encode('utf-8'))
    doc = Document()
    converter.configure_styles(doc)
    converter.add_markdown_file(doc, path)
    assert paragraphs(doc) == [('Heading 1', 'Title'), ('Normal', 'Body')]


# --- Links -----------------------------------------------------------------------

def test_link_with_parentheses_in_url(tmp_path):
    doc = convert(tmp_path, '[Foo](https://en.wikipedia.org/wiki/Foo_(bar)) after\n')
    assert hyperlink_targets(doc) == ['https://en.wikipedia.org/wiki/Foo_(bar)']
    assert doc.paragraphs[0].text == 'Foo after'


def test_link_title_is_not_part_of_the_url(tmp_path):
    doc = convert(tmp_path, '[x](https://a.com "Home") and [y](<https://b.com/a b>)\n')
    assert hyperlink_targets(doc) == ['https://a.com', 'https://b.com/a b']
    assert doc.paragraphs[0].text == 'x and y'


def test_anchor_link_points_at_heading_bookmark(tmp_path):
    doc = convert(tmp_path, 'Jump to [two](#section-two).\n\n## Section Two\n')
    assert hyperlink_targets(doc) == []
    anchor = doc.element.body.xpath('.//w:hyperlink/@w:anchor')
    bookmarks = doc.element.body.xpath('.//w:bookmarkStart/@w:name')
    assert anchor == [converter.bookmark_name('section-two')]
    assert anchor[0] in bookmarks


def test_duplicate_headings_get_unique_bookmarks(tmp_path):
    doc = convert(tmp_path, '## Notes\n## Notes\n')
    names = doc.element.body.xpath('.//w:bookmarkStart/@w:name')
    ids = doc.element.body.xpath('.//w:bookmarkStart/@w:id')
    assert names == [converter.bookmark_name('notes'), converter.bookmark_name('notes-1')]
    assert len(set(ids)) == 2


def test_long_bookmark_names_fit_word_limit():
    name = converter.bookmark_name('a-' * 60)
    assert len(name) <= 40 and name.startswith('_md_')
    assert name != converter.bookmark_name('a-' * 61)


def test_unclosed_link_is_plain_text(tmp_path):
    doc = convert(tmp_path, 'see [x](broken and more\n')
    assert doc.paragraphs[0].text == 'see [x](broken and more'
    assert hyperlink_targets(doc) == []


# --- Images ----------------------------------------------------------------------

def test_local_image_is_embedded_with_alt_text(tmp_path):
    (tmp_path / 'docs').mkdir()
    (tmp_path / 'docs' / 'arch.png').write_bytes(png())
    doc = convert(tmp_path, 'See ![Architecture](docs/arch.png) here\n')
    assert len(doc.inline_shapes) == 1
    assert doc.element.body.xpath('.//wp:docPr/@descr') == ['Architecture']
    assert doc.paragraphs[0].text == 'See  here'


def test_large_image_is_scaled_to_page_width(tmp_path):
    (tmp_path / 'wide.png').write_bytes(png(width=5000, height=100))
    doc = convert(tmp_path, '![wide](wide.png)\n')
    section = doc.sections[-1]
    assert doc.inline_shapes[0].width <= section.page_width - section.left_margin - section.right_margin


@pytest.mark.parametrize('target, reason', [
    ('https://example.com/a.png', 'remote images are not downloaded'),
    ('missing.png', 'file not found'),
    ('../outside.png', "outside the Markdown file's folder"),
])
def test_unembeddable_image_leaves_visible_placeholder_and_warning(tmp_path, capsys, target, reason):
    (tmp_path / 'outside.png').write_bytes(png())
    sub = tmp_path / 'sub'
    sub.mkdir()
    path = sub / 'doc.md'
    path.write_text(f'![diagram]({target})\n', encoding='utf-8')
    doc = Document()
    converter.configure_styles(doc)
    converter.add_markdown_file(doc, path)
    assert len(doc.inline_shapes) == 0
    assert doc.paragraphs[0].text == f'[Image not embedded: diagram ({reason})]'
    assert reason in capsys.readouterr().err


def test_non_image_file_is_not_embedded(tmp_path, capsys):
    (tmp_path / 'notes.png').write_text('not really a png', encoding='utf-8')
    doc = convert(tmp_path, '![n](notes.png)\n')
    assert len(doc.inline_shapes) == 0
    assert 'unsupported image format' in capsys.readouterr().err


# --- Tables ----------------------------------------------------------------------

def table_cells(doc):
    return [[cell.text for cell in row.cells] for row in doc.tables[0].rows]


def test_minimal_gfm_delimiter_row_is_a_table(tmp_path):
    doc = convert(tmp_path, '|a|b|\n|-|:-:|\n|1|2|\n')
    assert table_cells(doc) == [['a', 'b'], ['1', '2']]


def test_escaped_pipes_and_pipes_in_code_stay_in_their_cell(tmp_path):
    doc = convert(tmp_path, '| expr | note |\n| --- | --- |\n| a \\| b | `x|y` |\n')
    assert table_cells(doc) == [['expr', 'note'], ['a | b', 'x|y']]


def test_short_and_long_rows_are_normalised_to_header_width(tmp_path):
    doc = convert(tmp_path, '| a | b |\n| - | - |\n| 1 |\n| 1 | 2 | 3 |\n')
    assert table_cells(doc) == [['a', 'b'], ['1', ''], ['1', '2']]


def test_mismatched_delimiter_is_not_a_table(tmp_path):
    doc = convert(tmp_path, '| a | b |\n| - |\n')
    assert doc.tables == []


# --- Metadata --------------------------------------------------------------------

def test_metadata_without_title_is_still_written(tmp_path):
    out = converter.build_doc(args(tmp_path, [write(tmp_path, 'Body\n')], classification='Confidential',
                                   no_front_page=True))
    doc = Document(out)
    assert doc.paragraphs[0].text == 'Classification: Confidential'
    assert doc.core_properties.category == 'Confidential'


def test_core_properties_come_from_arguments(tmp_path):
    out = converter.build_doc(args(tmp_path, [write(tmp_path, 'Body\n')], title='Design',
                                   author='Ada', version='1.2'))
    props = Document(out).core_properties
    assert (props.title, props.author, props.version) == ('Design', 'Ada', '1.2')
    assert 'python-docx' not in (props.author, props.comments, props.last_modified_by)


def test_no_template_author_without_arguments(tmp_path):
    props = Document(converter.build_doc(args(tmp_path, [write(tmp_path, 'Body\n')]))).core_properties
    assert props.author == '' and props.comments == ''


# --- Secret detection --------------------------------------------------------------

@pytest.mark.parametrize('text, name', [
    ('-----BEGIN ENCRYPTED PRIVATE KEY-----', 'private-key'),
    ('-----BEGIN PGP PRIVATE KEY BLOCK-----', 'private-key'),
    ('-----BEGIN RSA PRIVATE KEY-----', 'private-key'),
    ('postgres://admin:S3cr3tPass@db:5432/app', 'url-credentials'),
    ('token ghp_' + 'a' * 36, 'github-token'),
    ('github_pat_' + 'A1_' * 10, 'github-token'),
    ('AKIA' + 'ABCDEFGHIJKLMNOP', 'aws-access-key'),
    ('password = "hunter2hunter2"', 'credential-assignment'),
    ('{"api_key": "abcdef123456"}', 'credential-assignment'),
    ('Authorization: Bearer abcdefghijklmnop1234', 'bearer-token'),
])
def test_secret_patterns_are_detected(text, name):
    assert (1, name) in converter.find_possible_secrets(text)


@pytest.mark.parametrize('text', [
    'password = os.environ.get("DB_PASSWORD")',
    'client_secret: ${CLIENT_SECRET}',
    'api_key = <your-api-key>',
    'postgres://admin:${DB_PASS}@db/app',
    'The password must be at least 12 characters.',
    'See https://example.com/path for details.',
])
def test_references_and_prose_are_not_secrets(text):
    assert converter.find_possible_secrets(text) == []


def test_secret_error_names_line_and_pattern_but_not_value(tmp_path):
    with pytest.raises(SystemExit) as error:
        convert(tmp_path, '# Runbook\n\nConnect: postgres://admin:S3cr3tPass@db/app\n')
    message = str(error.value)
    assert 'doc.md:3: url-credentials' in message
    assert 'S3cr3tPass' not in message
    assert '--allow-secret' in message


def test_allow_secret_skips_only_that_pattern(tmp_path):
    text = 'Connect: postgres://admin:S3cr3tPass@db/app\n'
    doc = convert(tmp_path, text, allow_secrets=['url-credentials'])
    assert 'postgres://' in doc.paragraphs[0].text
    with pytest.raises(SystemExit):
        convert(tmp_path, text, allow_secrets=['aws-access-key'])


def test_contains_possible_secret_is_backwards_compatible():
    assert converter.contains_possible_secret('AKIAABCDEFGHIJKLMNOP') == ['aws-access-key']
    assert converter.contains_possible_secret('nothing here') == []
