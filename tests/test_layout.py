"""Front page, footer, language and table-of-contents tests; synthetic input only."""

import argparse
from pathlib import Path
import sys

import pytest
from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml.ns import qn
from docx.shared import Inches, Mm


SCRIPT = Path(__file__).parents[1] / 'scripts' / 'md_to_docx.py'
sys.path.insert(0, str(SCRIPT.parent))
import md_to_docx as converter  # noqa: E402


def build(tmp_path, text='# Intro\n\nBody\n', name='design-notes.md', **overrides):
    path = tmp_path / name
    path.write_text(text, encoding='utf-8')
    values = {'inputs': [str(path)], 'output': str(tmp_path / 'out.docx'), 'title': None, 'author': None,
              'version': None, 'classification': None, 'toc': False, 'mermaid_cli': 'mmdc',
              'date': '2026-12-19', 'paginate': 'off'}
    values.update(overrides)
    return Document(converter.build_doc(argparse.Namespace(**values)))


def footer_runs(section):
    return [r.text for r in section.footer.paragraphs[0].runs]


def footer_fields(section):
    return section.footer._element.xpath('.//w:fldSimple/@w:instr')


def toc_entries(doc):
    return [(p.style.name, p.text.split('\t')[0], p.text.split('\t')[-1])
            for p in doc.paragraphs if p.style.name.startswith('toc ')]


# --- Front page --------------------------------------------------------------------

def test_front_page_is_its_own_section_without_footer(tmp_path):
    doc = build(tmp_path, title='Design', author='Ada', version='2.0', classification='Internal')
    texts = [p.text for p in doc.paragraphs]
    assert texts[:5] == ['Design', 'Author: Ada', 'Version: 2.0', 'Classification: Internal', 'Date: 2026-12-19']
    assert doc.paragraphs[0].style.name == 'Title'
    front, body = doc.sections
    assert all(not p.text for p in front.footer.paragraphs)
    assert body._sectPr.xpath('./w:pgNumType/@w:start') == ['1']


def test_title_defaults_to_the_input_file_name(tmp_path):
    doc = build(tmp_path)
    assert doc.paragraphs[0].text == 'Design Notes'
    assert doc.core_properties.title == 'Design Notes'
    assert '\tDesign Notes\t' in footer_runs(doc.sections[1])


def test_no_front_page_keeps_one_section_with_footer(tmp_path):
    doc = build(tmp_path, title='Design', no_front_page=True)
    assert len(doc.sections) == 1
    assert doc.paragraphs[0].text == 'Design'
    assert footer_fields(doc.sections[0]) == [' PAGE ', ' SECTIONPAGES ']
    assert doc.sections[0]._sectPr.xpath('./w:pgNumType') == []


# --- Footer --------------------------------------------------------------------------

def test_footer_has_name_centred_and_page_x_of_y_right(tmp_path):
    doc = build(tmp_path, title='Design', classification='Internal')
    body = doc.sections[1]
    assert footer_runs(body) == ['Internal', '\tDesign\t', 'Page ', ' of ']
    assert footer_fields(body) == [' PAGE ', ' SECTIONPAGES ']
    width = body.page_width - body.left_margin - body.right_margin
    tabs = [(t.position, t.alignment) for t in body.footer.paragraphs[0].paragraph_format.tab_stops]
    assert tabs == [(width // 2, WD_TAB_ALIGNMENT.CENTER), (width, WD_TAB_ALIGNMENT.RIGHT)]
    assert len(doc.styles['Footer'].paragraph_format.tab_stops) == 0


@pytest.mark.parametrize('language, runs, tag', [
    ('nb', ['\tDoc\t', 'Side ', ' av '], 'nb-NO'),
    ('no', ['\tDoc\t', 'Side ', ' av '], 'nb-NO'),
    ('de-AT', ['\tDoc\t', 'Seite ', ' von '], 'de-AT'),
    ('sv_SE', ['\tDoc\t', 'Sida ', ' av '], 'sv-SE'),
    ('fi', ['\tDoc\t', 'Sivu ', '/'], 'fi-FI'),
])
def test_footer_and_proofing_follow_the_language(tmp_path, language, runs, tag):
    doc = build(tmp_path, title='Doc', language=language)
    assert footer_runs(doc.sections[1]) == runs
    assert doc.styles['Normal'].element.rPr.xpath('./w:lang/@w:val') == [tag]
    assert doc.settings.element.xpath('./w:themeFontLang/@w:val') == [tag]


def test_front_page_labels_follow_the_language(tmp_path):
    doc = build(tmp_path, title='Doc', author='Kari', language='nb')
    assert [p.text for p in doc.paragraphs[:3]] == ['Doc', 'Forfatter: Kari', 'Dato: 2026-12-19']


def test_unsupported_language_is_rejected(tmp_path):
    with pytest.raises(SystemExit, match="Unsupported --language 'xx'"):
        build(tmp_path, language='xx')


def test_every_language_has_every_string():
    keys = set(converter.LANGUAGES['en'])
    for code, strings in converter.LANGUAGES.items():
        assert set(strings) == keys, code
        assert '{page}' in strings['page'] and '{total}' in strings['page'], code


@pytest.mark.parametrize('paper, width, height', [(None, Mm(210), Mm(297)), ('a4', Mm(210), Mm(297)),
                                                  ('letter', Inches(8.5), Inches(11))])
def test_paper_size(tmp_path, paper, width, height):
    doc = build(tmp_path, paper=paper)
    twip = 635  # Word stores page size in twips; A4 (210 mm = 11905.5 twips) rounds
    for section in doc.sections:
        assert abs(section.page_width - width) <= twip and abs(section.page_height - height) <= twip


# --- Table of contents ---------------------------------------------------------------

TOC_TEXT = '# Alpha\n\n## Beta `code`\n\n### Gamma\n\n#### Delta\n\n# Epsilon\n'


def test_toc_lists_level_1_to_3_headings_with_links(tmp_path):
    doc = build(tmp_path, TOC_TEXT, toc=True)
    assert toc_entries(doc) == [('toc 1', 'Alpha', ''), ('toc 2', 'Beta code', ''),
                                ('toc 3', 'Gamma', ''), ('toc 1', 'Epsilon', '')]
    anchors = doc.element.body.xpath('.//w:hyperlink/@w:anchor')
    bookmarks = doc.element.body.xpath('.//w:bookmarkStart/@w:name')
    assert anchors and set(anchors) <= set(bookmarks)
    pagerefs = [t for t in doc.element.body.xpath('.//w:instrText/text()') if 'PAGEREF' in t]
    assert len(pagerefs) == 4


def test_toc_title_is_localised_and_not_an_entry(tmp_path):
    doc = build(tmp_path, TOC_TEXT, toc=True, language='nb')
    titles = [p for p in doc.paragraphs if p.style.name == 'TOC Heading']
    assert [p.text for p in titles] == ['Innholdsfortegnelse']
    assert 'Innholdsfortegnelse' not in [name for _, name, _ in toc_entries(doc)]


def test_toc_field_is_well_formed(tmp_path):
    doc = build(tmp_path, TOC_TEXT, toc=True)
    body = doc.element.body
    kinds = body.xpath('.//w:fldChar/@w:fldCharType')
    assert kinds.count('begin') == kinds.count('separate') == kinds.count('end') == 5  # TOC + 4 PAGEREF
    assert any('TOC \\o "1-3"' in t for t in body.xpath('.//w:instrText/text()'))
    depth = 0
    for kind in kinds:  # every field closes after it opens
        depth += {'begin': 1, 'separate': 0, 'end': -1}[kind]
        assert depth >= 0
    assert depth == 0


def test_toc_without_headings_is_still_a_valid_field(tmp_path):
    doc = build(tmp_path, 'Just text\n', toc=True)
    kinds = doc.element.body.xpath('.//w:fldChar/@w:fldCharType')
    assert kinds == ['begin', 'separate', 'end']


def test_toc_asks_word_to_update_fields(tmp_path):
    settings = build(tmp_path, TOC_TEXT, toc=True).settings.element
    tags = [child.tag for child in settings]
    assert settings.xpath('./w:updateFields/@w:val') == ['true']
    assert tags.index(qn('w:updateFields')) < tags.index(qn('w:compat'))  # schema order


def test_no_field_update_prompt_without_toc(tmp_path):
    assert build(tmp_path).settings.element.xpath('./w:updateFields') == []


def test_multiple_files_toc_includes_file_headings(tmp_path):
    second = tmp_path / 'second-part.md'
    second.write_text('# Inside\n', encoding='utf-8')
    path = tmp_path / 'first.md'
    path.write_text('# Start\n', encoding='utf-8')
    doc = build(tmp_path, toc=True, inputs=[str(path), str(second)])
    assert [name for _, name, _ in toc_entries(doc)] == ['First', 'Start', 'Second Part', 'Inside']


# --- Pagination ----------------------------------------------------------------------

def fake_layout(monkeypatch, pages_by_heading, count, encode=True):
    """Pretend LibreOffice rendered the document: map heading bookmarks to page indexes."""
    def paginate(path):
        doc = Document(path)
        pages = {}
        for paragraph in doc.paragraphs:
            names = paragraph._p.xpath('./w:bookmarkStart/@w:name')
            if names and paragraph.text in pages_by_heading:
                name = converter._destination_candidates(names[0])[1 if encode else 0]
                pages[name] = pages_by_heading[paragraph.text]
        return pages, count
    monkeypatch.setattr(converter, 'libreoffice_executable', lambda: '/usr/bin/soffice')
    monkeypatch.setattr(converter, 'paginate_with_libreoffice', paginate)


@pytest.mark.parametrize('encode', [True, False])
def test_pagination_writes_toc_numbers_and_footer_total(tmp_path, monkeypatch, encode):
    # Page indexes: 0 front page, 1 TOC, 2.. content. Body numbering starts at the TOC page.
    fake_layout(monkeypatch, {'Alpha': 2, 'Beta code': 2, 'Gamma': 3, 'Epsilon': 5}, count=6, encode=encode)
    doc = build(tmp_path, TOC_TEXT, toc=True, paginate='libreoffice')
    assert [number for _, _, number in toc_entries(doc)] == ['2', '2', '3', '5']
    assert doc.sections[1].footer._element.xpath('.//w:fldSimple[contains(@w:instr, "SECTIONPAGES")]//w:t/text()') \
        == ['5']


def test_pagination_without_front_page_counts_from_first_page(tmp_path, monkeypatch):
    fake_layout(monkeypatch, {'Alpha': 1, 'Beta code': 1, 'Gamma': 2, 'Epsilon': 3}, count=4)
    doc = build(tmp_path, TOC_TEXT, toc=True, paginate='libreoffice', no_front_page=True)
    assert [number for _, _, number in toc_entries(doc)] == ['2', '2', '3', '4']


def test_missing_destinations_warn_and_leave_numbers_for_word(tmp_path, monkeypatch, capsys):
    fake_layout(monkeypatch, {'Alpha': 2}, count=3)
    doc = build(tmp_path, TOC_TEXT, toc=True, paginate='libreoffice')
    assert [number for _, _, number in toc_entries(doc)] == ['2', '', '', '']
    assert '3 TOC page number(s) could not be calculated' in capsys.readouterr().err


def test_required_pagination_fails_without_libreoffice(tmp_path, monkeypatch):
    monkeypatch.setattr(converter.shutil, 'which', lambda name, **kwargs: None)
    with pytest.raises(SystemExit, match='Could not calculate page numbers: LibreOffice'):
        build(tmp_path, TOC_TEXT, toc=True, paginate='libreoffice')
    assert not (tmp_path / 'out.docx').exists()


def test_auto_pagination_without_libreoffice_warns_only_for_toc(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(converter, 'libreoffice_executable', lambda: None)
    build(tmp_path, paginate='auto')
    assert capsys.readouterr().err == ''
    build(tmp_path, TOC_TEXT, toc=True, paginate='auto')
    assert 'Word updates fields' in capsys.readouterr().err


def test_auto_pagination_survives_a_renderer_failure(tmp_path, monkeypatch, capsys):
    def broken(path):
        raise RuntimeError('LibreOffice could not render the document')
    monkeypatch.setattr(converter, 'libreoffice_executable', lambda: '/usr/bin/soffice')
    monkeypatch.setattr(converter, 'paginate_with_libreoffice', broken)
    doc = build(tmp_path, TOC_TEXT, toc=True, paginate='auto')
    assert len(toc_entries(doc)) == 4
    assert 'could not render' in capsys.readouterr().err


def test_destination_name_encoding_matches_libreoffice():
    assert converter._destination_candidates('_md_part_two') == ['_md_part_two', '5Fmd5Fpart5Ftwo']


# --- PDF export ----------------------------------------------------------------------

def run_main(monkeypatch, tmp_path, *argv):
    path = tmp_path / 'notes.md'
    path.write_text('# Notes\n', encoding='utf-8')
    monkeypatch.setattr(sys, 'argv', ['md_to_docx.py', str(path), '-o', str(tmp_path / 'out' / 'notes.docx'),
                                      '--paginate', 'off', *argv])
    converter.main()


def fake_renderer(monkeypatch, calls):
    def render(docx_path, pdf_path, options):
        calls.append((Path(docx_path).name, Path(pdf_path), options))
        Path(pdf_path).parent.mkdir(parents=True, exist_ok=True)
        Path(pdf_path).write_bytes(b'%PDF-1.7 fake')
    monkeypatch.setattr(converter, 'render_pdf', render)


def test_pdf_defaults_to_the_output_name(tmp_path, monkeypatch, capsys):
    calls = []
    fake_renderer(monkeypatch, calls)
    run_main(monkeypatch, tmp_path, '--pdf')
    assert calls == [('notes.docx', tmp_path / 'out' / 'notes.pdf', {'ExportBookmarks': True,
                                                                     'ExportLinksRelativeFsys': False})]
    assert 'notes.pdf' in capsys.readouterr().out


def test_pdf_custom_path(tmp_path, monkeypatch):
    calls = []
    fake_renderer(monkeypatch, calls)
    run_main(monkeypatch, tmp_path, '--pdf', str(tmp_path / 'print' / 'handout.pdf'))
    assert (tmp_path / 'print' / 'handout.pdf').is_file()


def test_no_pdf_unless_asked(tmp_path, monkeypatch):
    calls = []
    fake_renderer(monkeypatch, calls)
    run_main(monkeypatch, tmp_path)
    assert calls == []
    assert (tmp_path / 'out' / 'notes.docx').is_file()


def test_pdf_failure_keeps_the_docx_and_says_so(tmp_path, monkeypatch):
    monkeypatch.setattr(converter, 'libreoffice_executable', lambda: None)
    with pytest.raises(SystemExit, match=r'notes.docx was created, but the PDF was not: LibreOffice'):
        run_main(monkeypatch, tmp_path, '--pdf')
    assert (tmp_path / 'out' / 'notes.docx').is_file()
    assert not (tmp_path / 'out' / 'notes.pdf').exists()
