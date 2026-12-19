"""List nesting tests; synthetic input only."""

from pathlib import Path
import sys

from docx import Document


SCRIPT = Path(__file__).parents[1] / 'scripts' / 'md_to_docx.py'
sys.path.insert(0, str(SCRIPT.parent))
import md_to_docx as converter  # noqa: E402


def convert(tmp_path, text):
    path = tmp_path / 'lists.md'
    path.write_text(text, encoding='utf-8')
    doc = Document()
    converter.configure_styles(doc)
    converter.add_markdown_file(doc, path)
    return [(p.style.name, p.text) for p in doc.paragraphs if p.text]


def test_nested_bullets_keep_their_level(tmp_path):
    assert convert(tmp_path, '- a\n  - a1\n    - a2\n- b\n') == [
        ('List Bullet', 'a'),
        ('List Bullet 2', 'a1'),
        ('List Bullet 3', 'a2'),
        ('List Bullet', 'b'),
    ]


def test_bullets_under_numbered_items_and_back(tmp_path):
    assert convert(tmp_path, '1. one\n   - sub\n2. two\n') == [
        ('List Number', 'one'),
        ('List Bullet 2', 'sub'),
        ('List Number', 'two'),
    ]


def test_depth_is_capped_at_three_levels(tmp_path):
    styles = [s for s, _ in convert(tmp_path, '- a\n  - b\n    - c\n      - d\n')]
    assert styles == ['List Bullet', 'List Bullet 2', 'List Bullet 3', 'List Bullet 3']


def test_other_block_resets_nesting(tmp_path):
    assert convert(tmp_path, '- a\n  - a1\n\npara\n  - c\n') == [
        ('List Bullet', 'a'),
        ('List Bullet 2', 'a1'),
        ('Normal', 'para'),
        ('List Bullet', 'c'),
    ]


def test_blank_line_inside_list_keeps_nesting(tmp_path):
    assert convert(tmp_path, '- a\n\n  - a1\n') == [
        ('List Bullet', 'a'),
        ('List Bullet 2', 'a1'),
    ]
