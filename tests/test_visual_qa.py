"""Tests for Document Visual QA pipeline (static + PDF/PNG defect detection & honesty guarantees)."""

from __future__ import annotations

from pathlib import Path
from unittest.mock import patch

import pymupdf
from docx import Document
from docx.shared import Cm

import build_docx
import render_docx
import visual_qa


def test_visual_qa_honest_not_checked_when_renderer_unavailable(tmp_path: Path):
    doc = Document()
    build_docx.setup_document(doc, profile='academic')
    build_docx.add_h1(doc, '1. Mở đầu')
    build_docx.add_body(doc, 'Nội dung hợp lệ tiếng Việt.')
    p = tmp_path / 'clean.docx'
    doc.save(str(p))

    with (
        patch('render_docx.find_renderer', return_value=None),
        patch('render_docx.find_word_win', return_value=None),
    ):
        rep = visual_qa.qa_document(p, profile='academic', renderer='auto')
    assert rep['visual_checked'] is False
    assert rep['status'] == 'not_checked'
    assert any('blank_page' in u for u in rep['unchecked'])


def test_visual_qa_detects_static_math_font_and_detached_caption(tmp_path: Path):
    doc = Document()
    build_docx.setup_document(doc, profile='academic')
    doc.add_paragraph('Ðoạn văn chứa lỗi encoding và công thức chưa biên dịch $$\\frac{a}{b}$$.')
    # Figure without keep_with_next followed by Hình 1: caption
    p_fig = doc.add_paragraph('Ảnh giả lập')
    p_fig._p.get_or_add_pPr()  # no keepNext
    p_cap_tbl = doc.add_paragraph('Bảng 1: Bảng thiếu keep_with_next')
    doc.add_table(rows=1, cols=2)
    assert p_cap_tbl is not None

    p = tmp_path / 'defects.docx'
    doc.save(str(p))

    with (
        patch('render_docx.find_renderer', return_value=None),
        patch('render_docx.find_word_win', return_value=None),
    ):
        rep = visual_qa.qa_document(p, profile='academic', renderer='auto')
    codes = {d['code'] for d in rep['defects']}
    assert 'vietnamese_font_error' in codes
    assert 'math_error' in codes
    assert 'detached_caption' in codes
    assert rep['status'] == 'fail'


def test_visual_qa_pdf_analysis_detects_blank_overflow_and_stale_toc(tmp_path: Path):
    doc = Document()
    build_docx.setup_document(doc, profile='academic')
    doc.sections[0].different_first_page_header_footer = True
    build_docx.add_toc(doc)
    docx_path = tmp_path / 'sample.docx'
    doc.save(str(docx_path))

    # Create synthetic PDF with: page 1 (stale TOC + page num 1), page 2 (blank), page 3 (overflow x1 > pw)
    pdf_path = tmp_path / 'sample.pdf'
    pdf = pymupdf.open()
    p1 = pdf.new_page(width=595, height=842)
    p1.insert_text((72, 100), '[TOC placeholder — F9 to update]')
    p1.insert_text((290, 810), '1')
    pdf.new_page(width=595, height=842)  # blank page 2
    p3 = pdf.new_page(width=595, height=842)
    p3.draw_rect(pymupdf.Rect(50, 100, 610, 200), color=(0, 0, 0), width=1.0)
    p3.insert_text((60, 120), 'Nội dung tràn lề')
    pdf.save(str(pdf_path))
    pdf.close()

    pngs = []
    with pymupdf.open(str(pdf_path)) as rdoc:
        for idx, page in enumerate(rdoc, start=1):
            out_png = tmp_path / f'page-{idx}.png'
            page.get_pixmap(matrix=pymupdf.Matrix(1.0, 1.0)).save(str(out_png))
            pngs.append(str(out_png))

    fake_render = {
        'status': 'rendered',
        'engine': 'mock-pdf',
        'pdf': str(pdf_path),
        'pages': pngs,
    }
    with patch('render_docx.render_doc', return_value=fake_render):
        rep = visual_qa.qa_document(docx_path, profile='academic', renderer='auto')

    codes = {d['code'] for d in rep['defects']}
    assert 'blank_page' in codes
    assert 'table_overflow' in codes
    assert 'toc_stale' in codes
    assert 'header_footer_error' in codes
    assert rep['visual_checked'] is True
    assert rep['status'] == 'fail'


def test_visual_qa_markdown_render():
    md = visual_qa.render_qa_markdown({
        'file': 'demo.docx',
        'profile': 'academic',
        'status': 'pass',
        'visual_checked': True,
        'renderer_engine': 'word-win',
        'summary': {'errors': 0, 'warnings': 0, 'page_count': 1},
        'pages': [{'page': 1, 'width_pt': 595.3, 'height_pt': 841.9, 'text_lines': 20, 'images': 0, 'max_x1_pt': 520.0, 'detected_page_number': 1, 'nonwhite_ratio': 0.12}],
        'defects': [],
        'unchecked': [],
    })
    assert 'Visual QA Report: `demo.docx`' in md
    assert '`pass`' in md
    assert render_docx.find_renderer is not None
    assert Cm(1).cm == 1.0
