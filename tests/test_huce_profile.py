"""Tests for the dedicated HUCE academic design profile and zero-regression guarantees."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm

import build_docx
import design_profiles
import document_rules
import format_docx
import generate_docx
import render_docx
import validate_docx
import visual_qa

REPO_ROOT = Path(__file__).resolve().parents[1]


def test_huce_profile_loads_and_matches_style_preset():
    assert 'huce' in design_profiles.list_profiles()
    assert 'huce' in document_rules.PROFILES

    prof = design_profiles.get_design_profile('huce')
    assert prof['id'] == 'huce'
    assert prof['page_cm'] == [21.0, 29.7]
    assert prof['margins_cm'] == {'left': 3.5, 'right': 2.0, 'top': 2.5, 'bottom': 2.5}
    assert prof['font'] == 'Times New Roman'
    assert prof['body_size_pt'] == 13
    assert prof['alignment'] == 'justify'
    assert prof['first_line_indent_cm'] == pytest.approx(1.27)
    assert prof['line_spacing'] == pytest.approx(1.5)

    rules = document_rules.load_rules('huce')
    assert rules['profile'] == 'huce'
    assert rules['font'] == 'Times New Roman'
    assert rules['color'] == '000000'
    assert rules['body_size_pt'] == 13
    assert rules['alignment'] == 'justify'
    assert rules['first_line_indent_cm'] == pytest.approx(1.27)
    assert rules['line_spacing'] == pytest.approx(1.5)
    assert rules['margins_cm'] == {
        'left': [3.5, 3.5],
        'right': [2.0, 2.0],
        'top': [2.5, 2.5],
        'bottom': [2.5, 2.5],
    }

    preset_path = REPO_ROOT / 'assets' / 'styles' / 'huce-default.json'
    assert preset_path.is_file()
    preset = json.loads(preset_path.read_text(encoding='utf-8'))
    assert preset['id'] == 'huce'
    assert preset['page_cm'] == [21.0, 29.7]
    assert preset['margins_cm'] == {'left': 3.5, 'right': 2.0, 'top': 2.5, 'bottom': 2.5}
    assert preset['printable_width_cm'] == pytest.approx(15.5)
    assert preset['font'] == 'Times New Roman'
    assert preset['body_size_pt'] == 13
    assert preset['alignment'] == 'justify'
    assert preset['first_line_indent_cm'] == pytest.approx(1.27)
    assert preset['line_spacing'] == pytest.approx(1.5)
    for style_name in build_docx.CORE_STYLE_NAMES:
        assert style_name in preset['styles']

    schema_path = REPO_ROOT / 'assets' / 'schemas' / 'document-input.schema.json'
    schema = json.loads(schema_path.read_text(encoding='utf-8'))
    assert 'huce' in schema['properties']['profile']['enum']


def test_huce_page_setup_margins_printable_width_and_typography():
    doc = Document()
    build_docx.setup_document(doc, profile='huce')
    sec = doc.sections[0]

    assert sec.page_width.cm == pytest.approx(21.0, abs=0.02)
    assert sec.page_height.cm == pytest.approx(29.7, abs=0.02)
    assert sec.left_margin.cm == pytest.approx(3.5, abs=0.02)
    assert sec.right_margin.cm == pytest.approx(2.0, abs=0.02)
    assert sec.top_margin.cm == pytest.approx(2.5, abs=0.02)
    assert sec.bottom_margin.cm == pytest.approx(2.5, abs=0.02)
    assert build_docx._printable_width_cm(doc) == pytest.approx(15.5, abs=0.02)

    normal = doc.styles['Normal']
    assert normal.font.name == 'Times New Roman'
    assert normal.font.size.pt == pytest.approx(13.0)
    assert normal.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
    assert normal.paragraph_format.first_line_indent.cm == pytest.approx(1.27, abs=0.02)
    assert normal.paragraph_format.line_spacing == pytest.approx(1.5)

    for non_indented in ('Title', 'Subtitle', 'Heading 1', 'Heading 2', 'Heading 3', 'Caption', 'Quote', 'Table Text', 'Equation'):
        assert non_indented in doc.styles
        fli = doc.styles[non_indented].paragraph_format.first_line_indent
        assert fli is not None and fli.cm == pytest.approx(0.0, abs=0.01)


def test_huce_config_override_margins_typography_and_cli(tmp_path: Path):
    override_cfg = {
        'profile': 'huce',
        'margins_cm': {'left': [3.0, 3.0]},
        'line_spacing': 1.3,
        'first_line_indent_cm': 1.0,
        'alignment': 'left',
    }
    cfg_path = tmp_path / 'huce-override.json'
    cfg_path.write_text(json.dumps(override_cfg, ensure_ascii=False), encoding='utf-8')

    spec = {
        'title': 'ĐỒ ÁN TỐT NGHIỆP',
        'body': [
            {'type': 'heading', 'level': 1, 'text': 'Chương 1. Mở đầu'},
            {'type': 'paragraph', 'text': 'Đoạn văn kiểm thử ghi đè cấu hình HUCE.'},
        ],
    }
    spec_path = tmp_path / 'spec.json'
    spec_path.write_text(json.dumps(spec, ensure_ascii=False), encoding='utf-8')

    out_docx = tmp_path / 'huce_override.docx'
    rc = generate_docx.main([
        str(spec_path),
        '-o', str(out_docx),
        '--profile', 'huce',
        '--config', str(cfg_path),
        '--validate',
    ])
    assert rc == 0
    assert out_docx.is_file()

    doc = Document(str(out_docx))
    sec = doc.sections[0]
    assert sec.left_margin.cm == pytest.approx(3.0, abs=0.02)
    assert sec.right_margin.cm == pytest.approx(2.0, abs=0.02)
    assert sec.top_margin.cm == pytest.approx(2.5, abs=0.02)
    assert sec.bottom_margin.cm == pytest.approx(2.5, abs=0.02)
    assert build_docx._printable_width_cm(doc) == pytest.approx(16.0, abs=0.02)

    body_p = [p for p in doc.paragraphs if 'Đoạn văn kiểm thử' in p.text][0]
    assert body_p.alignment == WD_ALIGN_PARAGRAPH.LEFT
    assert body_p.paragraph_format.first_line_indent.cm == pytest.approx(1.0, abs=0.02)
    assert body_p.paragraph_format.line_spacing == pytest.approx(1.3)

    assert validate_docx.main([str(out_docx), '--profile', 'huce', '--config', str(cfg_path)]) == 0

    reformatted = tmp_path / 'huce_reformatted.docx'
    assert format_docx.main([str(out_docx), str(reformatted), '--profile', 'huce', '--config', str(cfg_path)]) == 0
    assert validate_docx.inspect_doc(reformatted, profile='huce', config=cfg_path)['status'] == 'pass'

    with pytest.raises(ValueError):
        document_rules.load_rules('huce', {'alignment': 'diagonal'})
    with pytest.raises(ValueError):
        document_rules.load_rules('huce', {'first_line_indent_cm': -0.5})


def test_huce_docx_generation_tables_headers_footers_sections_and_validation(tmp_path: Path):
    spec = {
        'profile': 'huce',
        'auto_heading_numbering': 'chapter',
        'title': 'BÁO CÁO ĐỒ ÁN TỐT NGHIỆP',
        'subtitle': 'Trường Đại học Xây dựng Hà Nội',
        'running_header': 'Đồ án tốt nghiệp — HUCE',
        'page_numbers': True,
        'body': [
            {'type': 'toc', 'title': 'MỤC LỤC'},
            {'type': 'heading', 'level': 1, 'text': 'Tổng quan đề tài'},
            {'type': 'heading', 'level': 2, 'text': 'Mục tiêu nghiên cứu'},
            {'type': 'paragraph', 'text': 'Nội dung phân tích kết cấu bê tông cốt thép theo tiêu chuẩn thiết kế hiện hành.'},
            {
                'type': 'table',
                'caption': 'Thông số vật liệu thiết kế',
                'headers': ['STT', 'Vật liệu', 'Cường độ tính toán (MPa)', 'Ghi chú'],
                'rows': [
                    ['1', 'Bê tông B25', '14.5', 'Đạt yêu cầu'],
                    ['2', 'Thép CB400-V', '350.0', 'Cốt thép chịu lực'],
                ],
            },
            {'type': 'math', 'latex': r'M_{u} = R_{s} A_{s} \left(h_0 - \frac{x}{2}\right)', 'number': '(1.1)'},
        ],
    }
    out = tmp_path / 'huce_report.docx'
    generate_docx.generate_from_spec(spec, out)

    report = validate_docx.inspect_doc(out, profile='huce')
    assert report['status'] == 'pass'

    doc = Document(str(out))
    assert doc.sections[0].different_first_page_header_footer is True
    assert build_docx._printable_width_cm(doc) == pytest.approx(15.5, abs=0.02)

    body_p = [p for p in doc.paragraphs if 'Nội dung phân tích' in p.text][0]
    assert body_p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
    assert body_p.paragraph_format.first_line_indent.cm == pytest.approx(1.27, abs=0.02)
    assert body_p.paragraph_format.line_spacing == pytest.approx(1.5)

    # Table width must fit within 15.5 cm printable width
    tbl = doc.tables[0]
    tbl_w = int(tbl._tbl.tblPr.find(qn('w:tblW')).get(qn('w:w')))
    tbl_w_cm = tbl_w / build_docx.DXA_PER_CM
    assert tbl_w_cm <= 15.55

    # PAGE field in footer
    footer_instrs = [n.text or '' for n in doc.sections[0].footer._element.iter(qn('w:instrText'))]
    assert any('PAGE' in t for t in footer_instrs)

    # Multi-section landscape annex support
    doc.add_section(WD_SECTION_START.NEW_PAGE)
    doc.sections[1].page_width, doc.sections[1].page_height = Cm(29.7), Cm(21.0)
    multi_out = tmp_path / 'huce_multisection.docx'
    doc.save(multi_out)
    assert validate_docx.inspect_doc(multi_out, profile='huce')['status'] == 'pass'

    # Wrong margin must be flagged by huce validator
    bad_doc = Document(str(out))
    bad_doc.sections[0].left_margin = Cm(2.5)
    bad_out = tmp_path / 'huce_bad_margin.docx'
    bad_doc.save(bad_out)
    bad_report = validate_docx.inspect_doc(bad_out, profile='huce')
    assert bad_report['status'] == 'fail'
    assert any(iss['code'] == 'margin' for iss in bad_report['issues'])


def test_existing_profiles_unchanged_and_no_pagination_regression():
    for name in ('academic', 'office', 'proposal', 'minutes-general'):
        doc = Document()
        build_docx.setup_document(doc, profile=name)
        sec = doc.sections[0]
        assert sec.left_margin.cm == pytest.approx(2.5, abs=0.02)
        assert sec.right_margin.cm == pytest.approx(2.0, abs=0.02)
        assert sec.top_margin.cm == pytest.approx(2.5, abs=0.02)
        assert sec.bottom_margin.cm == pytest.approx(2.5, abs=0.02)
        assert build_docx._printable_width_cm(doc) == pytest.approx(16.5, abs=0.02)
        assert doc.styles['Normal'].font.name == 'Times New Roman'
        assert doc.styles['Normal'].font.size.pt == pytest.approx(13.0)
        assert doc.styles['Normal'].paragraph_format.line_spacing == pytest.approx(1.15)
        assert doc.styles['Normal'].paragraph_format.first_line_indent is None

    admin = document_rules.load_rules('administrative')
    assert admin['margins_cm'] == {'left': [3.0, 3.5], 'right': [1.5, 2.0], 'top': [2.0, 2.5], 'bottom': [2.0, 2.5]}
    assert admin['first_line_indent_cm'] == pytest.approx(1.0)

    party = document_rules.load_rules('party')
    assert party['body_size_pt'] == 14
    assert party['line_spacing_exact_pt'] == 20
    assert party['margins_cm'] == document_rules.PARTY_MARGINS_CM

    pro = design_profiles.get_design_profile('professional')
    assert pro['font'] == 'Calibri'
    assert pro['body_size_pt'] == 11
    assert pro['margins_cm'] == {'left': 2.2, 'right': 2.0, 'top': 2.2, 'bottom': 2.2}


@pytest.mark.skipif(not render_docx.find_renderer(), reason='LibreOffice not available')
def test_huce_and_academic_libreoffice_render_comparison(tmp_path: Path):
    import pymupdf

    common_body = [
        {'type': 'heading', 'level': 1, 'text': '1. Đặt vấn đề nghiên cứu'},
        {
            'type': 'paragraph',
            'text': 'Nghiên cứu phân tích ứng xử chịu uốn của dầm bê tông cốt thép sử dụng vật liệu cường độ cao trong điều kiện tải trọng lặp tại Việt Nam.',
        },
        {
            'type': 'table',
            'caption': 'Tổng hợp kết quả thí nghiệm mẫu dầm',
            'headers': ['Mẫu', 'Tải trọng nứt (kN)', 'Tải trọng phá hoại (kN)', 'Độ võng (mm)'],
            'rows': [
                ['D1', '42.5', '118.4', '14.2'],
                ['D2', '45.0', '124.8', '13.6'],
            ],
        },
    ]

    rendered_x0 = {}
    for prof in ('academic', 'huce'):
        docx_path = tmp_path / f'{prof}.docx'
        generate_docx.generate_from_spec({'profile': prof, 'title': 'BÁO CÁO KỸ THUẬT', 'body': common_body}, docx_path)
        res = render_docx.render_doc(docx_path, output_dir=tmp_path / f'out_{prof}', png=True)
        assert res['status'] == 'rendered'
        qa = visual_qa.qa_document(docx_path, profile=prof, output_dir=tmp_path / f'qa_{prof}', renderer=render_docx.find_renderer())
        assert qa['status'] in ('pass', 'pass_with_warnings')
        assert not any(d['code'] in ('table_overflow', 'clipped_content', 'blank_page') for d in qa['defects'])

        with pymupdf.open(res['pdf']) as pdf:
            words = pdf[0].get_text('words')
            body_words = [w for w in words if w[4] == 'Nghiên' or w[4] == 'cứu']
            assert body_words
            rendered_x0[prof] = body_words[0][0]

    # HUCE left margin (3.5 cm) is 1.0 cm (~28.35 pt) wider than academic (2.5 cm)
    delta_pt = rendered_x0['huce'] - rendered_x0['academic']
    assert 22.0 <= delta_pt <= 35.0
