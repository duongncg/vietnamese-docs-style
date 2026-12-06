"""Tests for Design Profiles, centralized 11 Word Styles, TOC/captions/bibliography, charts, and format_docx."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

import build_docx
import design_profiles
import format_docx
import generate_docx
import validate_docx
import visual_charts


def test_three_design_profiles_and_eleven_centralized_styles():
    for profile_name in ('academic', 'administrative', 'professional'):
        prof = design_profiles.get_design_profile(profile_name)
        assert prof['id'] == profile_name
        doc = Document()
        build_docx.setup_document(doc, profile=profile_name)
        for style_name in build_docx.CORE_STYLE_NAMES:
            assert style_name in doc.styles, f'{style_name} missing in {profile_name}'
        assert doc.styles['Heading 1'].paragraph_format.keep_with_next is True
        assert doc.styles['Normal'].paragraph_format.widow_control is True

    # Ensure administrative does not leak professional colors
    admin_doc = Document()
    build_docx.setup_document(admin_doc, profile='administrative')
    assert admin_doc.styles['Heading 1'].font.color.rgb == RGBColor(0, 0, 0)

    # Regression guard: academic default printable width must stay 16.5 cm (2.5/2.0/2.5/2.5)
    acad_doc = Document()
    build_docx.setup_document(acad_doc, profile='academic')
    sec = acad_doc.sections[0]
    assert round(sec.left_margin.cm, 2) == 2.5
    assert round(sec.right_margin.cm, 2) == 2.0
    assert round(sec.top_margin.cm, 2) == 2.5
    assert round(sec.bottom_margin.cm, 2) == 2.5
    assert build_docx._printable_width_cm(acad_doc) == 16.5

    # Ensure professional applies consulting-navy primary color
    pro_doc = Document()
    build_docx.setup_document(pro_doc, profile='professional', palette='consulting-navy')
    assert pro_doc.styles['Heading 1'].font.color.rgb == RGBColor(0x1B, 0x36, 0x5D)


def test_toc_captions_heading_numbering_bibliography_and_charts(tmp_path: Path):
    chart_png = visual_charts.render_bar_chart(
        {
            'title': 'Hiệu năng theo cấu hình',
            'categories': ['Cấu hình A', 'Cấu hình B'],
            'series': [{'name': 'Độ chính xác (%)', 'values': [82.5, 96.4]}],
            'unit': '%',
        },
        tmp_path / 'chart.png',
    )
    diag_png = visual_charts.render_diagram(
        {
            'title': 'Kiến trúc hệ thống',
            'nodes': [
                {'id': 'n1', 'label': 'Tiếp nhận DOCX', 'layer': 0},
                {'id': 'n2', 'label': 'Kiểm định & Render', 'layer': 1},
            ],
            'edges': [{'from': 'n1', 'to': 'n2'}],
        },
        tmp_path / 'diagram.png',
    )
    assert chart_png.is_file() and chart_png.stat().st_size > 1000
    assert diag_png.is_file() and diag_png.stat().st_size > 1000

    spec = {
        'profile': 'professional',
        'palette': 'consulting-navy',
        'auto_heading_numbering': 'decimal',
        'title': 'Báo cáo Phân tích Kỹ thuật',
        'subtitle': 'Thử nghiệm hệ thống tài liệu tiếng Việt',
        'running_header': 'Báo cáo Kỹ thuật',
        'running_footer': 'Phòng Kỹ thuật',
        'page_numbers': True,
        'body': [
            {'type': 'toc', 'title': 'MỤC LỤC'},
            {'type': 'list_of_tables', 'title': 'DANH MỤC BẢNG'},
            {'type': 'list_of_figures', 'title': 'DANH MỤC HÌNH'},
            {'type': 'heading', 'level': 1, 'text': 'Tổng quan kiến trúc'},
            {'type': 'callout', 'title': 'Tóm tắt điều hành', 'text': 'Hệ thống đạt độ tin cậy 99.9%.', 'variant': 'info'},
            {'type': 'kpi_grid', 'items': [{'label': 'Uptime', 'value': '99.95%', 'delta': '+0.4%'}, {'label': 'P95', 'value': '42ms'}]},
            {'type': 'columns', 'columns': [{'title': 'Ưu điểm', 'text': 'Tốc độ cao'}, {'title': 'Rủi ro', 'text': 'Phụ thuộc font'}]},
            {'type': 'quote', 'text': 'Chất lượng bố cục quyết định trải nghiệm đọc.', 'attribution': 'Nhóm thiết kế'},
            {
                'type': 'table',
                'caption': 'So sánh thông số các mô hình',
                'source': 'Đo kiểm nội bộ 2026',
                'headers': ['Mô hình', 'Điểm', 'Ghi chú'],
                'rows': [['A', '85', 'Đạt chuẩn'], ['B', '96', 'Khuyến nghị']],
            },
            {'type': 'figure', 'path': str(chart_png), 'caption': 'Biểu đồ hiệu năng', 'source': 'Benchmark 2026'},
            {'type': 'math', 'latex': r'E = \frac{1}{n}\sum_{i=1}^{n}(y_i - \hat{y}_i)^2', 'number': '(1)'},
        ],
        'bibliography': {
            'style': 'ieee',
            'entries': [
                {'authors': 'Nguyễn Văn A', 'year': '2025', 'title': 'Xử lý tài liệu tiếng Việt', 'venue': 'Tạp chí CNTT'},
            ],
        },
    }
    out = tmp_path / 'pro_report.docx'
    generate_docx.generate_from_spec(spec, out)
    assert out.is_file()
    assert validate_docx.inspect_doc(out, profile='professional')['status'] == 'pass'

    doc = Document(str(out))
    instrs = ' '.join(
        (n.text or '')
        for _, _, el in validate_docx.story_parts(doc)
        for n in el.iter(qn('w:instrText'))
    )
    assert 'TOC \\o "1-3"' in instrs
    assert 'TOC \\h \\z \\c "Bảng"' in instrs
    assert 'TOC \\h \\z \\c "Hình"' in instrs
    assert 'SEQ Bảng' in instrs
    assert 'SEQ Hình' in instrs
    assert 'PAGE' in instrs
    assert doc.styles['Heading 1'].element.pPr.find(qn('w:numPr')) is not None


def test_format_docx_preserves_content_and_refuses_signed(tmp_path: Path):
    messy = Document()
    sec = messy.sections[0]
    sec.page_width, sec.page_height = Cm(21.59), Cm(27.94)  # US Letter
    p_title = messy.add_paragraph('BÁO CÁO NGHIÊN CỨU')
    p_title.style = messy.styles['Title']
    p_h1 = messy.add_paragraph()
    r_h1 = p_h1.add_run('1. Ðặt vấn đề')  # U+00D0 encoding error
    r_h1.bold = True
    r_h1.font.name = 'Arial'
    r_h1.font.color.rgb = RGBColor(0x17, 0x36, 0x5D)

    p_body = messy.add_paragraph()
    r_body = p_body.add_run('Nội dung nghiên cứu giữ nguyên 100% và công thức ')
    r_body.font.name = 'Calibri'
    r_body.font.size = Pt(11)
    build_docx.append_rich_text(p_body, '$x^2 + y^2 = z^2$')

    tbl = messy.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = 'STT'
    tbl.cell(0, 1).text = 'Hạng mục'
    tbl.cell(1, 0).text = '1'
    tbl.cell(1, 1).text = 'Kiểm thử bảo toàn'

    src_path = tmp_path / 'messy.docx'
    messy.save(str(src_path))

    dst_path = tmp_path / 'formatted.docx'
    rep = format_docx.format_document(src_path, dst_path, profile='academic', add_toc=True)
    assert rep['status'] == 'formatted'
    assert rep['content_preserved'] is True
    assert rep['stats']['encoding_fixes'] >= 1
    assert rep['stats']['math_count'] == 1
    assert validate_docx.inspect_doc(dst_path, profile='academic')['status'] == 'pass'

    # Signed DOCX must be refused
    signed_path = tmp_path / 'signed.docx'
    with zipfile.ZipFile(src_path, 'r') as zin, zipfile.ZipFile(signed_path, 'w') as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        zout.writestr('_xmlsignatures/sig1.xml', b'<Signature/>')
    with pytest.raises(ValueError, match='digitally signed'):
        format_docx.format_document(signed_path, tmp_path / 'out.docx', profile='academic')
