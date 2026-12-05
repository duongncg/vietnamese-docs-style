"""Reproducibly build the 7 Vietnamese DOCX sample reports and run format_docx on sample #6."""

from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.shared import Cm, Pt, RGBColor

try:
    from . import build_docx, format_docx, generate_docx
except ImportError:
    import build_docx
    import format_docx
    import generate_docx


def _build_messy_source_docx(path: Path) -> Path:
    """Create a realistic messy pre-existing DOCX (US Letter, Arial, blue headings, Ð encoding)."""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.59), Cm(27.94)  # US Letter
    sec.left_margin, sec.right_margin = Cm(2.54), Cm(2.54)

    p_title = doc.add_paragraph('BÁO CÁO KHẢO SÁT HỆ THỐNG LƯU TRỮ DỮ LIỆU')
    p_title.style = doc.styles['Title']

    for h_txt in (
        '1. Ðặt vấn đề và mục tiêu khảo sát',
        '1.1. Hiện trạng hạ tầng hiện tại',
        '2. Kết quả đo kiểm và đề xuất cải tiến',
    ):
        p = doc.add_paragraph()
        r = p.add_run(h_txt)
        r.bold = True
        r.font.name = 'Arial'
        r.font.size = Pt(14)
        r.font.color.rgb = RGBColor(0x17, 0x36, 0x5D)

    p_body = doc.add_paragraph()
    r1 = p_body.add_run(
        'Ðơn vị đã tiến hành đo kiểm băng thông đọc/ghi trên cụm máy chủ lưu trữ trong 14 ngày liên tục. '
        'Tốc độ truyền tải trung bình được mô hình hóa bởi công thức '
    )
    r1.font.name = 'Calibri'
    r1.font.size = Pt(11)
    build_docx.append_rich_text(p_body, '$R_{avg} = \\frac{1}{N}\\sum_{i=1}^{N} r_i$')
    r2 = p_body.add_run(' với sai số đo dưới 1,5%.')
    r2.font.name = 'Calibri'
    r2.font.size = Pt(11)

    tbl = doc.add_table(rows=4, cols=3)
    data = [
        ['STT', 'Cụm máy chủ', 'Thông lượng (MB/s)'],
        ['1', 'Node-Storage-01 (NVMe)', '2.450'],
        ['2', 'Node-Storage-02 (NVMe)', '2.380'],
        ['3', 'Node-Archive-03 (HDD)', '410'],
    ]
    for r_i, row_vals in enumerate(data):
        for c_i, val in enumerate(row_vals):
            cell_p = tbl.cell(r_i, c_i).paragraphs[0]
            run = cell_p.add_run(val)
            run.font.name = 'Arial'
            run.font.size = Pt(10)

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))
    return path


def build_all_samples(out_dir: str | Path = 'deliverables/sample-reports') -> list[dict[str, str]]:
    """Build all 7 sample DOCX documents into out_dir."""
    root = Path(out_dir)
    root.mkdir(parents=True, exist_ok=True)
    results: list[dict[str, str]] = []

    # 1. Academic Report
    spec_1 = {
        'profile': 'academic',
        'auto_heading_numbering': 'decimal',
        'title': 'BÁO CÁO NGHIÊN CỨU HỌC THUẬT: ĐÁNH GIÁ MÔ HÌNH NGÔN NGỮ CHO TIẾNG VIỆT',
        'subtitle': 'Áp dụng chuẩn định dạng học thuật A4, mục lục tự động, công thức OMML và trích dẫn IEEE',
        'cover_page': {
            'organization': 'KHOA CÔNG NGHỆ THÔNG TIN — BỘ MÔN KHOA HỌC DỮ LIỆU',
            'title': 'BÁO CÁO NGHIÊN CỨU HỌC THUẬT',
            'subtitle': 'Đánh giá hiệu năng mô hình xử lý văn bản tiếng Việt trên tập kiểm thử chuẩn hóa',
            'metadata_rows': [
                ['Chuyên đề', 'Xử lý Ngôn ngữ Tự nhiên (NLP)'],
                ['Nhóm thực hiện', 'Nhóm Nghiên cứu Tài liệu Số'],
                ['Phạm vi áp dụng', 'Tài liệu mô phỏng kiểm thử (Profile: academic)'],
            ],
            'location': 'Hà Nội',
            'year': '2026',
        },
        'running_header': 'Báo cáo nghiên cứu học thuật — Xử lý văn bản tiếng Việt',
        'page_numbers': True,
        'body': [
            {'type': 'toc', 'title': 'MỤC LỤC'},
            {'type': 'list_of_tables', 'title': 'DANH MỤC BẢNG'},
            {'type': 'list_of_figures', 'title': 'DANH MỤC HÌNH', 'page_break_after': True},
            {'type': 'heading', 'level': 1, 'text': 'Giới thiệu và mục tiêu nghiên cứu'},
            {'type': 'paragraph', 'text': 'Việc chuẩn hóa cấu trúc văn bản tiếng Việt đòi hỏi sự kết hợp giữa quy tắc trình bày nhất quán và khả năng bảo toàn ngữ nghĩa khi xử lý tự động.'},
            {'type': 'heading', 'level': 2, 'text': 'Phạm vi khảo sát'},
            {'type': 'bullet', 'items': [
                'Đánh giá độ chính xác nhận diện dấu thanh và ký tự Đ/đ.',
                'Kiểm tra tính ổn định phân trang khi có bảng nhiều dòng và công thức toán học.',
                'Đối chiếu khả năng cập nhật mục lục tự động từ Heading Styles.',
            ]},
            {'type': 'heading', 'level': 1, 'text': 'Phương pháp đánh giá và mô hình toán học'},
            {'type': 'paragraph', 'text': 'Hàm mục tiêu đánh giá chất lượng trình bày được tính dựa trên chỉ số F1 kết hợp độ lệch hình học $d_i$:'},
            {'type': 'math', 'latex': r'F_1 = \frac{2 \cdot P \cdot R}{P + R}, \quad L = \frac{1}{N}\sum_{i=1}^{N} d_i^2', 'number': '(1)'},
            {'type': 'heading', 'level': 1, 'text': 'Kết quả thực nghiệm'},
            {
                'type': 'table',
                'caption': 'Kết quả đối chiếu giữa cấu hình cơ sở và cấu hình chuẩn hóa',
                'source': 'Số liệu thực nghiệm mô phỏng (2026)',
                'headers': ['STT', 'Cấu hình thử nghiệm', 'F1 (%)', 'Lỗi bố cục'],
                'rows': [
                    ['1', 'Xuất mặc định không kiểm định', '74,2%', '12'],
                    ['2', 'Áp dụng Word Styles tập trung', '93,8%', '2'],
                    ['3', 'Styles + Visual QA tự động', '99,1%', '0'],
                ],
            },
            {
                'type': 'chart',
                'chart_kind': 'bar',
                'title': 'So sánh điểm F1 theo cấu hình',
                'caption': 'Mức cải thiện độ chính xác qua từng giai đoạn chuẩn hóa',
                'source': 'Dữ liệu thực nghiệm nội bộ',
                'categories': ['Mặc định', 'Word Styles', 'Styles + QA'],
                'series': [{'name': 'Điểm F1 (%)', 'values': [74.2, 93.8, 99.1]}],
                'unit': '%',
            },
        ],
        'bibliography': {
            'style': 'ieee',
            'entries': [
                {'authors': 'Nguyễn Văn An, Trần Thị Bình', 'year': '2025', 'title': 'Chuẩn hóa cấu trúc tài liệu tiếng Việt đa miền', 'venue': 'Hội nghị Quốc gia về CNTT'},
                {'authors': 'Lê Hoàng Minh', 'year': '2024', 'title': 'Kiểm định tự động bố cục trang in trong hệ thống xuất bản số', 'venue': 'Tạp chí Khoa học & Công nghệ'},
            ],
        },
    }
    p1 = root / '01-bao-cao-hoc-thuat.docx'
    generate_docx.generate_from_spec(spec_1, p1)
    results.append({'file': str(p1), 'profile': 'academic'})

    # 2. IT Technical Analysis Report (Profile C: professional)
    spec_2 = {
        'profile': 'professional',
        'palette': 'consulting-navy',
        'auto_heading_numbering': 'decimal',
        'title': 'BÁO CÁO PHÂN TÍCH KỸ THUẬT HỆ THỐNG XỬ LÝ TÀI LIỆU',
        'subtitle': 'Kiến trúc Microservices, hiệu năng xử lý bất đồng bộ và lộ trình tối ưu hóa Q3–Q4',
        'running_header': 'Báo cáo Phân tích Kỹ thuật CNTT',
        'running_footer': 'Khối Kỹ thuật Nền tảng',
        'page_numbers': True,
        'body': [
            {'type': 'callout', 'title': 'Tóm tắt điều hành (Executive Summary)', 'text': 'Sau khi nâng cấp hàng đợi xử lý bất đồng bộ và bộ nhớ đệm render PDF theo SHA-256, thời gian phản hồi P95 giảm 58% và tỷ lệ lỗi phân trang giảm về 0%.', 'variant': 'info'},
            {'type': 'kpi_grid', 'items': [
                {'label': 'Độ sẵn sàng (SLA)', 'value': '99,96%', 'delta': '+0,14% vs Q2'},
                {'label': 'Độ trễ P95', 'value': '420 ms', 'delta': '-58%'},
                {'label': 'Thông lượng', 'value': '1.850 req/s', 'delta': '+2,1x'},
                {'label': 'Tỷ lệ lỗi QA', 'value': '0,0%', 'delta': 'Đạt mục tiêu'},
            ]},
            {'type': 'heading', 'level': 1, 'text': 'Kiến trúc tổng thể hệ thống'},
            {'type': 'paragraph', 'text': 'Hệ thống được tách thành 3 tầng độc lập nhằm cô lập tác vụ phân tích OOXML với tác vụ render PDF/PNG tốn tài nguyên.'},
            {
                'type': 'diagram',
                'title': 'Sơ đồ luồng xử lý tài liệu 3 tầng',
                'caption': 'Kiến trúc phân tầng xử lý và kiểm định tài liệu DOCX',
                'source': 'Thiết kế kiến trúc nội bộ 2026',
                'nodes': [
                    {'id': 'gw', 'label': 'API Gateway & Security Guard', 'sublabel': 'Kiểm tra path, symlink, encoding', 'layer': 0},
                    {'id': 'eng', 'label': 'Document Design Engine', 'sublabel': '11 Word Styles + OMML + Charts', 'layer': 1},
                    {'id': 'qa', 'label': 'Visual QA & Render Cache', 'sublabel': 'Word COM / LibreOffice + PyMuPDF', 'layer': 2},
                ],
                'edges': [{'from': 'gw', 'to': 'eng', 'label': 'Spec đã xác thực'}, {'from': 'eng', 'to': 'qa', 'label': 'DOCX chuẩn hóa'}],
            },
            {'type': 'heading', 'level': 1, 'text': 'Phân tích hiệu năng và đánh đổi kỹ thuật'},
            {
                'type': 'chart',
                'chart_kind': 'bar',
                'title': 'Thời gian xử lý trung bình (ms) theo thành phần',
                'caption': 'So sánh độ trễ trước và sau tối ưu bộ nhớ đệm',
                'categories': ['Parse OOXML', 'Apply Styles', 'Render PDF', 'Visual QA'],
                'series': [
                    {'name': 'Trước tối ưu', 'values': [180, 240, 1450, 390]},
                    {'name': 'Sau tối ưu', 'values': [95, 110, 420, 165]},
                ],
                'unit': 'ms',
            },
            {'type': 'columns', 'columns': [
                {'title': 'Điểm mạnh kiến trúc', 'text': 'Cô lập hoàn toàn tiến trình render; kiểm tra bảo toàn 100% nội dung trước và sau định dạng.'},
                {'title': 'Rủi ro cần kiểm soát', 'text': 'Phụ thuộc font hệ thống khi render đa nền tảng; cần duy trì cache SHA-256.'},
            ]},
        ],
    }
    p2 = root / '02-bao-cao-ky-thuat-cntt.docx'
    generate_docx.generate_from_spec(spec_2, p2)
    results.append({'file': str(p2), 'profile': 'professional'})

    # 3. Multi-Table Report
    rows_big = [
        [str(i), f'MOD-{i:02d}', f'Phân hệ xử lý nghiệp vụ số {i} với mô tả chi tiết cấu hình và ràng buộc toàn vẹn dữ liệu', 'Hoạt động', f'{95 + (i % 5)},{i % 9}%']
        for i in range(1, 23)
    ]
    spec_3 = {
        'profile': 'professional',
        'palette': 'emerald-exec',
        'title': 'BÁO CÁO TỔNG HỢP DỮ LIỆU ĐA BẢNG BIỂU',
        'subtitle': 'Kiểm chứng lặp tiêu đề (tblHeader), chống xé đôi hàng (cantSplit) và chia cột theo trọng số',
        'page_numbers': True,
        'body': [
            {'type': 'heading', 'level': 1, 'text': '1. Danh mục 22 phân hệ vận hành (bảng nhiều trang)'},
            {
                'type': 'table',
                'caption': 'Danh sách theo dõi trạng thái 22 phân hệ nghiệp vụ',
                'source': 'Hệ thống giám sát tập trung 2026',
                'headers': ['STT', 'Mã', 'Mô tả phân hệ', 'Trạng thái', 'SLA'],
                'rows': rows_big,
            },
            {'type': 'heading', 'level': 1, 'text': '2. Phân bổ ngân sách hạ tầng theo quý'},
            {
                'type': 'table',
                'caption': 'Dự toán và thực chi hạ tầng CNTT (triệu đồng)',
                'headers': ['Hạng mục', 'Quý 1', 'Quý 2', 'Quý 3', 'Quý 4'],
                'rows': [
                    ['Máy chủ tính toán', '420', '450', '480', '510'],
                    ['Lưu trữ NVMe & Sao lưu', '180', '195', '210', '225'],
                    ['Bản quyền phần mềm', '150', '150', '165', '165'],
                ],
            },
            {'type': 'heading', 'level': 1, 'text': '3. Ma trận kiểm soát rủi ro'},
            {
                'type': 'table',
                'caption': 'Đánh giá rủi ro và biện pháp giảm thiểu',
                'headers': ['Mã rủi ro', 'Mô tả sự cố tiềm ẩn', 'Mức độ', 'Biện pháp kiểm soát'],
                'rows': [
                    ['RSK-01', 'Tràn lề bảng khi cột chứa chuỗi dài không có khoảng trắng', 'Cao', 'Khóa tblLayout=fixed và tính độ rộng tối thiểu theo từ dài nhất'],
                    ['RSK-02', 'Hàng bảng bị xé đôi qua ranh giới hai trang in', 'Trung bình', 'Bắt buộc bật w:cantSplit trên mọi hàng và w:tblHeader trên hàng tiêu đề'],
                    ['RSK-03', 'Nhảy sai số thứ tự bảng khi chèn thêm bảng mới', 'Thấp', 'Dùng trường SEQ Bảng tự động của Word'],
                ],
            },
        ],
    }
    p3 = root / '03-bao-cao-nhieu-bang.docx'
    generate_docx.generate_from_spec(spec_3, p3)
    results.append({'file': str(p3), 'profile': 'professional'})

    # 4. Math-Heavy Academic Report
    spec_4 = {
        'profile': 'academic',
        'auto_heading_numbering': 'decimal',
        'title': 'CHUYÊN ĐỀ TOÁN ỨNG DỤNG: TỐI ƯU HÓA VÀ GIẢI TÍCH SỐ',
        'subtitle': 'Biểu diễn công thức toán học Word OMML bản địa (phân số, tích phân, tổng, ma trận)',
        'page_numbers': True,
        'body': [
            {'type': 'heading', 'level': 1, 'text': 'Phương trình vi phân và tích phân'},
            {'type': 'paragraph', 'text': 'Xét hàm mật độ chuẩn $\\mathcal{N}(\\mu, \\sigma^2)$ trên tập số thực $\\mathbb{R}$, xác suất tích lũy trên đoạn $[a, b]$ được cho bởi:'},
            {'type': 'math', 'latex': r'P(a \le X \le b) = \int_{a}^{b} \frac{1}{\sigma\sqrt{2\pi}} e^{-\frac{(x-\mu)^2}{2\sigma^2}} \, dx', 'number': '(1)'},
            {'type': 'heading', 'level': 1, 'text': 'Chuỗi tổng và khai triển Taylor'},
            {'type': 'paragraph', 'text': 'Tại lân cận điểm $x_0$, hàm khả vi vô hạn $f(x)$ được xấp xỉ bởi đa thức bậc $n$ với phần dư $R_n(x)$:'},
            {'type': 'math', 'latex': r'f(x) = \sum_{k=0}^{n} \frac{f^{(k)}(x_0)}{k!}(x - x_0)^k + R_n(x)', 'number': '(2)'},
            {'type': 'heading', 'level': 1, 'text': 'Biểu diễn ma trận và hệ phương trình tuyến tính'},
            {'type': 'paragraph', 'text': 'Hệ phương trình $Ax = b$ với ma trận vuông $A \\in \\mathbb{R}^{2 \\times 2}$ có dạng:'},
            {'type': 'math', 'latex': r'\begin{pmatrix} a_{11} & a_{12} \\ a_{21} & a_{22} \end{pmatrix} \begin{pmatrix} x_1 \\ x_2 \end{pmatrix} = \begin{pmatrix} b_1 \\ b_2 \end{pmatrix}', 'number': '(3)'},
            {'type': 'heading', 'level': 1, 'text': 'Công thức nghiệm bậc hai tổng quát'},
            {'type': 'math', 'latex': r'x_{1,2} = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}', 'number': '(4)'},
        ],
    }
    p4 = root / '04-bao-cao-cong-thuc-toan-hoc.docx'
    generate_docx.generate_from_spec(spec_4, p4)
    results.append({'file': str(p4), 'profile': 'academic'})

    # 5. Visual Diagrams & Charts Report
    spec_5 = {
        'profile': 'professional',
        'palette': 'slate-minimal',
        'title': 'BÁO CÁO TRỰC QUAN HÓA DỮ LIỆU VÀ SƠ ĐỒ KIẾN TRÚC',
        'subtitle': 'Minh họa biểu đồ cột, biểu đồ đường đa chuỗi và sơ đồ khối phân tầng tiếng Việt',
        'page_numbers': True,
        'body': [
            {'type': 'heading', 'level': 1, 'text': '1. Xu hướng tăng trưởng người dùng theo quý'},
            {
                'type': 'chart',
                'chart_kind': 'line',
                'title': 'Tăng trưởng lượng tài liệu xử lý (nghìn tài liệu/tháng)',
                'caption': 'Biểu đồ đường so sánh hai kênh triển khai giai đoạn 2025–2026',
                'source': 'Thống kê hệ thống mô phỏng',
                'categories': ['Q1/25', 'Q2/25', 'Q3/25', 'Q4/25', 'Q1/26', 'Q2/26'],
                'series': [
                    {'name': 'Kênh Học thuật', 'values': [12, 18, 25, 31, 42, 54]},
                    {'name': 'Kênh Doanh nghiệp', 'values': [8, 14, 22, 35, 48, 63]},
                ],
                'y_label': 'Nghìn tài liệu',
            },
            {'type': 'heading', 'level': 1, 'text': '2. Sơ đồ luồng kiểm định chất lượng tài liệu'},
            {
                'type': 'diagram',
                'title': 'Quy trình kiểm định 4 bước trước bàn giao',
                'caption': 'Luồng xử lý khép kín đảm bảo không còn lỗi bố cục hoặc font tiếng Việt',
                'source': 'Quy chuẩn vận hành nội bộ',
                'nodes': [
                    {'id': 'inp', 'label': 'Đầu vào JSON / DOCX', 'sublabel': 'Kiểm tra an toàn & schema', 'layer': 0},
                    {'id': 'sty', 'label': 'Chuẩn hóa 11 Styles', 'sublabel': 'Áp Design Profile', 'layer': 1},
                    {'id': 'ren', 'label': 'Render PDF & PNG', 'sublabel': 'LibreOffice / Word COM', 'layer': 1},
                    {'id': 'rep', 'label': 'Báo cáo Visual QA', 'sublabel': 'Phát hiện 11 nhóm lỗi', 'layer': 2},
                ],
                'edges': [
                    {'from': 'inp', 'to': 'sty'},
                    {'from': 'sty', 'to': 'ren'},
                    {'from': 'ren', 'to': 'rep'},
                ],
            },
        ],
    }
    p5 = root / '05-bao-cao-hinh-anh-so-do.docx'
    generate_docx.generate_from_spec(spec_5, p5)
    results.append({'file': str(p5), 'profile': 'professional'})

    # 6. Pre-existing messy DOCX -> reformatted with vndocs format
    raw_6 = root / '06-tai-lieu-goc-chua-dinh-dang.docx'
    _build_messy_source_docx(raw_6)
    p6 = root / '06-tai-lieu-dinh-dang-lai.docx'
    format_docx.format_document(raw_6, p6, profile='academic', add_toc=True, page_numbers=True)
    results.append({'file': str(p6), 'profile': 'academic'})

    # 7. Administrative Document (Decree 30/2020/NĐ-CP)
    nd30_json = Path('assets/schemas/examples/nd30-dispatch.json')
    nd30_spec = json.loads(nd30_json.read_text(encoding='utf-8-sig'))
    p7 = root / '07-van-ban-hanh-chinh-nd30.docx'
    generate_docx.generate_from_spec(nd30_spec, p7)
    results.append({'file': str(p7), 'profile': 'administrative'})

    return results


if __name__ == '__main__':
    built = build_all_samples()
    print(json.dumps(built, ensure_ascii=False, indent=2))
