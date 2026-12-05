# Quy trình Document Visual QA

Luồng kiểm tra chất lượng thực tế trước khi bàn giao DOCX:

`DOCX` → `validate_docx` + kiểm tra OOXML → `render_docx` (PDF + PNG từng trang) → `visual_qa` phân tích bố cục → Sửa DOCX → Render & kiểm tra lại.

## Lệnh chạy nhanh
```bash
vndocs qa output.docx --profile academic --renderer auto --output-dir artifacts/qa --report-md artifacts/qa/qa.md
```
Trên Windows có Microsoft Word desktop (khi chưa cài LibreOffice), `--renderer auto` tự động dùng `word-win` (Word COM) và cập nhật `TOC`/`SEQ`/`PAGE` fields trong bộ nhớ trước khi xuất PDF.

## 11 nhóm lỗi được kiểm tra
1. `blank_page`: trang trắng không có nội dung hoặc tỷ lệ pixel phi trắng < 0.2%.
2. `table_overflow`: bảng hoặc hình khối tràn ra ngoài lề phải trang.
3. `clipped_content`: ảnh/nội dung có tọa độ nằm ngoài khung trang.
4. `orphan_heading`: tiêu đề nằm ở 12% cuối trang mà không có nội dung theo sau.
5. `detached_caption`: nhãn `Bảng` / `Hình` thiếu `keep_with_next` khiến bị tách khỏi bảng/ảnh.
6. `math_error`: còn sót LaTeX thô (`\frac`, `$$...$$`) hoặc node `<m:oMath>` rỗng.
7. `vietnamese_font_error`: lỗi `Ð`/`ð` (`U+00D0`/`U+00F0`) hoặc ký tự thay thế `\ufffd` trong PDF.
8. `excessive_whitespace`: trang nội dung giữa tài liệu phủ < 15% chiều cao khả dụng.
9. `header_footer_error`: trang bìa/trang 1 bị lọt số trang `1` khi đã bật `different_first_page_header_footer`.
10. `page_numbering_inconsistent`: số trang trích xuất không tăng dần hoặc bị nhảy lùi.
11. `toc_stale`: mục lục chưa cập nhật còn giữ chuỗi placeholder F9.

## Chính sách trung thực
Nếu môi trường không có cả LibreOffice lẫn Microsoft Word COM, `visual_qa` trả `status: "not_checked"`, `visual_checked: false` và liệt kê toàn bộ các mục trực quan vào `unchecked`. Không bao giờ tuyên bố đã kiểm tra trực quan khi chưa render và kiểm tra ảnh.
