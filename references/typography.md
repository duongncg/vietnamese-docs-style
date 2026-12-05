# Hệ thống Typography & Word Styles Tập trung

Mọi tài liệu tạo mới hoặc định dạng lại đều dùng 11 Word Styles tập trung trong `scripts/build_docx.py` (`setup_styles`), tránh format thủ công rời rạc từng đoạn.

## 11 Word Styles chuẩn
1. `Normal`: văn bản chính, `widow_control = True`, `line_spacing = 1.15` (hoặc `20pt` Exactly cho `party`).
2. `Title`: tiêu đề tài liệu, `keep_with_next = True`.
3. `Subtitle`: phụ đề/mô tả ngắn dưới tiêu đề, `keep_with_next = True`.
4. `Heading 1`, `Heading 2`, `Heading 3`: phân cấp rõ ràng, luôn bật `keep_with_next = True` để không đứng lẻ cuối trang.
5. `Caption`: nhãn `Bảng X:` / `Hình X:` dùng field `SEQ` tự động.
6. `Quote`: trích dẫn thụt lề kèm viền trái.
7. `Table Text`: văn bản trong ô bảng (`line_spacing = 1.1`, `first_line_indent = 0`).
8. `Bibliography`: tài liệu tham khảo thụt lề treo `1.27 cm` (chuẩn IEEE hoặc APA).
9. `Equation`: đoạn chứa công thức toán học OMML (`space_before/after = 6pt`).

## Quy tắc font tiếng Việt
- Luôn khai báo đủ `w:rFonts` (`ascii`, `hAnsi`, `eastAsia`, `cs`) và xóa `themeFont` để tránh fallback sang font thiếu dấu tiếng Việt.
- Mặc định học thuật/hành chính: `Times New Roman`, `#000000`.
- Chuẩn hóa ký tự sai encoding `Ð` (`U+00D0` -> `Đ` `U+0110`) và `ð` (`U+00F0` -> `đ` `U+0111`).
