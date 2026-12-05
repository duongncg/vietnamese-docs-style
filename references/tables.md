# Thiết kế Bảng biểu Chuyên nghiệp

`build_docx.add_table` và `format_docx.format_document` áp dụng đồng bộ các quy tắc OOXML sau cho bảng dữ liệu:

1. **Độ rộng cột theo trọng số nội dung (`_auto_col_widths_cm`):** tự động tính từ độ dài hiển thị thực tế và từ dài nhất không ngắt được (kể cả công thức OMML), khóa `w:tblLayout="fixed"` và `w:tblGrid` để không cào bằng cột STT/Mã với cột mô tả.
2. **Lặp lại tiêu đề (`w:tblHeader`):** luôn bật cho hàng đầu tiên để bảng nhiều trang tự lặp tiêu đề ở đầu trang mới.
3. **Chống xé đôi hàng (`w:cantSplit`):** bật cho mọi hàng để một bản ghi không bị cắt ngang qua ranh giới trang.
4. **Cỡ chữ dễ đọc:** không nén chữ dưới `9pt` để nhồi nội dung.
5. **Phân tách theo Profile:**
   - `administrative`, `party`, `academic`: mặc định `Table Grid` trắng đen sắc nét khi in.
   - `professional`: hỗ trợ `header_fill` theo palette và `zebra` xen kẽ nhẹ (`#F7FAFC`), kèm `caption` (`keep_with_next = True` phía trên bảng) và `source` phía dưới bảng.
6. **Bảo vệ bảng bố cục (`[LAYOUT:...]`):** bảng Quốc hiệu, Nơi nhận, Chữ ký không viền không bị `format_docx` hay `layout-edit` ghi đè nhầm thành bảng dữ liệu.
