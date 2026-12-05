# Báo cáo Chuyên nghiệp (Profile C: `professional`)

Dành cho báo cáo quản trị, phân tích kinh doanh, báo cáo kỹ thuật CNTT và tài liệu tư vấn (Modern Editorial / Consulting Report).

## Thông số mặc định
- **Khổ giấy & Lề:** A4 (`21.0 × 29.7 cm`), lề `2.2 / 2.0 / 2.2 / 2.2 cm`.
- **Typography:** `Calibri` `11pt` (có thể cấu hình `Arial`, `Segoe UI`, `DejaVu Sans`), giãn dòng `1.15`, `Title` `20pt`, `Heading 1` `15pt`, `Heading 2` `13pt`, `Heading 3` `11.5pt`.
- **Bảng màu (`palette`):**
  - `consulting-navy` (mặc định): Primary `#1B365D`, Accent `#2B6CB0`, Text `#1A202C`, Zebra `#F7FAFC`.
  - `emerald-exec`: Primary `#1D4044`, Accent `#2C7A7B`.
  - `slate-minimal`: Primary `#2D3748`, Accent `#4A5568`.

## Thành phần hỗ trợ trong JSON & Python (`build_docx`)
- **Callout (`type: "callout"`):** hộp nhấn mạnh `info` / `warn` / `success` với viền trái `3pt` và `cantSplit`.
- **KPI Dashboard (`type: "kpi_grid"`):** lưới thẻ chỉ số (`label`, `value`, `delta`) căn đều.
- **Biểu đồ & Sơ đồ (`type: "chart"`, `type: "diagram"`):** vẽ vector qua `scripts/visual_charts.py` bằng PyMuPDF hỗ trợ đầy đủ dấu tiếng Việt, tự động căn giữa và gắn caption `SEQ Hình`.
- **Bố cục nhiều cột (`type: "columns"`):** khối thẻ 2–3 cột song song (hoặc `set_section_columns` cho văn bản 2 cột).

> Không áp dụng `professional` cho văn bản hành chính NĐ 30/2020/NĐ-CP hoặc văn bản của Đảng.
