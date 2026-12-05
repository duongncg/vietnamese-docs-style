# Sample Reports & Visual QA Verification

Tất cả 7 tài liệu mẫu được tạo bằng `scripts/build_sample_reports.py` và kiểm tra trực quan qua `vndocs qa --renderer word-win` (Microsoft Word COM + PyMuPDF).

| # | Tài liệu | Profile | Trang | Trạng thái QA | Báo cáo QA |
| :-: | --- | --- | :-: | --- | --- |
| 1 | [`01-bao-cao-hoc-thuat.docx`](01-bao-cao-hoc-thuat.docx) | `academic` | 4 | `pass` (0 lỗi, 0 cảnh báo) | [`01-bao-cao-hoc-thuat.qa.md`](01-bao-cao-hoc-thuat.qa.md) |
| 2 | [`02-bao-cao-ky-thuat-cntt.docx`](02-bao-cao-ky-thuat-cntt.docx) | `professional` (`consulting-navy`) | 2 | `pass` (0 lỗi, 0 cảnh báo) | [`02-bao-cao-ky-thuat-cntt.qa.md`](02-bao-cao-ky-thuat-cntt.qa.md) |
| 3 | [`03-bao-cao-nhieu-bang.docx`](03-bao-cao-nhieu-bang.docx) | `professional` (`emerald-exec`) | 3 | `pass` (0 lỗi, 0 cảnh báo) | [`03-bao-cao-nhieu-bang.qa.md`](03-bao-cao-nhieu-bang.qa.md) |
| 4 | [`04-bao-cao-cong-thuc-toan-hoc.docx`](04-bao-cao-cong-thuc-toan-hoc.docx) | `academic` | 1 | `pass` (0 lỗi, 0 cảnh báo) | [`04-bao-cao-cong-thuc-toan-hoc.qa.md`](04-bao-cao-cong-thuc-toan-hoc.qa.md) |
| 5 | [`05-bao-cao-hinh-anh-so-do.docx`](05-bao-cao-hinh-anh-so-do.docx) | `professional` (`slate-minimal`) | 1 | `pass` (0 lỗi, 0 cảnh báo) | [`05-bao-cao-hinh-anh-so-do.qa.md`](05-bao-cao-hinh-anh-so-do.qa.md) |
| 6 | [`06-tai-lieu-dinh-dang-lai.docx`](06-tai-lieu-dinh-dang-lai.docx) (từ [`06-tai-lieu-goc-chua-dinh-dang.docx`](06-tai-lieu-goc-chua-dinh-dang.docx)) | `academic` (`vndocs format`) | 1 | `pass` (0 lỗi, 0 cảnh báo) | [`06-tai-lieu-dinh-dang-lai.qa.md`](06-tai-lieu-dinh-dang-lai.qa.md) |
| 7 | [`07-van-ban-hanh-chinh-nd30.docx`](07-van-ban-hanh-chinh-nd30.docx) | `administrative` (NĐ 30/2020) | 3 | `pass` (0 lỗi, 0 cảnh báo) | [`07-van-ban-hanh-chinh-nd30.qa.md`](07-van-ban-hanh-chinh-nd30.qa.md) |
