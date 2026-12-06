# Installation & Antigravity Integration Guide

## 1. Prerequisites
- **Python 3.10+** (tested on Python 3.12)
- **Optional PDF/PNG Renderers (for `vndocs render` and `vndocs qa`):**
  - **Cross-platform:** LibreOffice (`winget install TheDocumentFoundation.LibreOffice` on Windows, `brew install --cask libreoffice` on macOS, `sudo apt-get install -y libreoffice-writer fonts-liberation` on Ubuntu/Debian).
  - **Windows alternative:** Desktop Microsoft Word (automatically detected by `--renderer auto` / `--renderer word-win`).

## 2. Local CLI Installation (`vndocs`)

```bash
git clone https://github.com/bGiaHuy/vietnamese-docs-style.git
cd vietnamese-docs-style
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
python -m pip install -e ".[dev]"
vndocs doctor
```

## 3. Antigravity Integration

1. **Workspace Skill (Project-Specific):**
   Copy or extract the skill bundle (`vndocs package --output dist/vietnamese-docx.zip`) into `.agents/skills/vietnamese-docx/` inside your workspace, or open this repository directly as your Antigravity workspace (`SKILL.md` and `AGENTS.md` at root are discovered automatically).
2. **Global Skill (All Workspaces):**
   Extract `vietnamese-docx.zip` into `~/.gemini/config/skills/vietnamese-docx/`.
3. **Verify Integration:**
   Run `vndocs doctor` (or `python scripts/cli.py doctor`) to confirm `python-docx`, `lxml`, `PyMuPDF`, and your PDF renderer (`libreoffice` or `word_win_available`) are ready.

## 4. Choosing a Design Profile

| Profile | Use Case | Key Defaults |
| --- | --- | --- |
| `academic` | Báo cáo học phần, tiểu luận, đồ án, luận văn | A4, `Times New Roman` 13pt, `#000000`, `2.5/2.0/2.5/2.5 cm` (configurable) |
| `huce` | Đồ án, luận văn, báo cáo tốt nghiệp ĐH Xây dựng Hà Nội (HUCE) | A4, `Times New Roman` 13pt, `#000000`, `3.5/2.0/2.5/2.5 cm` (printable `15.5 cm`), justify, indent `1.27 cm`, spacing `1.5` (verify latest HUCE guideline) |
| `administrative` | Công văn, thông báo, tờ trình, quyết định (NĐ 30/2020/NĐ-CP) | A4, Quốc hiệu 2×2, `Nơi nhận:` + ký, lề NĐ30 (`3.0-3.5 / 1.5-2.0 / 2.0-2.5 cm`) |
| `professional` | Báo cáo quản trị, phân tích, kỹ thuật CNTT | A4, `Calibri` 11pt, palette `consulting-navy`, callout, KPI grid, biểu đồ/sơ đồ |
| `party` | Văn bản của Đảng (QĐ 399-QĐ/TW & HD 05-HD/VPTW) | A4, `Times New Roman` 14pt, giãn dòng `20pt` Exactly, lề `30/15/20/20 mm` |
| `office` / `proposal` / `minutes-general` | Tài liệu văn phòng, đề xuất, biên bản họp | A4, cấu trúc tối giản theo mục đích |

## 5. Common Workflows & Troubleshooting

- **Create DOCX from JSON:** `vndocs create spec.json out.docx --validate` (or override profile: `vndocs generate spec.json out_huce.docx --profile huce --validate`)
- **Override profile rules with `--config`:**
  ```bash
  vndocs generate spec.json out_huce.docx --profile huce --config custom-huce.json --validate
  # Example custom-huce.json:
  # {"profile": "huce", "margins_cm": {"left": [3.0, 3.0]}, "line_spacing": 1.3}
  ```
- **Reformat existing DOCX:** `vndocs format messy.docx clean.docx --profile academic --add-toc`
- **Run Visual QA:** `vndocs qa out.docx --profile academic --renderer auto --output-dir artifacts/qa --report-md artifacts/qa/qa.md`
- **Troubleshooting:**
  - *`status: not_checked` in Visual QA:* Neither LibreOffice nor Windows Word COM is available; install LibreOffice or pass `--renderer <path>`.
  - *`Encoding U+00D0` error:* Run `vndocs inspect src.docx --normalize-output clean.docx` or `vndocs format`.
  - *`Digitally signed` error:* Tools refuse to modify `_xmlsignatures/` DOCX files; export an unsigned copy first.
