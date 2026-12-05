"""Automated DOCX Visual QA pipeline: OOXML validation + PDF/PNG rendering + layout defect detection."""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from typing import Any

import pymupdf
from docx import Document
from docx.oxml.ns import qn

try:
    from . import document_rules, docx_package, inspect_docx, render_docx, validate_docx
except ImportError:
    import document_rules
    import docx_package
    import inspect_docx
    import render_docx
    import validate_docx

M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
_RAW_LATEX_RE = re.compile(
    r'(?:\$\$[^$]+\$\$|\\\[[^\]]+\\\]|\\(?:frac|sum|int|sqrt|alpha|beta|gamma|sigma|partial|infty)\b)'
)
_CAPTION_LINE_RE = re.compile(r'^(?:Hình|Bảng)\s+\d+\s*:', re.IGNORECASE)
_PAGE_NUM_ONLY_RE = re.compile(r'^(?:Trang\s+)?(\d+)(?:\s*/\s*\d+)?$', re.IGNORECASE)

VISUAL_CHECKS = [
    'blank_page',
    'table_overflow',
    'clipped_content',
    'orphan_heading',
    'detached_caption',
    'excessive_whitespace',
    'header_footer_error',
    'page_numbering_inconsistent',
    'toc_stale',
]


def _extract_heading_texts(doc: Document) -> list[str]:
    headings: list[str] = []
    for p in doc.paragraphs:
        sname = (p.style.name if p.style is not None else '') or ''
        txt = (p.text or '').strip()
        if txt and sname.startswith('Heading '):
            headings.append(txt)
    return headings


def _check_static_ooxml(filepath: Path, doc: Document, profile: str) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    defects: list[dict[str, Any]] = []
    insp = inspect_docx.inspect_file(filepath)

    # 1. Vietnamese encoding / font issues
    for enc in insp.get('encoding_issues', []):
        defects.append({
            'code': 'vietnamese_font_error',
            'severity': 'error',
            'location': enc.get('location', 'document'),
            'message': f"{enc.get('found')} should be {enc.get('suggestion')} ({enc.get('count')}x)",
        })

    # 2. Untrusted prompt-injection patterns warning
    for warn in insp.get('untrusted_instruction_warnings', []):
        defects.append({
            'code': 'untrusted_instruction_warning',
            'severity': 'warning',
            'location': warn.get('location', 'document'),
            'message': f"Suspicious instruction-like text ({warn.get('pattern')}): {warn.get('match')}",
        })

    # 3. Unconverted raw LaTeX or empty OMML nodes
    omath_tag = f'{{{M_NS}}}oMath'
    for idx, p in enumerate(doc.paragraphs, start=1):
        txt = ''.join(t.text or '' for t in p._p.iter(qn('w:t')))
        if _RAW_LATEX_RE.search(txt):
            defects.append({
                'code': 'math_error',
                'severity': 'error',
                'location': f'body/paragraph {idx}',
                'message': f'Unconverted LaTeX formula detected in text: {txt[:80]}',
            })
    for m_idx, m_node in enumerate(doc.element.iter(omath_tag), start=1):
        has_content = any((n.text or '').strip() for n in m_node.iter(f'{{{M_NS}}}t')) or len(list(m_node)) > 0
        if not has_content:
            defects.append({
                'code': 'math_error',
                'severity': 'error',
                'location': f'omml/{m_idx}',
                'message': 'Empty <m:oMath> equation node',
            })

    # 4. Detached caption OOXML guard: table caption above must have keep_with_next; figure before caption must have keep_with_next
    body_children = list(doc.element.body)
    for idx, el in enumerate(body_children):
        if el.tag == qn('w:p'):
            txt = ''.join(t.text or '' for t in el.iter(qn('w:t'))).strip()
            has_drawing = any(True for _ in el.iter(qn('w:drawing')))
            if has_drawing and idx + 1 < len(body_children) and body_children[idx + 1].tag == qn('w:p'):
                next_txt = ''.join(t.text or '' for t in body_children[idx + 1].iter(qn('w:t'))).strip()
                if next_txt.lower().startswith('hình '):
                    p_pr = el.find(qn('w:pPr'))
                    if p_pr is None or p_pr.find(qn('w:keepNext')) is None:
                        defects.append({
                            'code': 'detached_caption',
                            'severity': 'warning',
                            'location': f'body/element {idx + 1}',
                            'message': 'Figure paragraph lacks keep_with_next before caption',
                        })
            elif txt.lower().startswith('bảng ') and idx + 1 < len(body_children) and body_children[idx + 1].tag == qn('w:tbl'):
                p_pr = el.find(qn('w:pPr'))
                if p_pr is None or p_pr.find(qn('w:keepNext')) is None:
                    defects.append({
                        'code': 'detached_caption',
                        'severity': 'warning',
                        'location': f'body/element {idx + 1}',
                        'message': 'Table caption lacks keep_with_next before table',
                    })

    # 5. TOC presence & updateFields check
    has_toc_field = False
    toc_placeholder_only = False
    for instr in doc.element.iter(qn('w:instrText')):
        if 'TOC' in (instr.text or ''):
            has_toc_field = True
            parent_p = instr.getparent()
            while parent_p is not None and parent_p.tag != qn('w:p'):
                parent_p = parent_p.getparent()
            if parent_p is not None:
                p_txt = ''.join(t.text or '' for t in parent_p.iter(qn('w:t')))
                if 'Mục lục tự động' in p_txt or 'F9' in p_txt:
                    toc_placeholder_only = True

    meta = {
        'inspect': insp,
        'has_toc_field': has_toc_field,
        'toc_placeholder_only': toc_placeholder_only,
        'heading_texts': _extract_heading_texts(doc),
        'different_first_page': bool(doc.sections and doc.sections[0].different_first_page_header_footer),
    }
    return defects, meta


def _png_nonwhite_ratio(png_path: str | Path) -> float:
    pix = pymupdf.Pixmap(str(png_path))
    samples = pix.samples
    step = max(1, (len(samples) // (pix.n * 4000)) * pix.n)
    total = 0
    nonwhite = 0
    for i in range(0, len(samples) - 2, step):
        total += 1
        if samples[i] < 245 or samples[i + 1] < 245 or samples[i + 2] < 245:
            nonwhite += 1
    return (nonwhite / total) if total else 0.0


def _analyze_rendered_pdf(
    pdf_path: Path,
    png_paths: list[str],
    doc: Document,
    meta: dict[str, Any],
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    defects: list[dict[str, Any]] = []
    page_metrics: list[dict[str, Any]] = []
    heading_texts = meta.get('heading_texts', [])
    extracted_page_nums: list[tuple[int, int]] = []

    sec0 = doc.sections[0] if doc.sections else None
    right_margin_pt = (sec0.right_margin.pt if sec0 and sec0.right_margin else 56.7)

    with pymupdf.open(str(pdf_path)) as pdf:
        n_pages = len(pdf)
        for p_idx, page in enumerate(pdf):
            p_num = p_idx + 1
            pw, ph = page.rect.width, page.rect.height
            text_dict = page.get_text('dict')
            blocks = text_dict.get('blocks', [])
            text_blocks = [b for b in blocks if b.get('type') == 0]
            img_blocks = [b for b in blocks if b.get('type') == 1]
            drawings = page.get_drawings()

            lines_info: list[tuple[float, float, float, float, str]] = []
            for b in text_blocks:
                for ln in b.get('lines', []):
                    x0, y0, x1, y1 = ln['bbox']
                    txt = ''.join(sp.get('text', '') for sp in ln.get('spans', [])).strip()
                    if txt:
                        lines_info.append((x0, y0, x1, y1, txt))

            page_text = '\n'.join(item[4] for item in lines_info)
            nonwhite = _png_nonwhite_ratio(png_paths[p_idx]) if p_idx < len(png_paths) else None

            # 1. Blank page
            if not lines_info and not img_blocks and not drawings:
                if nonwhite is None or nonwhite < 0.002:
                    defects.append({
                        'code': 'blank_page',
                        'severity': 'error',
                        'location': f'page {p_num}',
                        'message': f'Page {p_num} is visually blank',
                    })

            # 2. Replacement glyph / Vietnamese font rendering failure
            if '\ufffd' in page_text:
                defects.append({
                    'code': 'vietnamese_font_error',
                    'severity': 'error',
                    'location': f'page {p_num}',
                    'message': f'Replacement glyph U+FFFD detected on rendered page {p_num}',
                })

            # 3. Table / drawing / text horizontal overflow & clipped content
            max_x1 = max((b[2] for b in lines_info), default=0.0)
            for d in drawings:
                r = d.get('rect')
                if r is not None:
                    # Ignore full-page background rects
                    if r.width < pw * 0.99:
                        max_x1 = max(max_x1, r.x1)
            for ib in img_blocks:
                bx0, by0, bx1, by1 = ib['bbox']
                if bx1 > pw - 2.0 or bx0 < -2.0 or by1 > ph + 2.0 or by0 < -2.0:
                    defects.append({
                        'code': 'clipped_content',
                        'severity': 'error',
                        'location': f'page {p_num}',
                        'message': f'Image bbox ({bx0:.1f},{by0:.1f},{bx1:.1f},{by1:.1f}) clipped outside page ({pw:.1f}x{ph:.1f})',
                    })

            if max_x1 > pw - max(10.0, right_margin_pt * 0.35):
                if max_x1 > pw - 2.0:
                    defects.append({
                        'code': 'table_overflow',
                        'severity': 'error',
                        'location': f'page {p_num}',
                        'message': f'Content extends to x={max_x1:.1f}pt (page width {pw:.1f}pt)',
                    })

            # 4. Orphan heading at bottom of page (bottom 12% with no body line below it)
            if lines_info and heading_texts:
                sorted_lines = sorted(lines_info, key=lambda x: x[1])
                body_lines = [ln for ln in sorted_lines if 55.0 < ln[1] < ph - 60.0]
                if body_lines:
                    last_ln = body_lines[-1]
                    if last_ln[1] > ph * 0.84 and len(last_ln[4]) >= 4 and any(last_ln[4] in h or h in last_ln[4] for h in heading_texts):
                        defects.append({
                            'code': 'orphan_heading',
                            'severity': 'warning',
                            'location': f'page {p_num}',
                            'message': f'Heading near bottom of page {p_num}: "{last_ln[4][:60]}"',
                        })

            # 5. Excessive whitespace on intermediate content pages
            if p_num < n_pages and n_pages > 1:
                body_items = [ln for ln in lines_info if 45.0 < ln[1] < ph - 45.0]
                if body_items and not img_blocks:
                    y_min = min(ln[1] for ln in body_items)
                    y_max = max(ln[3] for ln in body_items)
                    cov = (y_max - y_min) / max(1.0, ph - 90.0)
                    is_toc_or_cover = (p_num == 1) or ('MỤC LỤC' in page_text.upper())
                    if not is_toc_or_cover and cov < 0.15:
                        defects.append({
                            'code': 'excessive_whitespace',
                            'severity': 'warning',
                            'location': f'page {p_num}',
                            'message': f'Low vertical content coverage ({cov*100:.1f}%) on intermediate page {p_num}',
                        })

            # 6. Page number extraction & header/footer consistency
            edge_lines = [ln for ln in lines_info if ln[1] <= 55.0 or ln[3] >= ph - 55.0]
            page_num_found = None
            for _, _, _, _, etxt in edge_lines:
                m = _PAGE_NUM_ONLY_RE.match(etxt)
                if m:
                    page_num_found = int(m.group(1))
                    extracted_page_nums.append((p_num, page_num_found))
                    break

            if p_num == 1 and meta.get('different_first_page') and page_num_found == 1:
                defects.append({
                    'code': 'header_footer_error',
                    'severity': 'warning',
                    'location': 'page 1',
                    'message': 'Page number "1" visible on page 1 despite different_first_page_header_footer=True',
                })

            # 7. Stale TOC placeholder still visible in PDF
            if 'Mục lục tự động' in page_text or 'cập nhật bằng F9' in page_text or ('TOC' in page_text and 'F9' in page_text):
                defects.append({
                    'code': 'toc_stale',
                    'severity': 'warning',
                    'location': f'page {p_num}',
                    'message': f'Unupdated TOC/List placeholder text rendered on page {p_num}',
                })

            page_metrics.append({
                'page': p_num,
                'width_pt': round(pw, 1),
                'height_pt': round(ph, 1),
                'text_lines': len(lines_info),
                'images': len(img_blocks),
                'max_x1_pt': round(max_x1, 1),
                'detected_page_number': page_num_found,
                'nonwhite_ratio': round(nonwhite, 4) if nonwhite is not None else None,
            })

    # Check page numbering sequence consistency
    if len(extracted_page_nums) >= 2:
        nums_only = [val for _, val in extracted_page_nums]
        for i in range(1, len(nums_only)):
            if nums_only[i] <= nums_only[i - 1]:
                defects.append({
                    'code': 'page_numbering_inconsistent',
                    'severity': 'error',
                    'location': f'page {extracted_page_nums[i][0]}',
                    'message': f'Non-increasing page numbers: {nums_only[i - 1]} -> {nums_only[i]}',
                })

    return defects, {'page_count': len(page_metrics), 'pages': page_metrics}


def render_qa_markdown(report: dict[str, Any]) -> str:
    """Render a concise Markdown Visual QA report."""
    lines = [
        f"# Visual QA Report: `{Path(report['file']).name}`",
        "",
        f"- **Status:** `{report['status']}`",
        f"- **Profile:** `{report['profile']}`",
        f"- **Visual Checked:** `{report['visual_checked']}` (Engine: `{report.get('renderer_engine') or 'none'}`)",
        f"- **Errors:** {report['summary']['errors']} | **Warnings:** {report['summary']['warnings']}",
        "",
    ]
    if report.get('pages'):
        lines.extend([
            "## Rendered Pages",
            "| Page | Size (pt) | Lines | Images | Max X (pt) | Page # | Non-White |",
            "|---:|---|---:|---:|---:|---:|---:|",
        ])
        for pm in report['pages']:
            nw = f"{pm['nonwhite_ratio']*100:.1f}%" if pm.get('nonwhite_ratio') is not None else '-'
            lines.append(
                f"| {pm['page']} | {pm['width_pt']}×{pm['height_pt']} | {pm['text_lines']} | "
                f"{pm['images']} | {pm['max_x1_pt']} | {pm.get('detected_page_number') or '-'} | {nw} |"
            )
        lines.append("")

    if report.get('defects'):
        lines.extend(["## Detected Issues", "| Severity | Code | Location | Message |", "|---|---|---|---|"])
        for d in report['defects']:
            lines.append(f"| `{d['severity']}` | `{d['code']}` | `{d['location']}` | {d['message']} |")
        lines.append("")

    if report.get('unchecked'):
        lines.extend(["## Unchecked Scope", *[f"- {u}" for u in report['unchecked']], ""])
    return "\n".join(lines)


def qa_document(
    filepath: str | Path,
    profile: str = 'academic',
    config: str | Path | None = None,
    *,
    output_dir: str | Path | None = None,
    renderer: str = 'auto',
    draft: bool = False,
) -> dict[str, Any]:
    """Run full DOCX validation + PDF/PNG render + visual layout QA."""
    src = Path(filepath)
    if not src.is_file():
        raise FileNotFoundError(f'DOCX file not found: {filepath}')

    val_report = validate_docx.inspect_doc(src, profile=profile, config=config, draft=draft)
    doc = Document(str(src))
    static_defects, meta = _check_static_ooxml(src, doc, profile)

    all_defects: list[dict[str, Any]] = []
    for iss in val_report.get('issues', []):
        all_defects.append({
            'code': iss['code'],
            'severity': iss['severity'],
            'location': iss['location'],
            'message': iss['message'],
        })
    all_defects.extend(static_defects)

    render_res = render_docx.render_doc(src, output_dir=output_dir, renderer=renderer, png=True)
    visual_checked = render_res.get('status') == 'rendered' and bool(render_res.get('pdf'))
    unchecked = list(val_report.get('unchecked', []))
    pages_info: list[dict[str, Any]] = []

    if visual_checked:
        pdf_defects, pdf_meta = _analyze_rendered_pdf(
            Path(render_res['pdf']),
            render_res.get('pages', []),
            doc,
            meta,
        )
        all_defects.extend(pdf_defects)
        pages_info = pdf_meta['pages']
        # Remove the generic 'Visual layout...' unchecked item since visual QA ran
        unchecked = [u for u in unchecked if not u.startswith('Visual layout, clipping')]
    else:
        unchecked.extend([f'Visual QA check skipped ({render_res.get("message") or "renderer unavailable"}): {c}' for c in VISUAL_CHECKS])

    err_count = sum(1 for d in all_defects if d['severity'] == 'error')
    warn_count = sum(1 for d in all_defects if d['severity'] == 'warning')

    if err_count > 0:
        status = 'fail'
    elif not visual_checked:
        status = 'not_checked'
    elif warn_count > 0:
        status = 'pass_with_warnings'
    else:
        status = 'pass'

    return {
        'file': str(src),
        'profile': profile,
        'status': status,
        'visual_checked': visual_checked,
        'renderer_engine': render_res.get('engine') if visual_checked else None,
        'pdf': render_res.get('pdf'),
        'png_pages': render_res.get('pages', []),
        'pages': pages_info,
        'defects': all_defects,
        'unchecked': unchecked,
        'summary': {
            'errors': err_count,
            'warnings': warn_count,
            'page_count': len(pages_info),
        },
    }


def main(argv=None):
    docx_package.ensure_utf8_stdio()
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('filepath', help='DOCX file to inspect and visually QA')
    parser.add_argument('--profile', default='academic', choices=list(document_rules.PROFILES))
    parser.add_argument('--config', help='Optional JSON rules config')
    parser.add_argument('--output-dir', help='Directory for rendered PDF/PNG artifacts')
    parser.add_argument('--renderer', default='auto', help='auto, word-win, or LibreOffice path')
    parser.add_argument('--draft', action='store_true', help='Allow [CẦN BỔ SUNG: ...] markers')
    parser.add_argument('--report-json', help='Write structured JSON QA report to file')
    parser.add_argument('--report-md', help='Write Markdown QA report to file')
    args = parser.parse_args(argv)

    try:
        report = qa_document(
            args.filepath,
            profile=args.profile,
            config=args.config,
            output_dir=args.output_dir,
            renderer=args.renderer,
            draft=args.draft,
        )
    except (ValueError, OSError) as exc:
        parser.error(str(exc))

    out_json = json.dumps(report, ensure_ascii=False, indent=2)
    print(out_json)
    if args.report_json:
        p_j = Path(args.report_json)
        p_j.parent.mkdir(parents=True, exist_ok=True)
        p_j.write_text(out_json + '\n', encoding='utf-8')
    if args.report_md:
        p_m = Path(args.report_md)
        p_m.parent.mkdir(parents=True, exist_ok=True)
        p_m.write_text(render_qa_markdown(report), encoding='utf-8')

    return {'pass': 0, 'pass_with_warnings': 0, 'not_checked': 2, 'fail': 1}[report['status']]


if __name__ == '__main__':
    raise SystemExit(main())
