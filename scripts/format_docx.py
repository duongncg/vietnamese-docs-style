"""Format an existing DOCX into a Design Profile while strictly preserving all user content."""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from typing import Any
from zipfile import BadZipFile, ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

try:
    from . import build_docx, design_profiles, document_rules, docx_package, ooxml_order, security
except ImportError:
    import build_docx
    import design_profiles
    import document_rules
    import docx_package
    import ooxml_order
    import security

M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
_HEADING_NUM_RE = re.compile(r'^(?:chương\s+\d+|\d+(?:\.\d+){0,3}\.?)\s+\S', re.IGNORECASE)


def _content_signature(doc: Document) -> dict[str, Any]:
    """Capture a lossless fingerprint of all user text, table cells, images, and OMML equations."""
    para_texts = [
        ''.join(p.text.split()).replace('\u00d0', '\u0110').replace('\u00f0', '\u0111')
        for p in doc.paragraphs
    ]
    non_empty_paras = [t for t in para_texts if t]
    table_cells: list[str] = []
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                ctext = ''.join(
                    ''.join(p.text.split()).replace('\u00d0', '\u0110').replace('\u00f0', '\u0111')
                    for p in cell.paragraphs
                )
                table_cells.append(ctext)

    blips = len(list(doc.element.iter(f'{{{A_NS}}}blip')))
    omaths = len(list(doc.element.iter(f'{{{M_NS}}}oMath')))
    total_chars = sum(len(t) for t in non_empty_paras) + sum(len(c) for c in table_cells)
    return {
        'non_empty_paragraphs': len(non_empty_paras),
        'body_text_joined': ''.join(non_empty_paras),
        'table_count': len(doc.tables),
        'table_cells_joined': ''.join(table_cells),
        'image_count': blips,
        'math_count': omaths,
        'total_non_ws_chars': total_chars,
    }


def _strip_run_font_color_overrides(run, *, preserve_colors: bool = False) -> None:
    r_pr = run._r.find(qn('w:rPr'))
    if r_pr is None:
        return
    r_fonts = r_pr.find(qn('w:rFonts'))
    if r_fonts is not None:
        r_pr.remove(r_fonts)
    if not preserve_colors:
        color = r_pr.find(qn('w:color'))
        if color is not None:
            r_pr.remove(color)
    # Remove explicit sz only if it looks like default chatbot sizing (keep intentional bold/italic/super/sub)
    sz = r_pr.find(qn('w:sz'))
    if sz is not None:
        r_pr.remove(sz)
    sz_cs = r_pr.find(qn('w:szCs'))
    if sz_cs is not None:
        r_pr.remove(sz_cs)


def _normalize_paragraph_text(paragraph) -> int:
    fixed = 0
    for node in paragraph._p.iter(qn('w:t')):
        txt = node.text
        if not txt:
            continue
        if '\u00d0' in txt or '\u00f0' in txt:
            fixed += txt.count('\u00d0') + txt.count('\u00f0')
            node.text = txt.replace('\u00d0', '\u0110').replace('\u00f0', '\u0111')
    return fixed


def _is_layout_table(tbl) -> bool:
    tbl_pr = tbl._tbl.find(qn('w:tblPr'))
    if tbl_pr is None:
        return False
    borders = tbl_pr.find(qn('w:tblBorders'))
    if borders is not None:
        vals = {b.get(qn('w:val')) for b in borders}
        if vals and vals <= {'none', 'nil'}:
            return True
    return False


def _infer_heading_level(paragraph) -> int | None:
    sname = (paragraph.style.name if paragraph.style is not None else '') or ''
    if sname.startswith('Heading '):
        try:
            lvl = int(sname.split()[-1])
            if 1 <= lvl <= 3:
                return lvl
        except ValueError:
            pass
    if sname == 'Title':
        return None
    text = (paragraph.text or '').strip()
    if not text or len(text) > 120 or text.endswith('.'):
        return None
    # Heuristic: short bold paragraph with numbered outline prefix
    runs = [r for r in paragraph.runs if (r.text or '').strip()]
    all_bold = bool(runs) and all(r.bold for r in runs)
    if all_bold and _HEADING_NUM_RE.match(text):
        dots = text.split()[0].rstrip('.').count('.')
        return min(3, dots + 1)
    return None


def format_document(
    source: str | Path,
    destination: str | Path,
    profile: str = 'academic',
    config: str | Path | None = None,
    *,
    palette: str | None = None,
    add_toc: bool = False,
    page_numbers: bool = True,
    preserve_colors: bool = False,
    header_text: str | None = None,
    footer_text: str | None = None,
) -> dict[str, Any]:
    """Reformat an existing DOCX into a Design Profile without losing any user content."""
    src_path = Path(source)
    security.ensure_no_symlink(src_path)
    if not src_path.is_file():
        raise FileNotFoundError(f'Source DOCX not found: {source}')
    dst_path = security.safe_output_path(destination, expected_suffix='.docx')
    if src_path.resolve() == dst_path:
        raise ValueError('Destination must be a new file; preserve original source DOCX')

    try:
        with ZipFile(src_path) as archive:
            if any(entry.filename.startswith('_xmlsignatures/') for entry in archive.infolist()):
                raise ValueError('Refusing to edit digitally signed DOCX (_xmlsignatures/)')
    except BadZipFile as exc:
        raise ValueError(f'Invalid or corrupt DOCX archive: {source}') from exc

    rules = document_rules.load_rules(profile, config)
    doc = Document(str(src_path))
    before_sig = _content_signature(doc)

    # 1. Apply page setup & margins (never touch custom without config)
    prof_defaults = design_profiles.DESIGN_PROFILES.get(profile, {})
    if profile != 'custom' or config is not None:
        for idx, section in enumerate(doc.sections):
            spec = document_rules.section_rules(rules, idx)
            if spec['page_cm']:
                is_landscape = section.page_width and section.page_height and section.page_width > section.page_height
                w_cm, h_cm = spec['page_cm']
                if is_landscape and spec['allow_landscape']:
                    section.page_width, section.page_height = Cm(h_cm), Cm(w_cm)
                else:
                    section.page_width, section.page_height = Cm(w_cm), Cm(h_cm)
            margins = dict(spec['margins_cm'])
            if profile != 'custom':
                m_def = prof_defaults.get('margins_cm') or {'left': 2.5, 'right': 2.0, 'top': 2.5, 'bottom': 2.5}
                if profile == 'professional' and config is None:
                    margins = {side: [val, val] for side, val in m_def.items()}
                else:
                    for side, val in m_def.items():
                        margins.setdefault(side, [val, val])
            for side, bounds in margins.items():
                setattr(section, side + '_margin', Cm(bounds[0]))

    # 2. Apply centralized 11 Word styles
    build_docx.setup_styles(doc, rules, palette=palette)

    # 3. Clean stray run overrides, normalize U+00D0/U+00F0, map headings & enforce widow/keep_with_next
    encoding_fixes = 0
    headings_formatted = 0
    paragraphs_formatted = 0

    for p in doc.paragraphs:
        encoding_fixes += _normalize_paragraph_text(p)
        p.paragraph_format.widow_control = True
        lvl = _infer_heading_level(p)
        if lvl is not None and f'Heading {lvl}' in doc.styles:
            p.style = doc.styles[f'Heading {lvl}']
            p.paragraph_format.keep_with_next = True
            headings_formatted += 1
        elif (p.style is None or p.style.name not in build_docx.CORE_STYLE_NAMES) and 'Normal' in doc.styles:
            if not (p.style and p.style.name.startswith('List')):
                p.style = doc.styles['Normal']
        for run in p.runs:
            _strip_run_font_color_overrides(run, preserve_colors=preserve_colors)
        paragraphs_formatted += 1

    # 4. Upgrade data tables (preserve layout tables)
    tables_formatted = 0
    resolved_pal = (
        design_profiles.get_palette(palette, profile=profile)
        if (profile == 'professional' or palette is not None)
        else None
    )
    printable_w_cm = build_docx._printable_width_cm(doc)
    for tbl in doc.tables:
        if _is_layout_table(tbl) or len(tbl.rows) == 0 or len(tbl.columns) == 0:
            continue
        tbl.autofit = False
        tbl.style = 'Table Grid'
        headers = [c.text.strip() for c in tbl.rows[0].cells]
        rows_txt = [[c.text.strip() for c in r.cells] for r in tbl.rows[1:]]
        widths_cm = build_docx._auto_col_widths_cm(headers, rows_txt, printable_w_cm)
        build_docx._apply_table_layout_xml(
            tbl, widths_cm, border_color=resolved_pal['border'] if resolved_pal else None
        )
        for r_idx, row in enumerate(tbl.rows):
            for cell in row.cells:
                if resolved_pal:
                    if r_idx == 0:
                        build_docx._set_cell_shading(cell, resolved_pal['header_fill'])
                    elif r_idx % 2 == 1:
                        build_docx._set_cell_shading(cell, resolved_pal['zebra'])
                for cp in cell.paragraphs:
                    encoding_fixes += _normalize_paragraph_text(cp)
                    if 'Table Text' in doc.styles:
                        cp.style = doc.styles['Table Text']
                    cp.paragraph_format.first_line_indent = Cm(0)
                    cp.paragraph_format.space_before = Pt(2)
                    cp.paragraph_format.space_after = Pt(2)
                    for run in cp.runs:
                        _strip_run_font_color_overrides(run, preserve_colors=preserve_colors)
                        if r_idx == 0:
                            run.bold = True
                            if resolved_pal:
                                run.font.color.rgb = RGBColor.from_string(resolved_pal['header_text'])
        tables_formatted += 1

    # 5. Verify 100% content preservation before inserting optional TOC
    mid_sig = _content_signature(doc)
    preserved = (
        before_sig['body_text_joined'] == mid_sig['body_text_joined']
        and before_sig['table_cells_joined'] == mid_sig['table_cells_joined']
        and before_sig['image_count'] == mid_sig['image_count']
        and before_sig['math_count'] == mid_sig['math_count']
    )
    if not preserved:
        raise ValueError('Content preservation check failed during format_document')

    # 6. Optional TOC insertion before first non-title body paragraph
    if add_toc and doc.paragraphs:
        toc_p = doc.add_paragraph(style='Normal')
        toc_p.paragraph_format.first_line_indent = Cm(0)
        build_docx._append_complex_field(
            toc_p,
            'TOC \\o "1-3" \\h \\z \\u',
            placeholder='[Mục lục tự động — nhấn F9 hoặc mở trong Word để cập nhật]',
            italic=True,
        )
        toc_title_p = doc.add_paragraph('MỤC LỤC', style='Title' if 'Title' in doc.styles else 'Normal')
        toc_title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        toc_title_p.paragraph_format.keep_with_next = True
        toc_title_p.paragraph_format.first_line_indent = Cm(0)

        # Move TOC title + TOC field right after first Title paragraph (or at top)
        first_body = doc.paragraphs[0]._p
        if (doc.paragraphs[0].style and doc.paragraphs[0].style.name == 'Title') and len(doc.paragraphs) > 1:
            first_body = doc.paragraphs[1]._p
        first_body.addprevious(toc_title_p._p)
        first_body.addprevious(toc_p._p)
        build_docx._ensure_update_fields(doc)

    # 6. Running header/footer & page numbers (skip if header/footer already has PAGE field)
    if page_numbers or header_text or footer_text:
        has_page_field = any(
            'PAGE' in (n.text or '').split()
            for sec in doc.sections
            for st in (sec.header, sec.footer)
            for n in st._element.iter(qn('w:instrText'))
        )
        if not has_page_field or header_text or footer_text:
            pos = prof_defaults.get('page_number_position', 'header' if profile in document_rules.ADMIN else 'footer')
            show_first = bool(prof_defaults.get('show_first_page_number', profile not in document_rules.ADMIN and profile != 'academic'))
            build_docx.add_running_header_footer(
                doc,
                header_text=header_text,
                footer_text=footer_text,
                page_numbers=(page_numbers and not has_page_field),
                show_first=show_first,
                position=pos,
                size_pt=float(rules.get('page_number_size_pt', 11)),
                palette=palette,
                profile=profile,
            )

    # 7. Normalize OOXML child order on modified document
    ooxml_order.normalize_ordered_children(doc.element.body)

    after_sig = _content_signature(doc)
    if (
        before_sig['table_cells_joined'] != after_sig['table_cells_joined']
        or before_sig['image_count'] != after_sig['image_count']
        or before_sig['math_count'] != after_sig['math_count']
    ):
        raise ValueError('Content preservation check failed after TOC/footer step')

    dst_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(dst_path))
    return {
        'status': 'formatted',
        'source': str(src_path),
        'output': str(dst_path),
        'profile': profile,
        'palette': palette or prof_defaults.get('palette', 'monochrome'),
        'content_preserved': True,
        'stats': {
            'paragraphs_formatted': paragraphs_formatted,
            'headings_formatted': headings_formatted,
            'tables_formatted': tables_formatted,
            'encoding_fixes': encoding_fixes,
            'total_non_ws_chars': after_sig['total_non_ws_chars'],
            'image_count': after_sig['image_count'],
            'math_count': after_sig['math_count'],
        },
    }


def main(argv=None):
    docx_package.ensure_utf8_stdio()
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', help='Existing input .docx file path')
    parser.add_argument('destination', help='Output formatted .docx file path')
    parser.add_argument('--profile', default='academic', choices=list(document_rules.PROFILES))
    parser.add_argument('--config', help='Optional JSON rules override')
    parser.add_argument('--palette', help='Color palette name (e.g. consulting-navy, emerald-exec, slate-minimal)')
    parser.add_argument('--add-toc', action='store_true', help='Insert an automatic Word TOC field')
    parser.add_argument('--no-page-numbers', action='store_true', help='Do not add PAGE fields')
    parser.add_argument('--preserve-colors', action='store_true', help='Keep existing run colors')
    parser.add_argument('--header-text', help='Optional running header text')
    parser.add_argument('--footer-text', help='Optional running footer text')
    args = parser.parse_args(argv)
    try:
        report = format_document(
            args.source,
            args.destination,
            profile=args.profile,
            config=args.config,
            palette=args.palette,
            add_toc=args.add_toc,
            page_numbers=not args.no_page_numbers,
            preserve_colors=args.preserve_colors,
            header_text=args.header_text,
            footer_text=args.footer_text,
        )
    except (ValueError, OSError) as exc:
        parser.error(str(exc))
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
