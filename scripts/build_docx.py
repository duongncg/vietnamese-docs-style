"""Reusable DOCX helpers. Template edits preserve existing formatting by default."""
import re
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
try:
    from .document_rules import load_rules, section_rules, ADMIN
    from . import design_profiles, math_omml, ooxml_order
except ImportError:
    from document_rules import load_rules, section_rules, ADMIN
    import design_profiles
    import math_omml
    import ooxml_order

BLACK = RGBColor(0, 0, 0)
DXA_PER_CM = 1440.0 / 2.54
_CENTER_COL_HDR_RE = re.compile(
    r'^(?:s?tt|mã(?:\s+\w+){0,2}|thời\s*(?:gian|hạn|điểm)|hạn(?:\s+\w+){0,2}|'
    r'ngày(?:\s+\w+){0,2}|năm|tỷ\s*lệ|điểm(?:\s+\w+){0,2}|số\s*lượng|quy\s*mô(?:\s+\w+)?)$',
    re.IGNORECASE,
)
_NARROW_COL_HDR_RE = re.compile(r'^(?:s?tt|mã(?:\s+\w+)?)$', re.IGNORECASE)
_CODE_VAL_RE = re.compile(
    r'^(?:\d+(?:[.,]\d+)?%?|(?:\d{1,2}/){1,2}\d{2,4}|[A-ZĐ]{2,6}-\d{1,4}(?:-\d{1,4})?|'
    r'câu\s*\d+|CLO\d+(?:\s*,\s*CLO\d+)*|\d+(?:[.,]\d+)?\s*(?:điểm|trang|hồ\s*sơ|ca|lượt))$',
    re.IGNORECASE,
)


def _w_el(tag, attrs=None):
    el = OxmlElement(f'w:{tag}')
    for key, val in (attrs or {}).items():
        el.set(qn(f'w:{key}'), str(val))
    return el


def _ensure_pr(parent, tag):
    node = parent.find(qn(f'w:{tag}'))
    if node is None:
        node = _w_el(tag)
        ooxml_order.insert_ordered_child(parent, node, replace_existing=False)
    return node


def _printable_width_cm(doc):
    if not doc.sections:
        return 16.5
    sec = doc.sections[-1]
    page_w = sec.page_width.cm if sec.page_width else 21.0
    left_m = sec.left_margin.cm if sec.left_margin else 2.5
    right_m = sec.right_margin.cm if sec.right_margin else 2.0
    return max(10.0, round(page_w - left_m - right_m, 2))


def _auto_col_widths_cm(headers, rows, printable_w_cm, col_widths_cm=None):
    n_cols = len(headers)
    if col_widths_cm is not None:
        if len(col_widths_cm) != n_cols:
            raise ValueError(f'col_widths_cm length ({len(col_widths_cm)}) must match headers ({n_cols})')
        vals = [float(x) for x in col_widths_cm]
        total = sum(vals)
        if total > printable_w_cm + 0.05:
            scale = printable_w_cm / total
            vals = [round(v * scale, 2) for v in vals]
        return vals

    weights = []
    min_widths = []
    for c_idx, hdr in enumerate(headers):
        h_text = str(hdr or '').strip()
        raw_texts = [h_text] + [str(r[c_idx] or '').strip() for r in rows if c_idx < len(r)]
        vis_lens = [math_omml.approx_visual_length(t) for t in raw_texts]
        max_len = max(vis_lens, default=1)
        avg_len = sum(vis_lens) / max(1, len(vis_lens))
        plain_tokens = [
            tok for t in raw_texts
            for kind, seg in math_omml.split_math_segments(t)
            for tok in (seg.split() if kind == 'text' else [])
        ]
        longest_word = max((len(tok) for tok in plain_tokens), default=1)

        if _NARROW_COL_HDR_RE.match(h_text) and max_len <= 4:
            min_w = 1.15
            weight = 1.15
        elif _NARROW_COL_HDR_RE.match(h_text) and max_len <= 12:
            min_w = 2.1
            weight = 2.2
        else:
            # Ensure longest unbreakable token fits without mid-word splitting, while weighting by text volume
            word_need_cm = min(4.2, max(1.6, longest_word * 0.235 + 0.55))
            cap_cm = printable_w_cm / max(2, n_cols) * (1.3 if longest_word >= 10 else 0.92)
            min_w = max(1.6, min(word_need_cm, cap_cm))
            effective_len = 0.65 * max_len + 0.35 * avg_len
            weight = max(min_w, (effective_len ** 0.58) * 0.75)
        min_widths.append(min_w)
        weights.append(weight)

    min_sum = sum(min_widths)
    if min_sum >= printable_w_cm:
        scale = printable_w_cm / min_sum
        return [round(w * scale, 3) for w in min_widths]

    rem = printable_w_cm - min_sum
    extra_weights = [max(0.05, w - mw * 0.6) for w, mw in zip(weights, min_widths)]
    ew_sum = sum(extra_weights)
    widths = [mw + rem * (ew / ew_sum) for mw, ew in zip(min_widths, extra_weights)]
    rounded = [round(w, 2) for w in widths]
    rounded[-1] = round(printable_w_cm - sum(rounded[:-1]), 2)
    return rounded


def _column_alignment(c_idx, hdr_text, rows):
    h = str(hdr_text or '').strip()
    if _CENTER_COL_HDR_RE.match(h):
        return WD_ALIGN_PARAGRAPH.CENTER
    vals = [str(r[c_idx] or '').strip() for r in rows if c_idx < len(r) and str(r[c_idx] or '').strip()]
    if vals and all(len(v) <= 18 and _CODE_VAL_RE.match(v) for v in vals):
        return WD_ALIGN_PARAGRAPH.CENTER
    return WD_ALIGN_PARAGRAPH.LEFT


def setup_document(doc, profile='administrative', config=None, *, palette=None):
    """Apply explicit configuration to a new document, never to a retained template."""
    rules = load_rules(profile, config)
    if profile == 'custom' and config is None:
        return doc
    if rules['sections'] and len(rules['sections']) != len(doc.sections):
        raise ValueError('Create the configured sections before applying setup_document')
    prof_defaults = design_profiles.DESIGN_PROFILES.get(profile, {})
    for index, section in enumerate(doc.sections):
        spec = section_rules(rules, index)
        if spec['page_cm']:
            section.page_width, section.page_height = map(Cm, spec['page_cm'])
            section.orientation = (WD_ORIENT.LANDSCAPE if spec['page_cm'][0] > spec['page_cm'][1]
                                   else WD_ORIENT.PORTRAIT)
        margins = dict(spec['margins_cm'])
        if profile != 'custom':
            m_def = prof_defaults.get('margins_cm') or {'left': 2.5, 'right': 2.0, 'top': 2.5, 'bottom': 2.5}
            if profile == 'professional' and config is None:
                margins = {side: [value, value] for side, value in m_def.items()}
            else:
                for side, value in m_def.items():
                    margins.setdefault(side, [value, value])
        for side, bounds in margins.items():
            setattr(section, side + '_margin', Cm(bounds[0]))
    setup_styles(doc, rules, palette=palette)
    if profile in ADMIN:
        add_page_numbers(doc, position='header', show_first=False,
                         size=rules['page_number_size_pt'])
        if profile == 'party':
            for section in doc.sections:
                section.header_distance = Cm(1.0)
    return doc


CORE_STYLE_NAMES = (
    'Normal', 'Title', 'Subtitle', 'Heading 1', 'Heading 2', 'Heading 3',
    'Caption', 'Quote', 'Table Text', 'Bibliography', 'Equation',
)


def _set_style_font_and_color(style, font_name=None, color_hex=None):
    if font_name:
        style.font.name = font_name
        fonts = style.element.get_or_add_rPr().get_or_add_rFonts()
        for key in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme'):
            fonts.attrib.pop(qn('w:' + key), None)
        for key in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
            fonts.set(qn('w:' + key), font_name)
    if color_hex:
        clean_hex = str(color_hex).lstrip('#').upper()
        style.font.color.rgb = RGBColor.from_string(clean_hex)
        color = style.element.rPr.find(qn('w:color'))
        if color is not None:
            for key in ('themeColor', 'themeTint', 'themeShade'):
                color.attrib.pop(qn('w:' + key), None)


def _ensure_paragraph_style(doc, name, base_name='Normal'):
    if name in doc.styles:
        return doc.styles[name]
    style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    if base_name and base_name in doc.styles:
        style.base_style = doc.styles[base_name]
    return style


def setup_styles(doc, rules=None, *, palette=None):
    rules = rules or load_rules()
    profile = rules.get('profile', 'administrative')
    resolved_palette = (
        design_profiles.get_palette(palette, profile=profile)
        if (palette is not None or profile == 'professional')
        else None
    )
    base_size = rules['body_size_pt']
    line_sp = (Pt(rules['line_spacing_exact_pt'])
               if rules['line_spacing_exact_pt'] else rules['line_spacing'])
    first_line_indent_cm = rules.get('first_line_indent_cm')
    align_map = {
        'left': WD_ALIGN_PARAGRAPH.LEFT,
        'center': WD_ALIGN_PARAGRAPH.CENTER,
        'right': WD_ALIGN_PARAGRAPH.RIGHT,
        'justify': WD_ALIGN_PARAGRAPH.JUSTIFY,
    }
    body_align = align_map.get(rules.get('alignment', 'justify'), WD_ALIGN_PARAGRAPH.JUSTIFY)

    # Ensure all 11 centralized Word styles exist and inherit cleanly from Normal
    for name in CORE_STYLE_NAMES:
        style = _ensure_paragraph_style(doc, name, base_name=None if name == 'Normal' else 'Normal')
        if style.type != WD_STYLE_TYPE.PARAGRAPH:
            continue
        _set_style_font_and_color(style, rules['font'], rules['color'])
        style.paragraph_format.widow_control = True
        style.font.size = Pt(base_size)

        if name == 'Title':
            style.font.size = Pt(20 if profile == 'professional' else base_size + 3)
            style.font.bold = True
            style.paragraph_format.space_before = Pt(8 if profile == 'professional' else 12)
            style.paragraph_format.space_after = Pt(6)
            style.paragraph_format.keep_with_next = True
            if first_line_indent_cm is not None:
                style.paragraph_format.first_line_indent = Cm(0)
            if resolved_palette:
                _set_style_font_and_color(style, None, resolved_palette['primary'])
            if style.element.pPr is not None:
                border = style.element.pPr.find(qn('w:pBdr'))
                if border is not None:
                    style.element.pPr.remove(border)
        elif name == 'Subtitle':
            style.font.size = Pt(base_size + 1 if profile == 'professional' else base_size)
            style.font.italic = True
            style.paragraph_format.space_before = Pt(0)
            style.paragraph_format.space_after = Pt(10)
            style.paragraph_format.keep_with_next = True
            if first_line_indent_cm is not None:
                style.paragraph_format.first_line_indent = Cm(0)
            if resolved_palette:
                _set_style_font_and_color(style, None, resolved_palette['muted'])
        elif name == 'Heading 1':
            style.font.size = Pt(15 if profile == 'professional' else base_size)
            style.font.bold = True
            style.paragraph_format.keep_with_next = True
            style.paragraph_format.space_before = Pt(14)
            style.paragraph_format.space_after = Pt(6)
            if first_line_indent_cm is not None:
                style.paragraph_format.first_line_indent = Cm(0)
            if resolved_palette:
                _set_style_font_and_color(style, None, resolved_palette['primary'])
        elif name == 'Heading 2':
            style.font.size = Pt(13 if profile == 'professional' else base_size)
            style.font.bold = True
            style.paragraph_format.keep_with_next = True
            style.paragraph_format.space_before = Pt(10)
            style.paragraph_format.space_after = Pt(4)
            if first_line_indent_cm is not None:
                style.paragraph_format.first_line_indent = Cm(0)
            if resolved_palette:
                _set_style_font_and_color(style, None, resolved_palette['accent'])
        elif name == 'Heading 3':
            style.font.size = Pt(base_size + 0.5 if profile == 'professional' else base_size)
            style.font.bold = True
            style.font.italic = (profile != 'professional')
            style.paragraph_format.keep_with_next = True
            style.paragraph_format.space_before = Pt(8)
            style.paragraph_format.space_after = Pt(4)
            if first_line_indent_cm is not None:
                style.paragraph_format.first_line_indent = Cm(0)
            if resolved_palette:
                _set_style_font_and_color(style, None, resolved_palette['primary'])
        elif name == 'Caption':
            style.font.size = Pt(max(9.5, base_size - 1.5))
            style.font.italic = True
            style.paragraph_format.space_before = Pt(4)
            style.paragraph_format.space_after = Pt(6)
            if first_line_indent_cm is not None:
                style.paragraph_format.first_line_indent = Cm(0)
            if resolved_palette:
                _set_style_font_and_color(style, None, resolved_palette['muted'])
        elif name == 'Quote':
            style.font.size = Pt(max(10.0, base_size - 0.5))
            style.font.italic = True
            style.paragraph_format.left_indent = Cm(1.0)
            style.paragraph_format.right_indent = Cm(0.6)
            style.paragraph_format.space_before = Pt(6)
            style.paragraph_format.space_after = Pt(6)
            style.paragraph_format.line_spacing = 1.15
            if first_line_indent_cm is not None:
                style.paragraph_format.first_line_indent = Cm(0)
            if resolved_palette:
                _set_style_font_and_color(style, None, resolved_palette['muted'])
        elif name == 'Table Text':
            style.font.size = Pt(10 if profile == 'professional' else base_size)
            style.paragraph_format.first_line_indent = Cm(0)
            style.paragraph_format.space_before = Pt(2)
            style.paragraph_format.space_after = Pt(2)
            style.paragraph_format.line_spacing = 1.1
            if resolved_palette:
                _set_style_font_and_color(style, None, resolved_palette['text'])
        elif name == 'Bibliography':
            style.font.size = Pt(max(10.0, base_size - 1))
            style.paragraph_format.left_indent = Cm(1.27)
            style.paragraph_format.first_line_indent = Cm(-1.27)
            style.paragraph_format.space_before = Pt(0)
            style.paragraph_format.space_after = Pt(4)
            style.paragraph_format.line_spacing = 1.15
            if resolved_palette:
                _set_style_font_and_color(style, None, resolved_palette['text'])
        elif name == 'Equation':
            style.font.size = Pt(base_size)
            style.paragraph_format.first_line_indent = Cm(0)
            style.paragraph_format.space_before = Pt(6)
            style.paragraph_format.space_after = Pt(6)
            style.paragraph_format.line_spacing = 1.15
            if resolved_palette:
                _set_style_font_and_color(style, None, resolved_palette['text'])

    for list_name in ('List Bullet', 'List Bullet 2', 'List Bullet 3', 'List Number'):
        if list_name in doc.styles:
            lstyle = doc.styles[list_name]
            _set_style_font_and_color(lstyle, rules['font'], rules['color'])
            lstyle.font.size = Pt(base_size)
            lstyle.paragraph_format.widow_control = True

    normal = doc.styles['Normal'].paragraph_format
    normal.alignment = body_align
    normal.space_after = Pt(6)
    normal.line_spacing = line_sp
    normal.widow_control = True
    if resolved_palette:
        _set_style_font_and_color(doc.styles['Normal'], None, resolved_palette['text'])
    if first_line_indent_cm is not None:
        normal.first_line_indent = Cm(first_line_indent_cm)

    for name, spec in rules['style_rules'].items():
        style = _ensure_paragraph_style(doc, name, base_name=None if name == 'Normal' else 'Normal')
        _set_style_font_and_color(style, spec.get('font'), spec.get('color'))
        if 'size_pt' in spec:
            style.font.size = Pt(spec['size_pt'][0])
        for prop in ('bold', 'italic'):
            if prop in spec:
                setattr(style.font, prop, spec[prop])


def add_page_numbers(doc, position='footer', show_first=True, size=13):
    """Add PAGE fields to a new document. Never use as a template reset operation."""
    if position not in ('header', 'footer'):
        raise ValueError('Page number position must be header or footer')
    seen = set()
    for index, section in enumerate(doc.sections):
        section.different_first_page_header_footer = index == 0 and not show_first
        story = getattr(section, position)
        part = story.part
        if str(part.partname) in seen:
            continue
        seen.add(str(part.partname))
        if any('PAGE' in (node.text or '').split() for node in story._element.iter(qn('w:instrText'))):
            continue
        p = story.paragraphs[0] if len(story.paragraphs) == 1 and not story.paragraphs[0].text else story.add_paragraph()
        p.style = doc.styles['Normal']
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        run = p.add_run()
        run.font.size, run.bold, run.italic = Pt(size), False, False
        for kind, text in [('begin', None), (None, ' PAGE '), ('separate', None), (None, '1'), ('end', None)]:
            node = OxmlElement('w:fldChar' if kind else ('w:instrText' if text.strip() == 'PAGE' else 'w:t'))
            if kind:
                node.set(qn('w:fldCharType'), kind)
            else:
                node.text = text
                node.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            run._r.append(node)
    settings = doc.settings.element
    update = settings.find(qn('w:updateFields'))
    if update is None:
        update = OxmlElement('w:updateFields')
        settings.append(update)
    update.set(qn('w:val'), 'true')


def _apply_run_style(run, *, bold=False, italic=False, underline=False, size_pt=None):
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold:
        run.bold = True
    elif bold is False:
        run.bold = False
    if italic:
        run.italic = True
    elif italic is False:
        run.italic = False
    if underline:
        run.underline = True


def append_segments(
    paragraph,
    segments,
    *,
    bold=None,
    italic=None,
    underline=False,
    size_pt=None,
    math_font='Cambria Math',
    text_font='Times New Roman',
    color='000000',
):
    """Append pre-split ('text'|'inline'|'display', val) segments to paragraph."""
    for kind, val in segments:
        if kind == 'text':
            if not val:
                continue
            run = paragraph.add_run(val)
            _apply_run_style(run, bold=bold, italic=italic, underline=underline, size_pt=size_pt)
        else:
            paragraph._p.append(math_omml.latex_to_omml(
                val,
                display=(kind == 'display'),
                size_pt=size_pt,
                math_font=math_font,
                text_font=text_font,
                color=color,
            ))
    return paragraph


def append_rich_text(
    paragraph,
    text,
    *,
    bold=None,
    italic=None,
    underline=False,
    size_pt=None,
    parse_math=True,
    math_font='Cambria Math',
    text_font='Times New Roman',
    color='000000',
):
    """Append text to paragraph, converting KaTeX/LaTeX math delimiters into OMML when enabled."""
    raw = str(text or '')
    if not parse_math or not math_omml.has_math(raw):
        run = paragraph.add_run(raw)
        _apply_run_style(run, bold=bold, italic=italic, underline=underline, size_pt=size_pt)
        return paragraph
    return append_segments(
        paragraph,
        math_omml.split_math_segments(raw),
        bold=bold,
        italic=italic,
        underline=underline,
        size_pt=size_pt,
        math_font=math_font,
        text_font=text_font,
        color=color,
    )


def add_math(
    doc,
    latex,
    *,
    display=True,
    number=None,
    align='center',
    size_pt=None,
    math_font='Cambria Math',
    text_font='Times New Roman',
    color='000000',
):
    """Add a math equation paragraph (display <m:oMathPara>, numbered display, or inline <m:oMath>)."""
    align_map = {
        'left': WD_ALIGN_PARAGRAPH.LEFT,
        'center': WD_ALIGN_PARAGRAPH.CENTER,
        'right': WD_ALIGN_PARAGRAPH.RIGHT,
    }
    if align not in align_map:
        raise ValueError(f'Unsupported math alignment: {align}')

    cleaned, auto_tag = math_omml.extract_tag(latex)
    eq_number = number if number is not None else auto_tag

    eq_style = 'Equation' if 'Equation' in doc.styles else 'Normal'
    paragraph = doc.add_paragraph(style=eq_style)
    pf = paragraph.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(6)
    pf.space_after = Pt(6)
    pf.line_spacing = 1.15

    if display and eq_number:
        printable_w = _printable_width_cm(doc)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf.tab_stops.add_tab_stop(Cm(round(printable_w / 2.0, 2)), WD_TAB_ALIGNMENT.CENTER)
        pf.tab_stops.add_tab_stop(Cm(printable_w), WD_TAB_ALIGNMENT.RIGHT)
        tab1 = paragraph.add_run('\t')
        if size_pt is not None:
            tab1.font.size = Pt(size_pt)
        paragraph._p.append(math_omml.latex_to_omml(
            cleaned, display=True, size_pt=size_pt,
            math_font=math_font, text_font=text_font, color=color,
        ))
        tab2 = paragraph.add_run('\t')
        if size_pt is not None:
            tab2.font.size = Pt(size_pt)
        num_run = paragraph.add_run(str(eq_number))
        if size_pt is not None:
            num_run.font.size = Pt(size_pt)
    elif display:
        paragraph.alignment = align_map[align]
        paragraph._p.append(math_omml.latex_to_omml_para(
            cleaned, align=align, size_pt=size_pt,
            math_font=math_font, text_font=text_font, color=color,
        ))
    else:
        paragraph.alignment = align_map[align]
        paragraph._p.append(math_omml.latex_to_omml(
            cleaned, display=False, size_pt=size_pt,
            math_font=math_font, text_font=text_font, color=color,
        ))

    if paragraph._p.pPr is not None:
        ooxml_order.normalize_ordered_children(paragraph._p.pPr)
    ooxml_order.normalize_ordered_children(paragraph._p)
    return paragraph


def add_body(doc, text, parse_math=True):
    if not parse_math or not math_omml.has_math(text):
        return doc.add_paragraph(text, style='Normal')
    segments = math_omml.split_math_segments(text)
    if not any(kind == 'display' for kind, _ in segments):
        paragraph = doc.add_paragraph(style='Normal')
        return append_segments(paragraph, segments)

    last = None
    buf = []

    def _flush():
        nonlocal last
        if not buf:
            return
        trimmed = list(buf)
        buf.clear()
        if trimmed[0][0] == 'text':
            trimmed[0] = ('text', trimmed[0][1].lstrip())
        if trimmed[-1][0] == 'text':
            trimmed[-1] = ('text', trimmed[-1][1].rstrip())
        if any(k != 'text' or v for k, v in trimmed):
            p = doc.add_paragraph(style='Normal')
            append_segments(p, trimmed)
            last = p

    for seg in segments:
        if seg[0] == 'display':
            _flush()
            last = add_math(doc, seg[1], display=True)
        else:
            buf.append(seg)
    _flush()
    return last


def add_blank(doc):
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    return paragraph


def add_centered(doc, text, size=None, bold=True, italic=False, parse_math=True):
    paragraph = doc.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    return append_rich_text(
        paragraph, text, bold=bold, italic=italic, size_pt=size, parse_math=parse_math,
    )


def add_right(doc, text, bold=False, italic=False, size=None, parse_math=True):
    paragraph = add_centered(doc, text, size, bold, italic, parse_math=parse_math)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    return paragraph


def add_italic(doc, text, parse_math=True):
    eq_style = 'Equation' if 'Equation' in doc.styles else 'Normal'
    paragraph = doc.add_paragraph(style=eq_style)
    return append_rich_text(paragraph, text, italic=True, parse_math=parse_math)


def add_bullet(doc, text, level=1, profile='administrative', parse_math=True):
    if level not in (1, 2, 3):
        raise ValueError('Bullet level must be 1, 2 or 3')
    if profile in ADMIN:
        prefix = {1: '- ', 2: '+ ', 3: '* '}[level]
        if parse_math and math_omml.has_math(text):
            paragraph = doc.add_paragraph()
            append_rich_text(paragraph, prefix + text, parse_math=True)
        else:
            paragraph = doc.add_paragraph(prefix + text)
        paragraph.paragraph_format.left_indent = Cm((level-1) * 1.0)
        paragraph.paragraph_format.first_line_indent = Cm(0)
        return paragraph
    style_name = 'List Bullet' if level == 1 else f'List Bullet {level}'
    if parse_math and math_omml.has_math(text):
        paragraph = doc.add_paragraph(style=style_name)
        return append_rich_text(paragraph, text, parse_math=True)
    return doc.add_paragraph(text, style=style_name)


def add_bullets(doc, items, level=1, profile='administrative', parse_math=True):
    return [add_bullet(doc, text, level, profile, parse_math=parse_math) for text in items]


def add_numbered(doc, items, start=1, parse_math=True):
    """Create a real Word decimal list with explicit start, independent of previous lists."""
    if not isinstance(start, int) or start < 1:
        raise ValueError('start must be a positive integer')
    numbering = doc.part.numbering_part.element
    ids = [int(node.get(qn('w:abstractNumId'))) for node in numbering.findall(qn('w:abstractNum'))]
    abstract_id = max(ids, default=-1) + 1
    abstract = OxmlElement('w:abstractNum')
    abstract.set(qn('w:abstractNumId'), str(abstract_id))
    level = OxmlElement('w:lvl')
    level.set(qn('w:ilvl'), '0')
    for tag, value in [('start', str(start)), ('numFmt', 'decimal'), ('lvlText', '%1.'), ('lvlJc', 'left')]:
        child = OxmlElement('w:' + tag)
        child.set(qn('w:val'), value)
        level.append(child)
    props = OxmlElement('w:pPr')
    indent = OxmlElement('w:ind')
    indent.set(qn('w:left'), '567')
    indent.set(qn('w:hanging'), '283')
    props.append(indent)
    level.append(props)
    abstract.append(level)
    numbering.append(abstract)
    num = numbering.add_num(abstract_id)
    result = []
    for text in items:
        if parse_math and math_omml.has_math(text):
            paragraph = doc.add_paragraph()
            append_rich_text(paragraph, text, parse_math=True)
        else:
            paragraph = doc.add_paragraph(text)
        numbering_props = paragraph._p.get_or_add_pPr().get_or_add_numPr()
        numbering_props.get_or_add_ilvl().val = 0
        numbering_props.get_or_add_numId().val = num.numId
        result.append(paragraph)
    return result


def set_table_grid_style(table, profile='administrative'):
    table.style = 'Table Grid'


def _format_table_cell_paragraph(paragraph, align, size_pt=None, bold=None):
    paragraph.alignment = align
    pf = paragraph.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(3)
    pf.space_after = Pt(3)
    pf.line_spacing = 1.1
    if size_pt is not None or bold is not None:
        for run in paragraph.runs:
            if size_pt is not None:
                run.font.size = Pt(size_pt)
            if bold is not None:
                run.bold = bold


def _apply_table_layout_xml(table, col_widths_cm, *, border_color=None):
    cols_dxa = [max(288, round(w * DXA_PER_CM)) for w in col_widths_cm]
    total_dxa = sum(cols_dxa)
    tbl = table._tbl
    tbl_pr = _ensure_pr(tbl, 'tblPr')
    ooxml_order.insert_ordered_child(tbl_pr, _w_el('tblW', {'w': total_dxa, 'type': 'dxa'}))
    ooxml_order.insert_ordered_child(tbl_pr, _w_el('jc', {'val': 'center'}))
    ooxml_order.insert_ordered_child(tbl_pr, _w_el('tblLayout', {'type': 'fixed'}))

    if border_color:
        clean_bdr = str(border_color).lstrip('#').upper()
        tbl_borders = _w_el('tblBorders')
        for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            tbl_borders.append(_w_el(side, {'val': 'single', 'sz': '4', 'space': '0', 'color': clean_bdr}))
        ooxml_order.insert_ordered_child(tbl_pr, tbl_borders)

    cell_mar = tbl_pr.find(qn('w:tblCellMar'))
    if cell_mar is None:
        cell_mar = _w_el('tblCellMar')
        ooxml_order.insert_ordered_child(tbl_pr, cell_mar, replace_existing=False)
    for side, dxa in (('top', 80), ('left', 108), ('bottom', 80), ('right', 108)):
        ooxml_order.insert_ordered_child(cell_mar, _w_el(side, {'w': dxa, 'type': 'dxa'}))
    ooxml_order.normalize_ordered_children(cell_mar)
    ooxml_order.normalize_ordered_children(tbl_pr)

    tbl_grid = tbl.find(qn('w:tblGrid'))
    if tbl_grid is None:
        tbl_grid = _w_el('tblGrid')
        tbl_pr.addnext(tbl_grid)
    for child in list(tbl_grid):
        tbl_grid.remove(child)
    for w_dxa in cols_dxa:
        tbl_grid.append(_w_el('gridCol', {'w': w_dxa}))

    for r_idx, row in enumerate(table.rows):
        tr_pr = _ensure_pr(row._tr, 'trPr')
        if r_idx == 0:
            ooxml_order.insert_ordered_child(tr_pr, _w_el('tblHeader'))
        ooxml_order.insert_ordered_child(tr_pr, _w_el('cantSplit'))
        ooxml_order.normalize_ordered_children(tr_pr)
        for c_idx, cell in enumerate(row.cells):
            w_dxa = cols_dxa[min(c_idx, len(cols_dxa) - 1)]
            tc_pr = _ensure_pr(cell._tc, 'tcPr')
            ooxml_order.insert_ordered_child(tc_pr, _w_el('tcW', {'w': w_dxa, 'type': 'dxa'}))
            ooxml_order.insert_ordered_child(tc_pr, _w_el('vAlign', {'val': 'center' if r_idx == 0 else 'top'}))
            ooxml_order.normalize_ordered_children(tc_pr)


def _set_cell_shading(cell, fill_hex):
    tc_pr = _ensure_pr(cell._tc, 'tcPr')
    ooxml_order.insert_ordered_child(
        tc_pr, _w_el('shd', {'val': 'clear', 'color': 'auto', 'fill': str(fill_hex).lstrip('#').upper()})
    )
    ooxml_order.normalize_ordered_children(tc_pr)


def add_table(
    doc,
    headers,
    rows,
    profile='administrative',
    col_widths_cm=None,
    font_size_pt=None,
    parse_math=True,
    *,
    zebra=None,
    header_fill=None,
    header_text_color=None,
    border_color=None,
    caption=None,
    source=None,
    palette=None,
):
    if not headers or any(len(row) != len(headers) for row in rows):
        raise ValueError('Table rows must match the nonempty header')
    if caption:
        add_caption(doc, caption, category='Bảng', above=True)

    resolved_pal = None
    if profile == 'professional' or palette is not None:
        resolved_pal = design_profiles.get_palette(palette, profile=profile)
        if zebra is None:
            zebra = True
        if header_fill is None:
            header_fill = resolved_pal['header_fill']
        if header_text_color is None:
            header_text_color = resolved_pal['header_text']
        if border_color is None:
            border_color = resolved_pal['border']

    if font_size_pt is not None:
        font_size_pt = max(9.0, float(font_size_pt))

    table = doc.add_table(rows=1, cols=len(headers))
    table.autofit = False
    set_table_grid_style(table, profile)

    printable_w_cm = _printable_width_cm(doc)
    widths_cm = _auto_col_widths_cm(headers, rows, printable_w_cm, col_widths_cm=col_widths_cm)
    col_aligns = [_column_alignment(i, headers[i], rows) for i in range(len(headers))]

    tbl_style = 'Table Text' if 'Table Text' in doc.styles else None
    hdr_color_str = str(header_text_color).lstrip('#').upper() if header_text_color else '000000'

    for cell, text in zip(table.rows[0].cells, headers):
        paragraph = cell.paragraphs[0]
        if tbl_style:
            paragraph.style = doc.styles[tbl_style]
        append_rich_text(
            paragraph, str(text), bold=True, size_pt=font_size_pt, parse_math=parse_math, color=hdr_color_str,
        )
        _format_table_cell_paragraph(paragraph, WD_ALIGN_PARAGRAPH.CENTER, size_pt=font_size_pt, bold=True)
        if header_text_color:
            for run in paragraph.runs:
                run.font.color.rgb = RGBColor.from_string(hdr_color_str)
        if header_fill:
            _set_cell_shading(cell, header_fill)

    zebra_fill = resolved_pal['zebra'] if (zebra and resolved_pal) else ('F7FAFC' if zebra else None)
    for r_idx, values in enumerate(rows):
        row_cells = table.add_row().cells
        for c_idx, (cell, value) in enumerate(zip(row_cells, values)):
            paragraph = cell.paragraphs[0]
            if tbl_style:
                paragraph.style = doc.styles[tbl_style]
            append_rich_text(
                paragraph, str(value), size_pt=font_size_pt, parse_math=parse_math,
            )
            _format_table_cell_paragraph(paragraph, col_aligns[c_idx], size_pt=font_size_pt)
            if zebra_fill and r_idx % 2 == 1:
                _set_cell_shading(cell, zebra_fill)

    _apply_table_layout_xml(table, widths_cm, border_color=border_color)
    if source:
        src_p = doc.add_paragraph(style='Caption' if 'Caption' in doc.styles else 'Normal')
        src_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        src_p.paragraph_format.first_line_indent = Cm(0)
        src_p.paragraph_format.space_before = Pt(2)
        src_p.paragraph_format.space_after = Pt(6)
        r = src_p.add_run(f'Nguồn: {source}')
        r.italic = True
    return table


def add_cover_page(doc, org_name, title, subtitle, team_data, location=None, year=None):
    add_centered(doc, org_name)
    doc.add_paragraph(title, style='Title')
    if subtitle:
        add_centered(doc, subtitle, bold=False)
    if team_data:
        add_table(doc, ['Thông tin', 'Nội dung'], team_data, 'academic')
    if location or year:
        add_centered(doc, ', '.join(str(x) for x in (location, year) if x), bold=False)
    doc.add_page_break()


def add_cover_letter(doc, greeting, body_paragraphs, signer_name):
    doc.add_paragraph('THƯ NGỎ', style='Title')
    add_body(doc, greeting)
    for text in body_paragraphs:
        add_body(doc, text)
    add_right(doc, 'Trân trọng,')
    add_right(doc, signer_name, bold=True)
    doc.add_page_break()


def _add_heading(doc, text, level, parse_math=True):
    if parse_math and math_omml.has_math(text):
        p = doc.add_heading('', level=level)
        return append_rich_text(p, text, parse_math=True)
    return doc.add_heading(text, level=level)


def add_h1(doc, text, parse_math=True):
    return _add_heading(doc, text, 1, parse_math=parse_math)


def add_h2(doc, text, parse_math=True):
    return _add_heading(doc, text, 2, parse_math=parse_math)


def add_h3(doc, text, parse_math=True):
    return _add_heading(doc, text, 3, parse_math=parse_math)


def _ensure_update_fields(doc):
    settings = doc.settings.element
    update = settings.find(qn('w:updateFields'))
    if update is None:
        update = OxmlElement('w:updateFields')
        settings.append(update)
    update.set(qn('w:val'), 'true')


def _append_complex_field(paragraph, instr_text, placeholder='[Cập nhật trong Word: F9]', *, bold=False, italic=False, size_pt=None, color=None):
    run = paragraph.add_run()
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold:
        run.bold = True
    if italic:
        run.italic = True
    if color:
        run.font.color.rgb = RGBColor.from_string(str(color).lstrip('#').upper())

    begin = OxmlElement('w:fldChar')
    begin.set(qn('w:fldCharType'), 'begin')
    begin.set(qn('w:dirty'), 'true')
    instr = OxmlElement('w:instrText')
    instr.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    instr.text = f' {instr_text.strip()} '
    sep = OxmlElement('w:fldChar')
    sep.set(qn('w:fldCharType'), 'separate')
    t_node = OxmlElement('w:t')
    t_node.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    t_node.text = placeholder
    end = OxmlElement('w:fldChar')
    end.set(qn('w:fldCharType'), 'end')

    for child in (begin, instr, sep, t_node, end):
        run._r.append(child)
    return run


def setup_heading_numbering(doc, *, style='decimal'):
    """Attach a real multi-level OOXML outline numbering definition to Heading 1-3 styles."""
    if style not in ('decimal', 'chapter'):
        raise ValueError("Heading numbering style must be 'decimal' or 'chapter'")
    numbering = doc.part.numbering_part.element
    ids = [int(node.get(qn('w:abstractNumId'))) for node in numbering.findall(qn('w:abstractNum'))]
    abstract_id = max(ids, default=-1) + 1
    abstract = OxmlElement('w:abstractNum')
    abstract.set(qn('w:abstractNumId'), str(abstract_id))

    mlt = OxmlElement('w:multiLevelType')
    mlt.set(qn('w:val'), 'multilevel')
    abstract.append(mlt)

    lvl_specs = (
        ('0', 'Chương %1. ' if style == 'chapter' else '%1. ', 'Heading 1'),
        ('1', '%1.%2. ', 'Heading 2'),
        ('2', '%1.%2.%3. ', 'Heading 3'),
    )
    for ilvl, lvl_text, h_style_name in lvl_specs:
        lvl = OxmlElement('w:lvl')
        lvl.set(qn('w:ilvl'), ilvl)
        for tag, val in (('start', '1'), ('numFmt', 'decimal'), ('lvlText', lvl_text), ('lvlJc', 'left'), ('suff', 'nothing')):
            el = OxmlElement(f'w:{tag}')
            el.set(qn('w:val'), val)
            lvl.append(el)
        if h_style_name in doc.styles:
            p_style = OxmlElement('w:pStyle')
            p_style.set(qn('w:val'), doc.styles[h_style_name].style_id)
            lvl.append(p_style)
        abstract.append(lvl)

    numbering.append(abstract)
    num = numbering.add_num(abstract_id)

    for ilvl, _, h_style_name in lvl_specs:
        if h_style_name not in doc.styles:
            continue
        h_style = doc.styles[h_style_name]
        p_pr = h_style.element.get_or_add_pPr()
        num_pr = p_pr.find(qn('w:numPr'))
        if num_pr is None:
            num_pr = OxmlElement('w:numPr')
            p_pr.append(num_pr)
        for child in list(num_pr):
            num_pr.remove(child)
        ilvl_el = OxmlElement('w:ilvl')
        ilvl_el.set(qn('w:val'), ilvl)
        num_id_el = OxmlElement('w:numId')
        num_id_el.set(qn('w:val'), str(num.numId))
        num_pr.append(ilvl_el)
        num_pr.append(num_id_el)
    return num.numId


def add_toc(doc, *, title='MỤC LỤC', levels='1-3', page_break_after=False):
    """Insert a real Word TOC complex field generated from Heading styles."""
    if title:
        p_title = doc.add_paragraph(title, style='Heading 1' if 'Heading 1' in doc.styles else 'Title')
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.keep_with_next = True
        p_title.paragraph_format.first_line_indent = Cm(0)
        # Keep TOC heading out of TOC itself by using Title/Normal look if needed
        if p_title.style.name == 'Heading 1':
            p_title.style = doc.styles['Title'] if 'Title' in doc.styles else p_title.style
    p = doc.add_paragraph(style='Normal')
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_after = Pt(8)
    _append_complex_field(
        p,
        f'TOC \\o "{levels}" \\h \\z \\u',
        placeholder='[Mục lục tự động — nhấn F9 hoặc mở trong Word để cập nhật]',
        italic=True,
    )
    _ensure_update_fields(doc)
    if page_break_after:
        doc.add_page_break()
    return p


def add_list_of_tables(doc, *, title='DANH MỤC BẢNG', page_break_after=False):
    """Insert a real Word List of Tables field targeting SEQ Bảng."""
    if title:
        p_title = doc.add_paragraph(title, style='Title' if 'Title' in doc.styles else 'Normal')
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.keep_with_next = True
        p_title.paragraph_format.first_line_indent = Cm(0)
    p = doc.add_paragraph(style='Normal')
    p.paragraph_format.first_line_indent = Cm(0)
    _append_complex_field(
        p,
        'TOC \\h \\z \\c "Bảng"',
        placeholder='[Danh mục bảng tự động — cập nhật bằng F9]',
        italic=True,
    )
    _ensure_update_fields(doc)
    if page_break_after:
        doc.add_page_break()
    return p


def add_list_of_figures(doc, *, title='DANH MỤC HÌNH', page_break_after=False):
    """Insert a real Word List of Figures field targeting SEQ Hình."""
    if title:
        p_title = doc.add_paragraph(title, style='Title' if 'Title' in doc.styles else 'Normal')
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.keep_with_next = True
        p_title.paragraph_format.first_line_indent = Cm(0)
    p = doc.add_paragraph(style='Normal')
    p.paragraph_format.first_line_indent = Cm(0)
    _append_complex_field(
        p,
        'TOC \\h \\z \\c "Hình"',
        placeholder='[Danh mục hình tự động — cập nhật bằng F9]',
        italic=True,
    )
    _ensure_update_fields(doc)
    if page_break_after:
        doc.add_page_break()
    return p


def add_caption(doc, text, *, category='Hình', above=False, source=None):
    """Add a centered Caption paragraph with a real Word SEQ field."""
    cap_style = 'Caption' if 'Caption' in doc.styles else 'Normal'
    p = doc.add_paragraph(style=cap_style)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    if above:
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(4)
    else:
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(6)

    r_lbl = p.add_run(f'{category} ')
    r_lbl.bold = True
    _append_complex_field(p, f'SEQ {category} \\* ARABIC', placeholder='1', bold=True)
    r_txt = p.add_run(f': {text}')
    r_txt.italic = True
    if source:
        r_src = p.add_run(f' (Nguồn: {source})')
        r_src.italic = True
    _ensure_update_fields(doc)
    return p


def add_figure(doc, image_path, caption, *, width_cm=None, max_width_cm=None, source=None):
    """Insert a centered image preserving aspect ratio, kept together with its SEQ caption."""
    img_p = doc.add_paragraph(style='Normal')
    img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_p.paragraph_format.first_line_indent = Cm(0)
    img_p.paragraph_format.space_before = Pt(6)
    img_p.paragraph_format.space_after = Pt(3)
    img_p.paragraph_format.keep_with_next = True

    printable_w = _printable_width_cm(doc)
    cap_w = min(float(max_width_cm), printable_w) if max_width_cm else printable_w * 0.92
    target_w = min(float(width_cm), cap_w) if width_cm else min(printable_w * 0.86, cap_w)
    run = img_p.add_run()
    run.add_picture(str(image_path), width=Cm(round(target_w, 2)))

    cap_p = add_caption(doc, caption, category='Hình', above=False, source=source)
    return img_p, cap_p


def add_quote(doc, text, *, attribution=None, border_color='4A5568'):
    """Add a styled Quote block with a clean left accent rule."""
    q_style = 'Quote' if 'Quote' in doc.styles else 'Normal'
    p = doc.add_paragraph(style=q_style)
    p.paragraph_format.first_line_indent = Cm(0)
    p_pr = p._p.get_or_add_pPr()
    p_bdr = OxmlElement('w:pBdr')
    left = OxmlElement('w:left')
    for k, v in (('val', 'single'), ('sz', '18'), ('space', '8'), ('color', str(border_color).lstrip('#').upper())):
        left.set(qn(f'w:{k}'), v)
    p_bdr.append(left)
    ooxml_order.insert_ordered_child(p_pr, p_bdr)
    append_rich_text(p, text, italic=True)
    if attribution:
        r_attr = p.add_run(f'\n— {attribution}')
        r_attr.bold = True
        r_attr.italic = False
    return p


def add_callout(doc, title, body, *, variant='info', palette=None, profile='professional'):
    """Add a 1x1 styled callout box with left accent border, background tint, and cantSplit."""
    pal = design_profiles.get_palette(palette, profile=profile)
    v_key = variant if variant in ('info', 'warn', 'success') else 'info'
    bdr_hex = pal.get(f'callout_{v_key}_border', pal['accent'])
    bg_hex = pal.get(f'callout_{v_key}_bg', pal['light_bg'])

    tbl = doc.add_table(rows=1, cols=1)
    tbl.autofit = False
    printable_w = _printable_width_cm(doc)
    w_dxa = round(printable_w * DXA_PER_CM)
    tbl_pr = _ensure_pr(tbl._tbl, 'tblPr')
    ooxml_order.insert_ordered_child(tbl_pr, _w_el('tblW', {'w': w_dxa, 'type': 'dxa'}))
    ooxml_order.insert_ordered_child(tbl_pr, _w_el('jc', {'val': 'center'}))
    ooxml_order.insert_ordered_child(tbl_pr, _w_el('tblLayout', {'type': 'fixed'}))

    borders = _w_el('tblBorders')
    for side in ('top', 'bottom', 'right'):
        borders.append(_w_el(side, {'val': 'single', 'sz': '4', 'space': '0', 'color': pal['border']}))
    borders.append(_w_el('left', {'val': 'single', 'sz': '24', 'space': '0', 'color': bdr_hex}))
    ooxml_order.insert_ordered_child(tbl_pr, borders)

    cell_mar = _w_el('tblCellMar')
    for side, dxa in (('top', 110), ('left', 160), ('bottom', 110), ('right', 140)):
        cell_mar.append(_w_el(side, {'w': dxa, 'type': 'dxa'}))
    ooxml_order.insert_ordered_child(tbl_pr, cell_mar)
    ooxml_order.normalize_ordered_children(tbl_pr)

    tr_pr = _ensure_pr(tbl.rows[0]._tr, 'trPr')
    ooxml_order.insert_ordered_child(tr_pr, _w_el('cantSplit'))

    cell = tbl.cell(0, 0)
    tc_pr = _ensure_pr(cell._tc, 'tcPr')
    ooxml_order.insert_ordered_child(tc_pr, _w_el('tcW', {'w': w_dxa, 'type': 'dxa'}))
    _set_cell_shading(cell, bg_hex)

    p0 = cell.paragraphs[0]
    p0.style = doc.styles['Normal']
    p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p0.paragraph_format.first_line_indent = Cm(0)
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(3)
    if title:
        r_t = p0.add_run(str(title))
        r_t.bold = True
        r_t.font.color.rgb = RGBColor.from_string(bdr_hex)
        p_body = cell.add_paragraph(style='Normal')
    else:
        p_body = p0
    p_body.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_body.paragraph_format.first_line_indent = Cm(0)
    p_body.paragraph_format.space_before = Pt(0)
    p_body.paragraph_format.space_after = Pt(0)
    append_rich_text(p_body, body, color=pal['text'])
    return tbl


def add_kpi_grid(doc, items, *, palette=None, profile='professional'):
    """Add an executive KPI dashboard card grid (1 row x N columns)."""
    if not items:
        raise ValueError('KPI grid requires at least one item')
    pal = design_profiles.get_palette(palette, profile=profile)
    n = len(items)
    printable_w = _printable_width_cm(doc)
    col_w = round(printable_w / n, 2)
    w_dxa = round(col_w * DXA_PER_CM)

    tbl = doc.add_table(rows=1, cols=n)
    tbl.autofit = False
    tbl_pr = _ensure_pr(tbl._tbl, 'tblPr')
    ooxml_order.insert_ordered_child(tbl_pr, _w_el('tblW', {'w': w_dxa * n, 'type': 'dxa'}))
    ooxml_order.insert_ordered_child(tbl_pr, _w_el('jc', {'val': 'center'}))
    ooxml_order.insert_ordered_child(tbl_pr, _w_el('tblLayout', {'type': 'fixed'}))
    borders = _w_el('tblBorders')
    borders.append(_w_el('top', {'val': 'single', 'sz': '18', 'space': '0', 'color': pal['primary']}))
    for side in ('bottom', 'left', 'right', 'insideV'):
        borders.append(_w_el(side, {'val': 'single', 'sz': '4', 'space': '0', 'color': pal['border']}))
    borders.append(_w_el('insideH', {'val': 'nil'}))
    ooxml_order.insert_ordered_child(tbl_pr, borders)
    ooxml_order.normalize_ordered_children(tbl_pr)

    tr_pr = _ensure_pr(tbl.rows[0]._tr, 'trPr')
    ooxml_order.insert_ordered_child(tr_pr, _w_el('cantSplit'))

    for idx, item in enumerate(items):
        cell = tbl.cell(0, idx)
        tc_pr = _ensure_pr(cell._tc, 'tcPr')
        ooxml_order.insert_ordered_child(tc_pr, _w_el('tcW', {'w': w_dxa, 'type': 'dxa'}))
        _set_cell_shading(cell, pal['light_bg'])

        p_lbl = cell.paragraphs[0]
        p_lbl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_lbl.paragraph_format.first_line_indent = Cm(0)
        p_lbl.paragraph_format.space_before = Pt(4)
        p_lbl.paragraph_format.space_after = Pt(2)
        rl = p_lbl.add_run(str(item.get('label', '')))
        rl.font.size = Pt(9.5)
        rl.font.color.rgb = RGBColor.from_string(pal['muted'])

        p_val = cell.add_paragraph()
        p_val.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_val.paragraph_format.first_line_indent = Cm(0)
        p_val.paragraph_format.space_before = Pt(0)
        p_val.paragraph_format.space_after = Pt(2)
        rv = p_val.add_run(str(item.get('value', '')))
        rv.bold = True
        rv.font.size = Pt(15)
        rv.font.color.rgb = RGBColor.from_string(pal['primary'])

        delta = str(item.get('delta') or '').strip()
        if delta:
            p_d = cell.add_paragraph()
            p_d.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_d.paragraph_format.first_line_indent = Cm(0)
            p_d.paragraph_format.space_before = Pt(0)
            p_d.paragraph_format.space_after = Pt(4)
            rd = p_d.add_run(delta)
            rd.font.size = Pt(9.0)
            rd.font.color.rgb = RGBColor.from_string(pal['accent'])
    return tbl


def add_columns_block(doc, columns, *, palette=None, profile='professional'):
    """Add a balanced multi-column card/layout block (2 or 3 columns)."""
    if not columns or len(columns) < 2:
        raise ValueError('Columns block requires at least 2 columns')
    pal = design_profiles.get_palette(palette, profile=profile)
    n = len(columns)
    printable_w = _printable_width_cm(doc)
    w_dxa = round((printable_w / n) * DXA_PER_CM)

    tbl = doc.add_table(rows=1, cols=n)
    tbl.autofit = False
    tbl_pr = _ensure_pr(tbl._tbl, 'tblPr')
    ooxml_order.insert_ordered_child(tbl_pr, _w_el('tblW', {'w': w_dxa * n, 'type': 'dxa'}))
    ooxml_order.insert_ordered_child(tbl_pr, _w_el('jc', {'val': 'center'}))
    ooxml_order.insert_ordered_child(tbl_pr, _w_el('tblLayout', {'type': 'fixed'}))
    borders = _w_el('tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideV'):
        borders.append(_w_el(side, {'val': 'single', 'sz': '4', 'space': '0', 'color': pal['border']}))
    borders.append(_w_el('insideH', {'val': 'nil'}))
    ooxml_order.insert_ordered_child(tbl_pr, borders)
    ooxml_order.normalize_ordered_children(tbl_pr)

    tr_pr = _ensure_pr(tbl.rows[0]._tr, 'trPr')
    ooxml_order.insert_ordered_child(tr_pr, _w_el('cantSplit'))

    for idx, col in enumerate(columns):
        cell = tbl.cell(0, idx)
        tc_pr = _ensure_pr(cell._tc, 'tcPr')
        ooxml_order.insert_ordered_child(tc_pr, _w_el('tcW', {'w': w_dxa, 'type': 'dxa'}))
        _set_cell_shading(cell, pal['zebra'])
        p0 = cell.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p0.paragraph_format.first_line_indent = Cm(0)
        p0.paragraph_format.space_before = Pt(4)
        p0.paragraph_format.space_after = Pt(4)
        if isinstance(col, dict):
            title = str(col.get('title') or '').strip()
            text = str(col.get('text') or '').strip()
            if title:
                rt = p0.add_run(title)
                rt.bold = True
                rt.font.color.rgb = RGBColor.from_string(pal['primary'])
                p1 = cell.add_paragraph()
                p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p1.paragraph_format.first_line_indent = Cm(0)
                append_rich_text(p1, text, color=pal['text'])
            else:
                append_rich_text(p0, text, color=pal['text'])
        else:
            append_rich_text(p0, str(col), color=pal['text'])
    return tbl


def set_section_columns(section, num_cols=2, space_cm=0.75):
    """Configure multi-column newspaper/editorial layout on a Word section."""
    sect_pr = section._sectPr
    cols = sect_pr.find(qn('w:cols'))
    if cols is None:
        cols = OxmlElement('w:cols')
        sect_pr.append(cols)
    cols.set(qn('w:num'), str(int(num_cols)))
    cols.set(qn('w:space'), str(round(space_cm * DXA_PER_CM)))
    cols.set(qn('w:equalWidth'), '1')
    return cols


def _format_bib_entry(entry, idx, style):
    if isinstance(entry, str):
        text = entry.strip()
        if style == 'ieee' and not text.startswith('['):
            return f'[{idx}] {text}'
        return text
    if not isinstance(entry, dict):
        return str(entry)
    authors = str(entry.get('authors') or '').strip()
    year = str(entry.get('year') or '').strip()
    title = str(entry.get('title') or '').strip()
    venue = str(entry.get('venue') or '').strip()
    doi = str(entry.get('doi_or_url') or entry.get('url') or '').strip()
    if style == 'apa':
        parts = []
        if authors:
            parts.append(authors)
        if year:
            parts.append(f'({year}).')
        if title:
            parts.append(f'{title}.')
        if venue:
            parts.append(f'{venue}.')
        if doi:
            parts.append(doi)
        return ' '.join(parts)
    # Default IEEE
    parts = [f'[{idx}]']
    if authors:
        parts.append(f'{authors},')
    if title:
        parts.append(f'"{title},"')
    if venue:
        parts.append(f'{venue},')
    if year:
        parts.append(f'{year}.')
    if doi:
        parts.append(doi)
    return ' '.join(parts)


def add_bibliography(doc, entries, *, style='ieee', title='TÀI LIỆU THAM KHẢO'):
    """Render IEEE or APA bibliography entries using centralized Bibliography style."""
    if style not in ('ieee', 'apa'):
        raise ValueError("Bibliography style must be 'ieee' or 'apa'")
    if title:
        add_h1(doc, title)
    bib_style = 'Bibliography' if 'Bibliography' in doc.styles else 'Normal'
    paragraphs = []
    for idx, entry in enumerate(entries, start=1):
        formatted = _format_bib_entry(entry, idx, style)
        p = doc.add_paragraph(formatted, style=bib_style)
        paragraphs.append(p)
    return paragraphs


def add_running_header_footer(
    doc,
    *,
    header_text=None,
    footer_text=None,
    page_numbers=True,
    show_first=False,
    position='footer',
    size_pt=10.0,
    palette=None,
    profile='academic',
):
    """Configure running header and footer with optional PAGE/NUMPAGES fields."""
    pal = design_profiles.get_palette(palette, profile=profile) if (palette or profile == 'professional') else None
    text_color = pal['muted'] if pal else '000000'
    seen = set()
    for idx, section in enumerate(doc.sections):
        section.different_first_page_header_footer = (idx == 0 and not show_first)
        if header_text:
            hdr = section.header
            if str(hdr.part.partname) not in seen:
                seen.add(str(hdr.part.partname))
                hp = hdr.paragraphs[0] if len(hdr.paragraphs) == 1 and not hdr.paragraphs[0].text else hdr.add_paragraph()
                if 'Normal' in doc.styles:
                    hp.style = doc.styles['Normal']
                hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                hp.paragraph_format.first_line_indent = Cm(0)
                hr = hp.add_run(header_text)
                hr.font.size = Pt(size_pt)
                hr.italic = True
                hr.font.color.rgb = RGBColor.from_string(text_color)

        if footer_text or page_numbers:
            story = getattr(section, position)
            if str(story.part.partname) not in seen or position == 'footer':
                seen.add(str(story.part.partname))
                fp = story.paragraphs[0] if len(story.paragraphs) == 1 and not story.paragraphs[0].text else story.add_paragraph()
                if 'Normal' in doc.styles:
                    fp.style = doc.styles['Normal']
                fp.alignment = WD_ALIGN_PARAGRAPH.CENTER if not footer_text else WD_ALIGN_PARAGRAPH.RIGHT
                fp.paragraph_format.first_line_indent = Cm(0)
                if footer_text:
                    fr = fp.add_run(f'{footer_text}   |   Trang ' if page_numbers else footer_text)
                    fr.font.size = Pt(size_pt)
                    fr.font.color.rgb = RGBColor.from_string(text_color)
                if page_numbers:
                    _append_complex_field(fp, 'PAGE', placeholder='1', size_pt=size_pt, color=text_color)
                    if footer_text:
                        sep_r = fp.add_run(' / ')
                        sep_r.font.size = Pt(size_pt)
                        sep_r.font.color.rgb = RGBColor.from_string(text_color)
                        _append_complex_field(fp, 'NUMPAGES', placeholder='1', size_pt=size_pt, color=text_color)
    _ensure_update_fields(doc)
