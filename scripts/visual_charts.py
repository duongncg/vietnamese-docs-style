"""Generate crisp vector-rasterized charts and technical diagrams with full Vietnamese Unicode support."""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any

import pymupdf

try:
    from . import design_profiles
except ImportError:
    import design_profiles


def _find_vietnamese_font() -> tuple[str | None, str]:
    """Locate a system TrueType font supporting full Vietnamese diacritics."""
    candidates: list[str] = []
    windir = os.environ.get('WINDIR', r'C:\Windows')
    win_fonts = Path(windir) / 'Fonts'
    for name in ('arial.ttf', 'calibri.ttf', 'tahoma.ttf', 'times.ttf', 'segoeui.ttf'):
        candidates.append(str(win_fonts / name))
    for posix_path in (
        '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
        '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf',
        '/usr/share/fonts/truetype/freefont/FreeSans.ttf',
        '/System/Library/Fonts/Supplemental/Arial.ttf',
    ):
        candidates.append(posix_path)
    for c in candidates:
        if Path(c).is_file():
            return c, 'vnfont'
    return None, 'helv'


def _hex_to_rgb01(hex_str: str) -> tuple[float, float, float]:
    h = hex_str.lstrip('#')
    if len(h) != 6:
        return (0.11, 0.21, 0.36)
    return (int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0)


def _series_colors(palette: dict[str, str]) -> list[tuple[float, float, float]]:
    return [
        _hex_to_rgb01(palette.get('primary', '1B365D')),
        _hex_to_rgb01(palette.get('accent', '2B6CB0')),
        (0.18, 0.52, 0.35),
        (0.72, 0.47, 0.12),
        (0.42, 0.27, 0.56),
        (0.55, 0.20, 0.24),
    ]


def _setup_page_font(page: pymupdf.Page) -> tuple[str, pymupdf.Font]:
    font_path, font_name = _find_vietnamese_font()
    if font_path:
        page.insert_font(fontname=font_name, fontfile=font_path)
        return font_name, pymupdf.Font(fontfile=font_path)
    return 'helv', pymupdf.Font('helv')


def _text_width(font_obj: pymupdf.Font, text: str, fontsize: float) -> float:
    return font_obj.text_length(text, fontsize=fontsize)


def _draw_centered_text(
    page: pymupdf.Page,
    font_name: str,
    font_obj: pymupdf.Font,
    cx: float,
    y: float,
    text: str,
    *,
    fontsize: float = 10.0,
    color: tuple[float, float, float] = (0.1, 0.12, 0.16),
) -> None:
    w = _text_width(font_obj, text, fontsize)
    page.insert_text((cx - w / 2.0, y), text, fontname=font_name, fontsize=fontsize, color=color)


def render_bar_chart(spec: dict[str, Any], output_png: str | Path) -> Path:
    """Render a vertical bar chart to PNG using PyMuPDF vector drawing."""
    palette = design_profiles.get_palette(spec.get('palette'), profile=spec.get('profile', 'professional'))
    title = str(spec.get('title') or '').strip()
    categories = [str(c) for c in (spec.get('categories') or [])]
    raw_series = spec.get('series') or []
    if not categories or not raw_series:
        raise ValueError('Bar chart requires non-empty "categories" and "series"')
    y_label = str(spec.get('y_label') or '').strip()
    unit = str(spec.get('unit') or '').strip()

    width, height = 760.0, 420.0
    doc = pymupdf.open()
    page = doc.new_page(width=width, height=height)
    font_name, font_obj = _setup_page_font(page)

    bg_rect = pymupdf.Rect(0, 0, width, height)
    page.draw_rect(bg_rect, color=(0.88, 0.90, 0.93), fill=(1, 1, 1), width=1.0)

    primary_rgb = _hex_to_rgb01(palette['primary'])
    muted_rgb = _hex_to_rgb01(palette['muted'])
    text_rgb = _hex_to_rgb01(palette['text'])
    grid_rgb = (0.87, 0.89, 0.92)
    colors = _series_colors(palette)

    if title:
        _draw_centered_text(page, font_name, font_obj, width / 2.0, 28.0, title, fontsize=13.5, color=primary_rgb)

    plot_l, plot_t, plot_r, plot_b = 72.0, (54.0 if title else 30.0), width - 28.0, height - 68.0
    plot_w = plot_r - plot_l
    plot_h = plot_b - plot_t

    all_vals = [float(v) for s in raw_series for v in (s.get('values') or [])]
    max_val = max(all_vals, default=1.0)
    if max_val <= 0:
        max_val = 1.0
    nice_max = max_val * 1.15

    # Gridlines and Y ticks
    n_ticks = 5
    for i in range(n_ticks + 1):
        frac = i / n_ticks
        y = plot_b - frac * plot_h
        page.draw_line((plot_l, y), (plot_r, y), color=grid_rgb if i > 0 else muted_rgb, width=0.8 if i > 0 else 1.2)
        val = nice_max * frac
        lbl = f'{val:.0f}' if nice_max >= 10 else f'{val:.1f}'
        lw = _text_width(font_obj, lbl, 9.0)
        page.insert_text((plot_l - lw - 6.0, y + 3.0), lbl, fontname=font_name, fontsize=9.0, color=muted_rgb)

    if y_label:
        lbl = f'{y_label} ({unit})' if unit else y_label
        page.insert_text((14.0, plot_t - 10.0), lbl, fontname=font_name, fontsize=9.0, color=muted_rgb)

    # Bars
    n_cats = len(categories)
    n_ser = len(raw_series)
    group_w = plot_w / n_cats
    bar_area_w = group_w * 0.72
    bar_w = bar_area_w / max(1, n_ser)

    for c_idx, cat in enumerate(categories):
        gx0 = plot_l + c_idx * group_w + (group_w - bar_area_w) / 2.0
        for s_idx, ser in enumerate(raw_series):
            vals = ser.get('values') or []
            v = float(vals[c_idx]) if c_idx < len(vals) else 0.0
            bh = max(1.0, (v / nice_max) * plot_h)
            bx0 = gx0 + s_idx * bar_w + 1.5
            bx1 = bx0 + max(4.0, bar_w - 3.0)
            by0 = plot_b - bh
            col = colors[s_idx % len(colors)]
            page.draw_rect(pymupdf.Rect(bx0, by0, bx1, plot_b), color=col, fill=col, width=0.5)
            v_str = f'{v:g}{unit}' if unit and n_ser == 1 else f'{v:g}'
            _draw_centered_text(page, font_name, font_obj, (bx0 + bx1) / 2.0, by0 - 4.0, v_str, fontsize=8.5, color=text_rgb)

        _draw_centered_text(page, font_name, font_obj, plot_l + (c_idx + 0.5) * group_w, plot_b + 16.0, cat, fontsize=9.0, color=text_rgb)

    # Legend
    if n_ser > 1 or raw_series[0].get('name'):
        lx = plot_l
        ly = height - 22.0
        for s_idx, ser in enumerate(raw_series):
            sname = str(ser.get('name') or f'Series {s_idx + 1}')
            col = colors[s_idx % len(colors)]
            page.draw_rect(pymupdf.Rect(lx, ly - 8.0, lx + 12.0, ly + 2.0), color=col, fill=col)
            page.insert_text((lx + 16.0, ly + 1.0), sname, fontname=font_name, fontsize=9.0, color=text_rgb)
            lx += 28.0 + _text_width(font_obj, sname, 9.0)

    out = Path(output_png)
    out.parent.mkdir(parents=True, exist_ok=True)
    page.get_pixmap(matrix=pymupdf.Matrix(2.2, 2.2)).save(str(out))
    doc.close()
    return out


def render_line_chart(spec: dict[str, Any], output_png: str | Path) -> Path:
    """Render a multi-series line chart to PNG using PyMuPDF vector drawing."""
    palette = design_profiles.get_palette(spec.get('palette'), profile=spec.get('profile', 'professional'))
    title = str(spec.get('title') or '').strip()
    categories = [str(c) for c in (spec.get('categories') or [])]
    raw_series = spec.get('series') or []
    if not categories or not raw_series:
        raise ValueError('Line chart requires non-empty "categories" and "series"')
    y_label = str(spec.get('y_label') or '').strip()
    unit = str(spec.get('unit') or '').strip()

    width, height = 760.0, 420.0
    doc = pymupdf.open()
    page = doc.new_page(width=width, height=height)
    font_name, font_obj = _setup_page_font(page)
    page.draw_rect(pymupdf.Rect(0, 0, width, height), color=(0.88, 0.90, 0.93), fill=(1, 1, 1), width=1.0)

    primary_rgb = _hex_to_rgb01(palette['primary'])
    muted_rgb = _hex_to_rgb01(palette['muted'])
    text_rgb = _hex_to_rgb01(palette['text'])
    colors = _series_colors(palette)

    if title:
        _draw_centered_text(page, font_name, font_obj, width / 2.0, 28.0, title, fontsize=13.5, color=primary_rgb)

    plot_l, plot_t, plot_r, plot_b = 72.0, (54.0 if title else 30.0), width - 32.0, height - 68.0
    plot_w = plot_r - plot_l
    plot_h = plot_b - plot_t

    all_vals = [float(v) for s in raw_series for v in (s.get('values') or [])]
    max_val = max(all_vals, default=1.0)
    min_val = min(0.0, min(all_vals, default=0.0))
    span = max(1e-6, (max_val - min_val) * 1.15)
    top_val = min_val + span

    for i in range(6):
        frac = i / 5.0
        y = plot_b - frac * plot_h
        page.draw_line((plot_l, y), (plot_r, y), color=(0.87, 0.89, 0.92) if i > 0 else muted_rgb, width=0.8 if i > 0 else 1.2)
        val = min_val + span * frac
        lbl = f'{val:.0f}' if span >= 10 else f'{val:.1f}'
        lw = _text_width(font_obj, lbl, 9.0)
        page.insert_text((plot_l - lw - 6.0, y + 3.0), lbl, fontname=font_name, fontsize=9.0, color=muted_rgb)

    if y_label:
        lbl = f'{y_label} ({unit})' if unit else y_label
        page.insert_text((14.0, plot_t - 10.0), lbl, fontname=font_name, fontsize=9.0, color=muted_rgb)

    n_cats = len(categories)
    xs = [plot_l + (plot_w * (i / max(1, n_cats - 1))) if n_cats > 1 else plot_l + plot_w / 2.0 for i in range(n_cats)]
    for x, cat in zip(xs, categories):
        _draw_centered_text(page, font_name, font_obj, x, plot_b + 16.0, cat, fontsize=9.0, color=text_rgb)

    for s_idx, ser in enumerate(raw_series):
        vals = [float(v) for v in (ser.get('values') or [])]
        col = colors[s_idx % len(colors)]
        pts = [
            (xs[i], plot_b - ((vals[i] - min_val) / (top_val - min_val)) * plot_h)
            for i in range(min(len(xs), len(vals)))
        ]
        for i in range(len(pts) - 1):
            page.draw_line(pts[i], pts[i + 1], color=col, width=2.2)
        for (px, py), val in zip(pts, vals):
            page.draw_circle((px, py), 4.0, color=(1, 1, 1), fill=col, width=1.2)
            _draw_centered_text(page, font_name, font_obj, px, py - 8.0, f'{val:g}', fontsize=8.0, color=col)

    lx = plot_l
    ly = height - 22.0
    for s_idx, ser in enumerate(raw_series):
        sname = str(ser.get('name') or f'Series {s_idx + 1}')
        col = colors[s_idx % len(colors)]
        page.draw_line((lx, ly - 3.0), (lx + 14.0, ly - 3.0), color=col, width=2.4)
        page.insert_text((lx + 18.0, ly + 1.0), sname, fontname=font_name, fontsize=9.0, color=text_rgb)
        lx += 30.0 + _text_width(font_obj, sname, 9.0)

    out = Path(output_png)
    out.parent.mkdir(parents=True, exist_ok=True)
    page.get_pixmap(matrix=pymupdf.Matrix(2.2, 2.2)).save(str(out))
    doc.close()
    return out


def render_diagram(spec: dict[str, Any], output_png: str | Path) -> Path:
    """Render a layered technical architecture / workflow diagram to PNG."""
    palette = design_profiles.get_palette(spec.get('palette'), profile=spec.get('profile', 'professional'))
    title = str(spec.get('title') or '').strip()
    nodes = spec.get('nodes') or []
    edges = spec.get('edges') or []
    if not nodes:
        raise ValueError('Diagram requires non-empty "nodes"')

    # Group nodes by layer (row)
    layers: dict[int, list[dict[str, Any]]] = {}
    for idx, node in enumerate(nodes):
        layer = int(node.get('layer', idx))
        layers.setdefault(layer, []).append(node)
    sorted_layers = sorted(layers.keys())

    width = 820.0
    layer_h = 98.0
    top_pad = 54.0 if title else 24.0
    height = max(240.0, top_pad + len(sorted_layers) * layer_h + 24.0)

    doc = pymupdf.open()
    page = doc.new_page(width=width, height=height)
    font_name, font_obj = _setup_page_font(page)
    page.draw_rect(pymupdf.Rect(0, 0, width, height), color=(0.88, 0.90, 0.93), fill=(0.985, 0.99, 0.995), width=1.0)

    primary_rgb = _hex_to_rgb01(palette['primary'])
    accent_rgb = _hex_to_rgb01(palette['accent'])
    muted_rgb = _hex_to_rgb01(palette['muted'])
    light_rgb = _hex_to_rgb01(palette['light_bg'])

    if title:
        _draw_centered_text(page, font_name, font_obj, width / 2.0, 28.0, title, fontsize=13.5, color=primary_rgb)

    boxes: dict[str, pymupdf.Rect] = {}
    for row_idx, layer_id in enumerate(sorted_layers):
        row_nodes = layers[layer_id]
        n_cols = len(row_nodes)
        usable_w = width - 64.0
        box_w = min(220.0, (usable_w - (n_cols - 1) * 28.0) / n_cols)
        total_row_w = n_cols * box_w + (n_cols - 1) * 28.0
        start_x = (width - total_row_w) / 2.0
        y0 = top_pad + row_idx * layer_h
        box_h = 56.0
        for col_idx, node in enumerate(row_nodes):
            x0 = start_x + col_idx * (box_w + 28.0)
            rect = pymupdf.Rect(x0, y0, x0 + box_w, y0 + box_h)
            nid = str(node['id'])
            boxes[nid] = rect
            fill_col = _hex_to_rgb01(node['fill']) if node.get('fill') else (light_rgb if row_idx % 2 == 0 else (1, 1, 1))
            border_col = _hex_to_rgb01(node['color']) if node.get('color') else (primary_rgb if row_idx == 0 else accent_rgb)
            page.draw_rect(rect, color=border_col, fill=fill_col, width=1.6, radius=0.12)

            label = str(node.get('label') or nid)
            sublabel = str(node.get('sublabel') or '').strip()
            if sublabel:
                _draw_centered_text(page, font_name, font_obj, (rect.x0 + rect.x1) / 2.0, y0 + 23.0, label, fontsize=10.0, color=primary_rgb)
                _draw_centered_text(page, font_name, font_obj, (rect.x0 + rect.x1) / 2.0, y0 + 40.0, sublabel, fontsize=8.2, color=muted_rgb)
            else:
                _draw_centered_text(page, font_name, font_obj, (rect.x0 + rect.x1) / 2.0, y0 + 32.0, label, fontsize=10.0, color=primary_rgb)

    for edge in edges:
        src_r = boxes.get(str(edge.get('from')))
        dst_r = boxes.get(str(edge.get('to')))
        if src_r is None or dst_r is None:
            continue
        if abs(src_r.y0 - dst_r.y0) < 5.0:
            # Horizontal edge
            if src_r.x1 <= dst_r.x0:
                p1 = (src_r.x1, (src_r.y0 + src_r.y1) / 2.0)
                p2 = (dst_r.x0, (dst_r.y0 + dst_r.y1) / 2.0)
                dx, dy = -6.0, 4.0
            else:
                p1 = (src_r.x0, (src_r.y0 + src_r.y1) / 2.0)
                p2 = (dst_r.x1, (dst_r.y0 + dst_r.y1) / 2.0)
                dx, dy = 6.0, 4.0
            page.draw_line(p1, p2, color=muted_rgb, width=1.4)
            page.draw_line(p2, (p2[0] + dx, p2[1] - dy), color=muted_rgb, width=1.4)
            page.draw_line(p2, (p2[0] + dx, p2[1] + dy), color=muted_rgb, width=1.4)
        else:
            # Vertical edge
            p1 = ((src_r.x0 + src_r.x1) / 2.0, src_r.y1)
            p2 = ((dst_r.x0 + dst_r.x1) / 2.0, dst_r.y0)
            page.draw_line(p1, p2, color=muted_rgb, width=1.4)
            page.draw_line(p2, (p2[0] - 4.0, p2[1] - 6.0), color=muted_rgb, width=1.4)
            page.draw_line(p2, (p2[0] + 4.0, p2[1] - 6.0), color=muted_rgb, width=1.4)
            elabel = str(edge.get('label') or '').strip()
            if elabel:
                _draw_centered_text(page, font_name, font_obj, (p1[0] + p2[0]) / 2.0 + 36.0, (p1[1] + p2[1]) / 2.0 + 3.0, elabel, fontsize=8.0, color=muted_rgb)

    out = Path(output_png)
    out.parent.mkdir(parents=True, exist_ok=True)
    page.get_pixmap(matrix=pymupdf.Matrix(2.2, 2.2)).save(str(out))
    doc.close()
    return out


def render_visual(spec: dict[str, Any], output_png: str | Path) -> Path:
    """Dispatch chart/diagram rendering by spec['kind']."""
    kind = str(spec.get('kind') or 'bar').lower()
    if kind == 'bar':
        return render_bar_chart(spec, output_png)
    if kind == 'line':
        return render_line_chart(spec, output_png)
    if kind == 'diagram':
        return render_diagram(spec, output_png)
    raise ValueError(f'Unsupported visual chart/diagram kind: {kind!r}')
