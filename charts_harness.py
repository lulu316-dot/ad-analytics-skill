import html

from schemas import ChartSpec


主色 = "#0877B5"
辅色 = "#008F76"
警示色 = "#E87924"
网格色 = "#D7E2E6"
文字色 = "#102C43"


def _esc(value):
    return html.escape(str(value))


def _bar(spec: ChartSpec) -> str:
    values = next(iter(spec.series.values()))
    maximum = max(values) if values else 1
    maximum = maximum or 1
    width, left, row_h = 700, 150, 42
    parts = []
    annotation_map = {a.index: a.label for a in spec.annotations}
    for i, (label, value) in enumerate(zip(spec.labels, values)):
        y = 18 + i * row_h
        bar_w = max(2, 470 * value / maximum)
        color = 警示色 if i in annotation_map else 主色
        parts.append(f'<text x="0" y="{y+15}" fill="{文字色}" font-size="13">{_esc(label)}</text>')
        parts.append(f'<rect x="{left}" y="{y}" width="{bar_w:.1f}" height="22" fill="{color}"/>')
        parts.append(f'<text x="{left+bar_w+8:.1f}" y="{y+15}" fill="{文字色}" font-size="12">{value:,.2f}</text>')
        if i in annotation_map:
            parts.append(f'<text x="{left}" y="{y+36}" fill="{警示色}" font-size="11">{_esc(annotation_map[i])}</text>')
    height = 35 + len(values) * row_h
    return f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="{_esc(spec.title)}">{"".join(parts)}</svg>'


def _line(spec: ChartSpec) -> str:
    width, height, left, top, plot_w, plot_h = 760, 300, 48, 24, 670, 210
    all_values = [v for values in spec.series.values() for v in values]
    low, high = min(all_values), max(all_values)
    span = high - low or 1
    count = max(len(spec.labels) - 1, 1)
    parts = [f'<line x1="{left}" y1="{top+plot_h}" x2="{left+plot_w}" y2="{top+plot_h}" stroke="{网格色}"/>']
    colors = [主色, 辅色, 警示色]
    for s_index, (name, values) in enumerate(spec.series.items()):
        points = []
        for i, value in enumerate(values):
            x = left + plot_w * i / count
            y = top + plot_h * (high - value) / span
            points.append(f"{x:.1f},{y:.1f}")
        color = colors[s_index % len(colors)]
        parts.append(f'<polyline points="{" ".join(points)}" fill="none" stroke="{color}" stroke-width="2.25"/>')
        parts.append(f'<text x="{left+s_index*130}" y="{height-12}" fill="{color}" font-size="12">● {_esc(name)}</text>')
    for i in sorted({0, len(spec.labels)//2, len(spec.labels)-1}):
        x = left + plot_w * i / count
        parts.append(f'<text x="{x:.1f}" y="{top+plot_h+22}" text-anchor="middle" fill="{文字色}" font-size="11">{_esc(spec.labels[i])}</text>')
    for annotation in spec.annotations:
        if 0 <= annotation.index < len(spec.labels):
            value = next(iter(spec.series.values()))[annotation.index]
            x = left + plot_w * annotation.index / count
            y = top + plot_h * (high - value) / span
            parts.append(f'<circle cx="{x:.1f}" cy="{y:.1f}" r="5" fill="{警示色}"/>')
            parts.append(f'<text x="{x+8:.1f}" y="{max(14,y-9):.1f}" fill="{警示色}" font-size="11">{_esc(annotation.label)}</text>')
    return f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="{_esc(spec.title)}">{"".join(parts)}</svg>'


def _dual_axis(spec: ChartSpec) -> str:
    items = list(spec.series.items())[:2]
    if len(items) < 2:
        return _line(spec)
    width, height, left, top, plot_w, plot_h = 760, 310, 54, 28, 640, 210
    count = max(len(spec.labels) - 1, 1)
    parts = [f'<line x1="{left}" y1="{top+plot_h}" x2="{left+plot_w}" y2="{top+plot_h}" stroke="{网格色}"/>']
    for s_index, (name, values) in enumerate(items):
        low, high = min(values), max(values)
        span = high - low or 1
        points = []
        for i, value in enumerate(values):
            x = left + plot_w * i / count
            y = top + plot_h * (high - value) / span
            points.append(f"{x:.1f},{y:.1f}")
        color = [主色, 警示色][s_index]
        parts.append(f'<polyline points="{" ".join(points)}" fill="none" stroke="{color}" stroke-width="2.25"/>')
        anchor = "start" if s_index == 0 else "end"
        x_label = left if s_index == 0 else left + plot_w
        parts.append(f'<text x="{x_label}" y="15" text-anchor="{anchor}" fill="{color}" font-size="11">{_esc(name)}｜{low:,.2f}—{high:,.2f}</text>')
    for i in sorted({0, len(spec.labels)//2, len(spec.labels)-1}):
        x = left + plot_w * i / count
        parts.append(f'<text x="{x:.1f}" y="{top+plot_h+22}" text-anchor="middle" fill="{文字色}" font-size="11">{_esc(spec.labels[i])}</text>')
    return f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="{_esc(spec.title)}">{"".join(parts)}</svg>'


def _scatter(spec: ChartSpec) -> str:
    items = list(spec.series.items())[:2]
    if len(items) < 2:
        return _bar(spec)
    x_name, xs = items[0]
    y_name, ys = items[1]
    width, height, left, top, plot_w, plot_h = 760, 310, 58, 24, 650, 220
    xmin, xmax = min(xs), max(xs); ymin, ymax = min(ys), max(ys)
    xspan, yspan = xmax-xmin or 1, ymax-ymin or 1
    parts = [f'<line x1="{left}" y1="{top+plot_h}" x2="{left+plot_w}" y2="{top+plot_h}" stroke="{网格色}"/><line x1="{left}" y1="{top}" x2="{left}" y2="{top+plot_h}" stroke="{网格色}"/>']
    for i, (xv, yv) in enumerate(zip(xs, ys)):
        x = left + plot_w*(xv-xmin)/xspan; y = top + plot_h*(ymax-yv)/yspan
        label = spec.labels[i] if i < len(spec.labels) else str(i+1)
        parts.append(f'<circle cx="{x:.1f}" cy="{y:.1f}" r="6" fill="{警示色}" fill-opacity=".82"/><text x="{x+8:.1f}" y="{y-7:.1f}" fill="{文字色}" font-size="11">{_esc(label)}</text>')
    parts.append(f'<text x="{left+plot_w}" y="{height-12}" text-anchor="end" fill="{文字色}" font-size="11">{_esc(x_name)}</text><text x="8" y="{top}" fill="{文字色}" font-size="11">{_esc(y_name)}</text>')
    return f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="{_esc(spec.title)}">{"".join(parts)}</svg>'


def _stacked_bar(spec: ChartSpec) -> str:
    if len(spec.series) == 1:
        return _bar(spec)
    width, left, row_h = 760, 145, 40
    colors = [主色, 辅色, 警示色, "#6FAF9E"]
    totals = [sum(values[i] for values in spec.series.values()) for i in range(len(spec.labels))]
    maximum = max(totals) or 1
    parts = []
    for i, label in enumerate(spec.labels):
        y = 18+i*row_h; x = left
        parts.append(f'<text x="0" y="{y+15}" fill="{文字色}" font-size="12">{_esc(label)}</text>')
        for s_index, values in enumerate(spec.series.values()):
            bar_w = 500*values[i]/maximum
            parts.append(f'<rect x="{x:.1f}" y="{y}" width="{bar_w:.1f}" height="22" fill="{colors[s_index%len(colors)]}"/>')
            x += bar_w
        parts.append(f'<text x="{x+7:.1f}" y="{y+15}" fill="{文字色}" font-size="11">{totals[i]:,.2f}</text>')
    height = 42+len(spec.labels)*row_h
    return f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="{_esc(spec.title)}">{"".join(parts)}</svg>'


def _heatmap(spec: ChartSpec) -> str:
    columns = list(spec.series.items())
    values = [v for _, series in columns for v in series]
    low, high = min(values), max(values); span = high-low or 1
    cell_w, cell_h, left, top = 92, 34, 120, 42
    width = left + cell_w*len(columns) + 20; height = top + cell_h*len(spec.labels) + 20
    parts = []
    for c, (name, series) in enumerate(columns):
        parts.append(f'<text x="{left+c*cell_w+cell_w/2}" y="24" text-anchor="middle" fill="{文字色}" font-size="11">{_esc(name)}</text>')
        for r, value in enumerate(series):
            opacity = .18 + .72*(value-low)/span
            text_color = "#FFFFFF" if opacity > .55 else 文字色
            parts.append(f'<rect x="{left+c*cell_w}" y="{top+r*cell_h}" width="{cell_w-2}" height="{cell_h-2}" fill="{辅色}" fill-opacity="{opacity:.2f}"/><text x="{left+c*cell_w+cell_w/2}" y="{top+r*cell_h+21}" text-anchor="middle" fill="{text_color}" font-size="10">{value:,.1f}</text>')
    for r, label in enumerate(spec.labels):
        parts.append(f'<text x="0" y="{top+r*cell_h+21}" fill="{文字色}" font-size="11">{_esc(label)}</text>')
    return f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="{_esc(spec.title)}">{"".join(parts)}</svg>'


def render_chart(spec: ChartSpec) -> str:
    renderers = {
        "bar": _bar,
        "dual_axis": _dual_axis,
        "trend_line": _line,
        "scatter": _scatter,
        "funnel": _bar,
        "stacked_bar": _stacked_bar,
        "heatmap": _heatmap,
    }
    graphic = renderers[spec.chart_type](spec)
    figure_no = spec.id.removeprefix("CH")
    return f'''<figure class="chart-card"><header><div class="chart-label">图表 {figure_no}</div><h3>{_esc(spec.title)}</h3><p>{_esc(spec.subtitle)}</p><span>{_esc(spec.unit)}</span></header>{graphic}<figcaption><strong>图表解释</strong><p>{_esc(spec.takeaway)}</p><small>{_esc(spec.source_note)}</small></figcaption></figure>'''


def render_table(spec: ChartSpec) -> str:
    head = "".join(f"<th>{_esc(x)}</th>" for x in spec.table_columns)
    body = "".join("<tr>" + "".join(f"<td>{_esc(x)}</td>" for x in row) + "</tr>" for row in spec.table_rows[:10])
    return f'<div class="side-table"><table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table></div>'
