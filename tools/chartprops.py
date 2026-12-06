"""Extra chart properties (3D shape, gaps, view, axes, fonts) read from a chart part."""
NS = {'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}


def _val(el, path, cast=str, default=None):
    e = el.find(path, NS)
    if e is None or e.get('val') is None:
        return default
    return cast(e.get('val'))


def _font(ax):
    d = ax.find('c:txPr//a:defRPr', NS)
    if d is None:
        return {}
    out = {}
    if d.get('sz'):
        out['sz'] = int(d.get('sz')) / 100
    if d.get('b') is not None:
        out['b'] = d.get('b') == '1'
    return out


def chart_props(cx):
    plot = cx.find('.//c:plotArea', NS)
    bar = plot.find('c:bar3DChart', NS)
    if bar is None:
        bar = plot.find('c:barChart', NS)
    ml = plot.find('c:layout/c:manualLayout', NS)
    layout = None
    if ml is not None:
        layout = {k: float(ml.find('c:' + k, NS).get('val')) for k in ('x', 'y', 'w', 'h') if ml.find('c:' + k, NS) is not None}
    v3 = cx.find('.//c:view3D', NS)
    cat = plot.find('c:catAx', NS)
    val = plot.find('c:valAx', NS)
    sers = []
    for s in bar.findall('c:ser', NS):
        ln = s.find('c:spPr/a:ln', NS)
        outline = None
        if ln is not None and ln.find('a:solidFill', NS) is not None:
            outline = {'w': int(ln.get('w', '9525')) / 12700, 'color': '#000000'}
            clr = ln.find('a:solidFill/a:srgbClr', NS)
            if clr is not None:
                outline['color'] = '#' + clr.get('val')
        sers.append(outline)
    return {
        'shape': _val(bar, 'c:shape', str, 'box'),
        'gapWidth': _val(bar, 'c:gapWidth', int, 150),
        'gapDepth': _val(bar, 'c:gapDepth', int, 150),
        'grouping': _val(bar, 'c:grouping', str, 'clustered'),
        'view3D': ({'rotX': _val(v3, 'c:rotX', int, 15), 'rotY': _val(v3, 'c:rotY', int, 20), 'rAngAx': _val(v3, 'c:rAngAx', int, 0) == 1} if v3 is not None else None),
        'rounded': _val(cx, 'c:roundedCorners', int, 0) == 1,
        'legend': cx.find('.//c:chart/c:legend', NS) is not None,
        'layout': layout,
        'catFmt': cat.find('c:numFmt', NS).get('formatCode') if cat is not None and cat.find('c:numFmt', NS) is not None else 'General',
        'valFmt': val.find('c:numFmt', NS).get('formatCode') if val is not None and val.find('c:numFmt', NS) is not None else 'General',
        'grid': val is not None and val.find('c:majorGridlines', NS) is not None,
        'catFont': _font(cat) if cat is not None else {},
        'valFont': _font(val) if val is not None else {},
        'outline': sers,
    }
