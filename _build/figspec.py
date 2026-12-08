"""Turn raw chart extractions (charts.py) into compact render specs for assets/js/charts.js.

The spec is deliberately close to what ECharts needs: one entry per figure, each with
panels; each panel has an x axis, one or two y axes, and a flat list of series with
their resolved styles. Helper series (double-line cores, dashed end segments, end
markers, trendlines, shading bands) are produced here so the browser code stays simple.
"""
import math
import re

BG = '#FFF8F3'
ACCENTS = []


def clean(s):
    return re.sub(r'\s+', ' ', s).strip() if isinstance(s, str) else s


def is_num(v):
    return isinstance(v, (int, float)) and v is not None


def plain_color(c):
    return c['c'] if c else None


def dash_of(d):
    return {
        'dash': [6, 4], 'sysDash': [4, 3], 'lgDash': [10, 5], 'sysDot': [2, 3], 'dot': [2, 3],
        'dashDot': [6, 3, 2, 3], 'lgDashDot': [10, 4, 2, 4], 'sysDashDot': [4, 3, 2, 3],
        'lgDashDotDot': [10, 4, 2, 4, 2, 4], 'sysDashDotDot': [4, 3, 2, 3, 2, 3],
    }.get(d) if d and d != 'solid' else None


SYMBOLS = {'circle': 'circle', 'square': 'rect', 'diamond': 'diamond', 'triangle': 'triangle',
           'x': 'x', 'star': 'star', 'plus': 'plus', 'dash': 'dash', 'dot': 'circle', 'auto': 'circle'}


def axis_spec(ax, horizontal_value=False):
    if not ax:
        return {}
    out = {}
    for k in ('min', 'max', 'majorUnit', 'fmt', 'reverse', 'delete', 'title', 'tickLblPos', 'tickLblSkip',
              'crosses', 'crossesAt', 'logBase', 'crossBetween'):
        if k in ax and ax[k] is not None:
            out[k] = ax[k]
    if ax.get('grid'):
        out['grid'] = plain_color(ax['grid'].get('color')) or '#E5E6EB'
    ln = ax.get('line') or {}
    out['line'] = None if ln.get('none') or not ln.get('color') else plain_color(ln.get('color'))
    if ax.get('font', {}).get('rot'):
        out['rotate'] = -ax['font']['rot']
    if ax.get('font', {}).get('sz'):
        out['fontPt'] = ax['font']['sz']
    if ax.get('titleFont', {}).get('rot') is not None:
        out['titleRot'] = ax['titleFont']['rot']
    if ax.get('fmt') == 'General':
        out.pop('fmt')
    return out


def fmt_label(v, fmt):
    """Python-side formatting for category labels (years, small ints)."""
    if v is None:
        return ''
    if isinstance(v, str):
        return clean(v)
    if fmt and fmt not in ('General', '0') and not re.search(r'[ymd]', fmt):
        return {'num': v, 'fmt': fmt}
    if float(v).is_integer():
        return str(int(v))
    return ('%.4f' % v).rstrip('0').rstrip('.')


def excel_date(serial):
    import datetime
    return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(serial))


def build_panel(fig_num, panel, img_wh, names_lookup, multi=False):
    groups = panel['groups']
    axes = {a['id']: a for a in panel['axes']}
    horizontal = any(g['type'] == 'bar' and g.get('barDir') == 'bar' for g in groups)
    has_scatter = any(g['type'] == 'scatter' for g in groups)
    legend_deleted = set((panel.get('legend') or {}).get('deleted', []))

    # --- figure out which value axis each group uses; secondary = right side (or top for horizontal)
    def group_axes(g):
        a1, a2 = (axes.get(g['axIds'][0]), axes.get(g['axIds'][1])) if len(g['axIds']) > 1 else (None, None)
        return a1, a2

    primary_val = None
    for g in groups:
        a1, a2 = group_axes(g)
        if a2 and a2.get('pos') in ('l', 'b') and not primary_val:
            primary_val = a2['id']
    if primary_val is None and groups:
        primary_val = group_axes(groups[0])[1]['id']

    # category axis
    cat_axis = None
    for g in groups:
        a1, _ = group_axes(g)
        if a1 and a1['kind'] in ('catAx', 'dateAx') and not (a1.get('delete') and any(
                x['kind'] in ('catAx', 'dateAx') and not x.get('delete') for x in panel['axes'])):
            cat_axis = a1
            break
    if cat_axis is None:
        cat_axis = next((a for a in panel['axes'] if a['kind'] in ('catAx', 'dateAx')), None)

    spec = {'horizontal': horizontal, 'series': [], 'annotations': [], 'legend': None}

    # ---- categories
    cats = None
    cat_outer = None
    first = next((s for g in groups if g['type'] != 'scatter' for s in g['series'] if s.get('cat') or s.get('val')), None)
    if first is not None:
        raw = first.get('cat') or list(range(1, len(first.get('val') or []) + 1))
        cat_outer = first.get('catOuter')
        is_date = cat_axis is not None and cat_axis['kind'] == 'dateAx' and all(is_num(v) for v in raw if v is not None) \
            and any(v and v > 20000 for v in raw if is_num(v))
        if is_date:
            fmt = cat_axis.get('fmt') or 'mmm'
            dates = [excel_date(v) if v is not None else None for v in raw]
            cats = [d.strftime('%b %d').replace(' 0', ' ') if d else '' for d in dates]
            spec['dateTicks'] = [i for i, d in enumerate(dates) if d and d.day == 1]
            spec['dateLabels'] = [d.strftime('%b') if d else '' for d in dates]
        else:
            cfmt = (cat_axis or {}).get('fmt') if (cat_axis or {}).get('fmt') not in (None, 'General') else first.get('catFmt')
            if all(is_num(v) and float(v).is_integer() and 1000 <= v <= 2300 for v in raw if v is not None):
                cfmt = None  # calendar years: print as-is
            cats = [fmt_label(v, cfmt) for v in raw]
    numeric_cats = first is not None and all(is_num(v) for v in (first.get('cat') or []) if v is not None) and bool(first.get('cat'))

    # x axis type
    use_value_x = has_scatter
    spec['x'] = {}
    if use_value_x:
        # pick the scatter's x axis for range
        sg = next(g for g in groups if g['type'] == 'scatter')
        xa = group_axes(sg)[0]
        spec['x'] = axis_spec(xa)
        spec['x']['type'] = 'value'
        # if a line group with category axis exists and that cat axis is visible, prefer its look
        if cat_axis and not cat_axis.get('delete') and xa and (xa.get('delete') or xa.get('tickLblPos') == 'none'):
            spec['x'].pop('delete', None)
            spec['x']['tickLblPos'] = 'nextTo'
            if cat_axis.get('tickLblSkip'):
                spec['x']['majorUnit'] = spec['x'].get('majorUnit') or cat_axis['tickLblSkip']
            spec['x']['line'] = axis_spec(cat_axis).get('line')
    else:
        spec['x'] = axis_spec(cat_axis)
        spec['x']['type'] = 'category'
        spec['x']['cats'] = cats or []
        if cat_outer:
            spec['x']['outer'] = [{'i': int(k), 't': clean(v)} for k, v in sorted(cat_outer.items())]

    # value axes
    val_axes = [a for a in panel['axes'] if a['kind'] == 'valAx']
    if use_value_x:
        val_axes = [a for a in val_axes if a['pos'] in ('l', 'r')]
    prim = axes.get(primary_val)
    spec['y'] = axis_spec(prim)
    sec_ids = set()
    for g in groups:
        a1, a2 = group_axes(g)
        if a2 and a2['id'] != primary_val and a2['pos'] in (('r',) if not horizontal else ('t', 'r')):
            sec_ids.add(a2['id'])
    if horizontal:
        # In Excel horizontal bars the value axis sits at the bottom/top; keep as "y" in spec terms
        pass
    if sec_ids:
        sid = sorted(sec_ids)[0]
        sa = axes[sid]
        # a secondary axis that is deleted or unlabeled but has the same range just duplicates primary
        spec['y2'] = axis_spec(sa)

    # ---- series
    # Excel legend entries are numbered by display position: chart groups in order, series by c:order
    legend_pos = {}
    k = 0
    for g in groups:
        for ss in sorted(g['series'], key=lambda x: x['order']):
            legend_pos[id(ss)] = k
            k += 1
    order = 0
    bar_groups = [g for g in groups if g['type'] == 'bar']
    combo = len(groups) > 1
    for gi, g in enumerate(groups):
        a1, a2 = group_axes(g)
        yidx = 1 if (a2 and a2['id'] in sec_ids) else 0
        n_series = len(g['series'])
        grouping = g.get('grouping', 'standard')
        stack = None
        if grouping in ('stacked', 'percentStacked'):
            stack = 'g%d' % gi
        band = False
        if g['type'] == 'bar' and combo and g.get('gapWidth', 150) == 0:
            vals = set()
            for s in g['series']:
                vals |= {abs(round(v, 6)) for v in (s.get('val') or []) if is_num(v) and v != 0}
            band = len(vals) <= 2
        for si, s in enumerate(g['series']):
            name = clean(s.get('name') or '')
            line = s.get('line') or {}
            fill = s.get('fill')
            marker = s.get('marker') or {}
            ser = {'name': name, 'kind': g['type'], 'yAxis': yidx, 'id': 's%d' % order}
            order += 1
            if legend_pos[id(s)] in legend_deleted or not name:
                ser['noLegend'] = True
            auto = ACCENTS[s['idx'] % len(ACCENTS)] if ACCENTS else '#1C1678'
            if g['type'] == 'scatter':
                xs = s.get('x') or list(range(1, len(s.get('y') or []) + 1))
                ys = s.get('y') or []
                ser['data'] = [[x, y] if (is_num(x) and is_num(y)) else None for x, y in zip(xs, ys)]
                has_line = not line.get('none') and line.get('color') is not None
                ser['kind'] = 'line' if has_line else 'scatter'
                if has_line and marker.get('symbol') in (None, 'none') and s.get('trendline') is None and not s.get('dLbls'):
                    ser['kind'] = 'line'
            else:
                vals = s.get('val') or []
                if use_value_x and numeric_cats:
                    cv = s.get('cat') or []
                    ser['data'] = [[c, v] if (is_num(c) and is_num(v)) else None for c, v in zip(cv, vals)]
                else:
                    ser['data'] = [v if is_num(v) else None for v in vals]
                    if cats and len(ser['data']) < len(cats):
                        ser['data'] += [None] * (len(cats) - len(ser['data']))
            # style
            if g['type'] in ('bar', 'area') or (g['type'] == 'scatter' and ser['kind'] == 'scatter'):
                ser['color'] = plain_color(fill) or plain_color(marker.get('fill')) or plain_color(line.get('color')) or auto
                if fill and fill.get('a') is not None:
                    ser['alpha'] = fill['a']
            else:
                ser['color'] = plain_color(line.get('color')) or plain_color(marker.get('fill')) or auto
            if g['type'] in ('line', 'scatter') or ser['kind'] == 'line':
                ser['width'] = line.get('w', 2.25)
                if line.get('none'):
                    ser['width'] = 0
                d = dash_of(line.get('dash'))
                if d:
                    ser['dash'] = d
                if line.get('cmpd') == 'dbl':
                    ser['double'] = True
            if g['type'] == 'area' and line and not line.get('none') and line.get('color'):
                ser['lineColor'] = plain_color(line.get('color'))
                ser['width'] = line.get('w', 0)
            if g['type'] == 'bar':
                ser['kind'] = 'band' if band else 'bar'
                if line and not line.get('none') and line.get('color'):
                    ser['border'] = plain_color(line['color'])
            sym = marker.get('symbol')
            if sym and sym != 'none' and (g['type'] in ('line', 'scatter')):
                ser['symbol'] = SYMBOLS.get(sym, 'circle')
                ser['symbolSize'] = marker.get('size', 5)
                mf = marker.get('fill')
                if mf:
                    ser['mFill'] = mf['c']
                    if mf.get('a') is not None:
                        ser['mAlpha'] = mf['a']
                elif marker.get('noFill'):
                    ser['mFill'] = None
                ml = marker.get('line') or {}
                if ml.get('color'):
                    ser['mLine'] = ml['color']['c']
            elif g['type'] == 'line' and sym is None and g.get('marker', None) is None:
                pass
            if stack:
                ser['stack'] = stack
            if grouping == 'percentStacked':
                ser['pct'] = True
            if s.get('smooth'):
                ser['smooth'] = True
            fmt = s.get('valFmt') or s.get('yFmt')
            if fmt and fmt != 'General':
                ser['fmt'] = fmt
            # per-point overrides
            pcolors = {}
            seg_dash = {}
            pmarks = {}
            for dp in s.get('dPt') or []:
                if dp.get('fill'):
                    pcolors[dp['idx']] = dp['fill']['c']
                if dp.get('line', {}).get('dash') and g['type'] in ('line', 'scatter'):
                    seg_dash[dp['idx']] = dash_of(dp['line']['dash'])
                if dp.get('marker'):
                    m = dp['marker']
                    if m.get('symbol') and m['symbol'] != 'none':
                        pmarks[dp['idx']] = {'symbol': SYMBOLS.get(m['symbol'], 'circle'), 'size': m.get('size', 5),
                                             'fill': (m.get('fill') or {}).get('c') or ser['color']}
            if pcolors and g['type'] == 'bar':
                ser['pointColors'] = {str(k): v for k, v in pcolors.items()}
            if pmarks:
                ser['pointMarks'] = {str(k): v for k, v in pmarks.items()}
            if seg_dash:
                ser['segDash'] = {str(k): v for k, v in seg_dash.items()}
            # data labels
            dl = s.get('dLbls')
            gdl = g.get('dLbls') or {}
            lab = None
            if dl and not dl.get('delete'):
                items = {}
                for it in dl.get('items', []):
                    if it.get('delete'):
                        items[it['idx']] = {'hide': True}
                        continue
                    t = it.get('text')
                    if it.get('cellrange') and dl.get('range'):
                        t = dl['range'].get(it['idx'])
                    entry = {}
                    if t and t != '[CELLRANGE]':
                        entry['text'] = clean(t)
                    if it.get('pos'):
                        entry['pos'] = it['pos']
                    if it.get('dx') is not None:
                        entry['dx'] = it['dx']; entry['dy'] = it.get('dy', 0)
                    if it.get('showVal') is False and not entry.get('text'):
                        entry['hide'] = True
                    if entry:
                        items[it['idx']] = entry
                if dl.get('showVal') or any(v.get('text') for v in items.values()):
                    lab = {'show': bool(dl.get('showVal')), 'pos': dl.get('pos'), 'fmt': dl.get('fmt')}
                    if dl.get('font', {}).get('sz'):
                        lab['pt'] = dl['font']['sz']
                    if dl.get('font', {}).get('b'):
                        lab['bold'] = True
                    if dl.get('color'):
                        lab['color'] = dl['color']['c']
                    if items:
                        lab['items'] = {str(k): v for k, v in items.items()}
            elif not dl and gdl.get('showVal'):
                lab = {'show': True, 'pos': gdl.get('pos'), 'fmt': gdl.get('fmt')}
            # shading bands carry no value labels (Excel hides them: the bars run past the axis max)
            if lab and band and not any(v.get('text') for v in (lab.get('items') or {}).values()):
                lab = None
            if lab:
                ser['labels'] = lab
            # error bars
            for eb in s.get('errBars') or []:
                if eb.get('errValType') == 'cust':
                    ser['err'] = {'plus': eb.get('plus'), 'minus': eb.get('minus'),
                                  'type': eb.get('errBarType', 'both'),
                                  'color': plain_color((eb.get('line') or {}).get('color')) or '#000000',
                                  'width': (eb.get('line') or {}).get('w', 1),
                                  'dash': dash_of((eb.get('line') or {}).get('dash')),
                                  'cap': not eb.get('noEndCap')}
                elif eb.get('errValType') in ('fixedVal', 'percentage'):
                    ser['err'] = {'fixed': eb.get('val'), 'kind': eb['errValType'], 'type': eb.get('errBarType', 'both'),
                                  'color': plain_color((eb.get('line') or {}).get('color')) or '#000000',
                                  'width': (eb.get('line') or {}).get('w', 1), 'cap': not eb.get('noEndCap')}
            # scatter point names from the worksheet (for tooltips)
            if g['type'] == 'scatter' and names_lookup and s.get('xRef'):
                nm = names_lookup(s['xRef'])
                if nm:
                    ser['pointNames'] = nm
            if g['type'] == 'bar':
                ser['slot'] = si
                ser['slots'] = n_series
            spec['series'].append(ser)
            # trendline helper
            tl = s.get('trendline')
            if tl and tl.get('type') == 'linear' and ser['kind'] == 'scatter':
                pts = [p for p in ser['data'] if p]
                if len(pts) > 1:
                    n = len(pts)
                    mx = sum(p[0] for p in pts) / n; my = sum(p[1] for p in pts) / n
                    sxx = sum((p[0] - mx) ** 2 for p in pts)
                    b = sum((p[0] - mx) * (p[1] - my) for p in pts) / sxx if sxx else 0
                    a = my - b * mx
                    x0 = min(p[0] for p in pts); x1 = max(p[0] for p in pts)
                    tline = tl.get('line') or {}
                    spec['series'].append({
                        'name': clean(tl.get('name') or 'Linear trend'), 'kind': 'line', 'helper': True, 'noLegend': True,
                        'data': [[x0, a + b * x0], [x1, a + b * x1]], 'yAxis': yidx, 'id': 's%d' % order,
                        'color': plain_color(tline.get('color')) or '#A6A6A6', 'width': tline.get('w', 1.5),
                        'dash': dash_of(tline.get('dash')) or [6, 4]})
                    order += 1
        if g['type'] == 'bar':
            gap = g.get('gapWidth', 150) / 100.0
            ov = g.get('overlap', 0) / 100.0
            nslots = 1 if stack else n_series
            if g.get('overlap', 0) >= 100:
                nslots = 1
            spec['barCategoryGap'] = round(100 * gap / (nslots - (nslots - 1) * ov + gap), 2) if (nslots - (nslots - 1) * ov + gap) else 20
            spec['barGap'] = round(-ov * 100, 1)
            for ser in spec['series']:
                if ser.get('slots') and (stack or g.get('overlap', 0) >= 100) and ser['kind'] in ('bar', 'band'):
                    ser['slot'] = 0; ser['slots'] = 1

    # percent stacking -> normalize
    pct = [s for s in spec['series'] if s.get('pct')]
    if pct:
        n = max(len(s['data']) for s in pct)
        for i in range(n):
            tot = sum((s['data'][i] or 0) for s in pct if i < len(s['data']))
            for s in pct:
                if i < len(s['data']) and s['data'][i] is not None and tot:
                    s['data'][i] = s['data'][i] / tot
        if spec['y'].get('max', 1) > 1.5:
            spec['y']['max'] = 1
        spec['y'].setdefault('fmt', '0%')
        for s in pct:
            s['fmt'] = '0%'

    # ---- legend
    lg = panel.get('legend')
    if lg:
        items = []
        for s in spec['series']:
            if s.get('noLegend') or s.get('helper') or s.get('part'):
                continue
            items.append(s['id'])
        spec['legend'] = {'pos': lg.get('pos'), 'items': items}

    # ---- plot area + annotations
    pl = panel.get('plotLayout') or {}
    plot = {'x': pl.get('x', 0.1), 'y': pl.get('y', 0.2), 'w': pl.get('w', 0.8), 'h': pl.get('h', 0.6)}
    if pl.get('layoutTarget') != 'inner' and pl:
        # outer layout includes tick labels; shrink a little
        plot = {'x': plot['x'] + 0.06, 'y': plot['y'] + 0.02, 'w': plot['w'] - 0.08, 'h': plot['h'] - 0.08}
    spec['plot'] = {k: round(v, 4) for k, v in plot.items()}
    texts = panel['text']
    # in a multi-panel figure, an all-bold label wholly above the plot and starting in its left margin
    # (e.g. "Children 0-12") is the panel's heading, not an annotation
    if multi and not texts.get('heading'):
        for a in texts['annotations']:
            b = a.get('box')
            rs = [r for p in a['paras'] for r in p['runs'] if r['t'].strip()]
            if b and rs and all(r.get('b') for r in rs) and b.get('y2', b['y']) <= plot['y'] + 0.01 and b['x'] <= plot['x']:
                texts['heading'] = a
                texts['annotations'] = [x for x in texts['annotations'] if x is not a]
                break
    notes = []
    for a in texts['annotations']:
        b = a['box'] or {'x': 0, 'y': 0, 'x2': 1, 'y2': 1}
        bottom = plot['y'] + plot['h']
        szs = [r.get('sz') for p in a['paras'] for r in p['runs'] if r.get('sz')] + [p.get('sz') for p in a['paras'] if p.get('sz')]
        pt = max(szs) if szs else 9
        if b['y'] >= bottom - 0.02 and len(a['text']) > 50:
            notes.append(a['text'])
            continue
        runs = []
        for p in a['paras']:
            for r in p['runs']:
                runs.append({'t': r['t'], 'b': r.get('b', False), 'color': (r.get('color') or {}).get('c'),
                             'pt': r.get('sz') or p.get('sz') or pt})
            runs.append({'t': '\n'})
        if runs:
            runs.pop()
        algn = next((p.get('algn') for p in a['paras'] if p.get('algn')), None)
        spec['annotations'].append({
            'runs': runs,
            'x': round((b['x'] - plot['x']) / plot['w'], 4), 'y': round((b['y'] - plot['y']) / plot['h'], 4),
            'x2': round((b.get('x2', b['x'] + 0.2) - plot['x']) / plot['w'], 4),
            'y2': round((b.get('y2', b['y'] + 0.05) - plot['y']) / plot['h'], 4),
            'align': {'ctr': 'center', 'r': 'right'}.get(algn, 'left'), 'pt': pt,
            'vert': a.get('vert'), 'rot': a.get('rot')})
    spec['notes'] = notes
    # vertical extent used (fractions of chart space) -> canvas height ratio
    ys = [plot['y'], plot['y'] + plot['h']]
    for a in texts['annotations']:
        b = a['box']
        if b and a['text'] not in notes:
            ys += [b['y'], b.get('y2', b['y'])]
    top = min(ys)
    bot = max(plot['y'] + plot['h'] + 0.07, max(ys))
    w, h = img_wh
    spec['ratio'] = round((bot - top) * h / w, 4)
    spec['imgW'] = w
    span = bot - top
    spec['pad'] = {'l': round(plot['x'], 4), 'r': round(max(0, 1 - plot['x'] - plot['w']), 4),
                   't': round((plot['y'] - top) / span, 4), 'b': round((bot - plot['y'] - plot['h']) / span, 4)}
    return spec


def panel_text(panel):
    t = panel['text']

    def txt(s):
        return clean_lines(s['text']) if s else None
    return {
        'title': txt(t['title']) if t['title'] else clean_lines(panel.get('chartTitle')),
        'heading': txt(t.get('heading')),
        'subtitle': clean_lines('\n'.join(s['text'] for s in t['subtitle'])) if t['subtitle'] else None,
        'source': clean_lines(t['source']['text']) if t['source'] else None,
    }


def clean_lines(s):
    if not s:
        return s
    lines = [re.sub(r'[ \t]+', ' ', x).strip() for x in s.split('\n')]
    return '\n'.join(x for x in lines if x)


def pick_stack(f, panels, iw, ih):
    """A tab may hold charts in more than one column (e.g. an old draft beside the figure). Charts in one
    column form a stack; keep the stack whose stacked shape best matches the report's image."""
    cols = {}
    for p in panels:
        cols.setdefault(p['anchor']['from'][1], []).append(p)
    if len(cols) < 2 or any(not p['anchor'].get('size') for p in panels):
        return panels

    def misfit(stack):
        w = max(p['anchor']['size'][0] for p in stack)
        h = sum(p['anchor']['size'][1] for p in stack)
        return abs(math.log((h / w) / (ih / iw)))
    best = min(cols.values(), key=misfit)
    dropped = [p for p in panels if p not in best]
    print('  note: %s has charts in %d columns; using the %d-chart stack that matches the report image, '
          'leaving out %s' % (f['sheet'], len(cols), len(best),
                              ', '.join(repr(panel_text(p)['title']) for p in dropped)))
    return best


def build_figures(raw_figs, img_sizes, names_lookup=None, overrides=None, accents=None):
    global ACCENTS
    ACCENTS = accents or []
    out = []
    overrides = overrides or {}
    for f in raw_figs:
        panels = f['panels']
        # drop exact duplicate panels (same title + same data)
        uniq = []
        for p in panels:
            key = (str(panel_text(p)), str([[s.get('val') or s.get('y') for s in g['series']] for g in p['groups']]))
            if key not in [u[0] for u in uniq]:
                uniq.append((key, p))
        panels = [p for _, p in uniq]
        iw, ih = img_sizes[f['num']]
        panels = pick_stack(f, panels, iw, ih)
        fig = {'n': f['num'], 'panels': []}
        texts = [panel_text(p) for p in panels]
        fig['title'] = next((t['title'] for t in texts if t['title'] and t['title'].strip()), '')
        fig['subtitle'] = texts[0]['subtitle'] if len(panels) == 1 else None
        srcs = [t['source'] for t in texts if t['source']]
        fig['source'] = srcs[0] if srcs else None
        notes = []
        for i, p in enumerate(panels):
            ps = build_panel(f['num'], p, (iw, ih / len(panels)), names_lookup, multi=len(panels) > 1)
            if len(panels) > 1:
                heading = texts[i]['title'] if i > 0 and texts[i]['title'] and texts[i]['title'].strip() != fig['title'] else None
                ps['heading'] = panel_text(p)['heading'] or heading   # re-read: build_panel may find a heading
                ps['sub'] = texts[i]['subtitle']
            notes += ps.pop('notes')
            fig['panels'].append(ps)
        fig['notes'] = notes
        ov = overrides.get(f['num'])
        if ov:
            ov(fig)
        out.append(fig)
    return out
