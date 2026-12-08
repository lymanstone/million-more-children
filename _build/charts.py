"""Extract every Excel chart in the figures workbook into a plain JSON spec.

Each figure sheet ("Fig N- ...") becomes one entry with its title, subtitle,
source note, extra text annotations, and one or more chart panels. Each panel
keeps the chart's cached series data, colors, line styles, axes, and layout so
the web page can redraw it as an interactive chart.
"""
import colorsys
import os
import re
import zipfile
from lxml import etree

NS = {
    'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
    'cdr': 'http://schemas.openxmlformats.org/drawingml/2006/chartDrawing',
    's': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    'c16r3': 'http://schemas.microsoft.com/office/drawing/2017/03/chart',
}
A = '{%s}' % NS['a']
C = '{%s}' % NS['c']


class Book:
    def __init__(self, path):
        self.z = zipfile.ZipFile(path)
        self.names = set(self.z.namelist())
        self.theme = self._theme()

    def xml(self, name):
        return etree.fromstring(self.z.read(name))

    def rels(self, name):
        d, b = os.path.split(name)
        rn = d + '/_rels/' + b + '.rels'
        if rn not in self.names:
            return {}
        out = {}
        for e in self.xml(rn):
            tgt = e.get('Target')
            full = os.path.normpath(os.path.join(d, tgt)).replace('\\', '/')
            out[e.get('Id')] = (e.get('Type').split('/')[-1], full)
        return out

    def _theme(self):
        t = self.xml('xl/theme/theme1.xml')
        cs = t.find('.//a:clrScheme', NS)
        out = {}
        for el in cs:
            tag = etree.QName(el).localname
            child = el[0]
            if etree.QName(child).localname == 'sysClr':
                out[tag] = child.get('lastClr') or ('000000' if child.get('val') == 'windowText' else 'FFFFFF')
            else:
                out[tag] = child.get('val')
        out['tx1'] = out.get('dk1'); out['bg1'] = out.get('lt1')
        out['tx2'] = out.get('dk2'); out['bg2'] = out.get('lt2')
        return out


# ---------------------------------------------------------------- colors
def _apply_mods(hexclr, el):
    r, g, b = [int(hexclr[i:i + 2], 16) / 255 for i in (0, 2, 4)]
    alpha = 1.0
    for m in el:
        tag = etree.QName(m).localname
        v = int(m.get('val', '0')) / 100000
        if tag in ('lumMod', 'lumOff'):
            h, l, s = colorsys.rgb_to_hls(r, g, b)
            l = l * v if tag == 'lumMod' else min(1, l + v)
            r, g, b = colorsys.hls_to_rgb(h, l, s)
        elif tag == 'tint':
            r, g, b = [x + (1 - x) * (1 - v) for x in (r, g, b)]
        elif tag == 'shade':
            r, g, b = [x * v for x in (r, g, b)]
        elif tag == 'satMod':
            h, l, s = colorsys.rgb_to_hls(r, g, b)
            r, g, b = colorsys.hls_to_rgb(h, l, min(1, s * v))
        elif tag == 'alpha':
            alpha = v
    hx = '#%02X%02X%02X' % tuple(round(max(0, min(1, x)) * 255) for x in (r, g, b))
    return hx, alpha


def color_of(book, fill_el):
    """fill_el: an a:solidFill / gradFill / pattFill element (or its parent)."""
    if fill_el is None:
        return None
    tag = etree.QName(fill_el).localname
    if tag == 'gradFill':
        gs = fill_el.find('.//a:gs', NS)
        return color_of(book, gs) if gs is not None else None
    if tag == 'pattFill':
        fg = fill_el.find('a:fgClr', NS)
        return color_of(book, fg)
    for c in fill_el:
        ct = etree.QName(c).localname
        if ct == 'srgbClr':
            hx, al = _apply_mods(c.get('val'), c)
        elif ct == 'schemeClr':
            base = book.theme.get(c.get('val'), '000000')
            hx, al = _apply_mods(base, c)
        elif ct == 'sysClr':
            hx, al = _apply_mods(c.get('lastClr') or '000000', c)
        elif ct == 'prstClr':
            hx, al = ({'black': '#000000', 'white': '#FFFFFF'}.get(c.get('val'), '#000000'), 1)
        else:
            continue
        return {'c': hx, 'a': round(al, 3)} if al < 1 else {'c': hx}
    return None


def shape_props(book, sppr):
    """Return fill + line info from a c:spPr element."""
    out = {}
    if sppr is None:
        return out
    for ch in sppr:
        t = etree.QName(ch).localname
        if t in ('solidFill', 'gradFill', 'pattFill'):
            out['fill'] = color_of(book, ch)
        elif t == 'noFill':
            out['fill'] = None
            out['noFill'] = True
        elif t == 'ln':
            ln = {}
            if ch.get('w'):
                ln['w'] = round(int(ch.get('w')) / 12700, 2)
            if ch.get('cmpd') and ch.get('cmpd') != 'sng':
                ln['cmpd'] = ch.get('cmpd')
            for lc in ch:
                lt = etree.QName(lc).localname
                if lt in ('solidFill', 'gradFill', 'pattFill'):
                    ln['color'] = color_of(book, lc)
                elif lt == 'noFill':
                    ln['none'] = True
                elif lt == 'prstDash':
                    ln['dash'] = lc.get('val')
            out['line'] = ln
    return out


def text_style(el):
    """Font size (pt) / bold / color from a txPr or rich text body."""
    if el is None:
        return {}
    d = el.find('.//a:defRPr', NS)
    if d is None:
        d = el.find('.//a:rPr', NS)
    out = {}
    if d is not None:
        if d.get('sz'):
            out['sz'] = int(d.get('sz')) / 100
        if d.get('b') is not None:
            out['b'] = d.get('b') == '1'
    bp = el.find('.//a:bodyPr', NS)
    if bp is not None and bp.get('rot') and bp.get('rot') not in ('-60000000', '0'):
        out['rot'] = int(bp.get('rot')) / 60000
    return out


# ---------------------------------------------------------------- data
def read_cache(el):
    """Return (values list, formatCode, kind) from a cat/val/xVal/yVal/tx element."""
    if el is None:
        return None, None, None
    for kind, path in (('num', './/c:numCache'), ('str', './/c:strCache'), ('lit', './/c:numLit'), ('strlit', './/c:strLit')):
        cache = el.find(path, NS)
        if cache is not None:
            n = int(cache.find('c:ptCount', NS).get('val')) if cache.find('c:ptCount', NS) is not None else 0
            vals = [None] * n
            for pt in cache.findall('c:pt', NS):
                i = int(pt.get('idx'))
                v = pt.find('c:v', NS).text
                if kind in ('num', 'lit'):
                    try:
                        v = float(v)
                    except (TypeError, ValueError):
                        v = None
                if i >= len(vals):
                    vals.extend([None] * (i + 1 - len(vals)))
                vals[i] = v
            fc = cache.find('c:formatCode', NS)
            return vals, (fc.text if fc is not None else None), ('num' if kind in ('num', 'lit') else 'str')
    ml = el.find('.//c:multiLvlStrCache', NS)
    if ml is not None:
        n = int(ml.find('c:ptCount', NS).get('val'))
        levels = []
        for lvl in ml.findall('c:lvl', NS):
            vals = [None] * n
            for pt in lvl.findall('c:pt', NS):
                vals[int(pt.get('idx'))] = pt.find('c:v', NS).text
            levels.append(vals)
        # level 0 is the innermost label; keep it, note outer levels
        return levels[0], None, 'multi'
    return None, None, None


def rich_text(el):
    if el is None:
        return None
    paras = []
    for p in el.findall('.//a:p', NS):
        paras.append(''.join(t.text or '' for t in p.iter(A + 't')))
    txt = '\n'.join(x for x in paras if x is not None).strip()
    return txt or None


# ---------------------------------------------------------------- series
def parse_marker(book, m):
    if m is None:
        return None
    sym = m.find('c:symbol', NS)
    out = {'symbol': sym.get('val') if sym is not None else 'auto'}
    sz = m.find('c:size', NS)
    if sz is not None:
        out['size'] = int(sz.get('val'))
    sp = shape_props(book, m.find('c:spPr', NS))
    if 'fill' in sp:
        out['fill'] = sp['fill']
    if sp.get('noFill'):
        out['noFill'] = True
    if 'line' in sp:
        out['line'] = sp['line']
    return out


def parse_dlbls(book, d):
    if d is None:
        return None
    out = {}
    for k in ('showVal', 'showSerName', 'showCatName', 'showPercent'):
        e = d.find('c:' + k, NS)
        if e is not None and e.get('val') == '1':
            out[k] = True
    if d.find('c:delete', NS) is not None and d.find('c:delete', NS).get('val') == '1':
        out['delete'] = True
    nf = d.find('c:numFmt', NS)
    if nf is not None:
        out['fmt'] = nf.get('formatCode')
    pos = d.find('c:dLblPos', NS)
    if pos is not None:
        out['pos'] = pos.get('val')
    ts = text_style(d.find('c:txPr', NS))
    if ts:
        out['font'] = ts
    sp = shape_props(book, d.find('c:txPr', NS))
    # label text color
    tp = d.find('c:txPr', NS)
    if tp is not None:
        dr = tp.find('.//a:defRPr', NS)
        if dr is not None:
            f = dr.find('a:solidFill', NS)
            if f is not None:
                out['color'] = color_of(book, f)
    items = []
    for dl in d.findall('c:dLbl', NS):
        it = {'idx': int(dl.find('c:idx', NS).get('val'))}
        if dl.find('c:delete', NS) is not None and dl.find('c:delete', NS).get('val') == '1':
            it['delete'] = True
        tx = dl.find('c:tx', NS)
        if tx is not None:
            it['text'] = rich_text(tx)
        for k in ('showVal', 'showSerName', 'showCatName'):
            e = dl.find('c:' + k, NS)
            if e is not None:
                it[k] = e.get('val') == '1'
        pos = dl.find('c:dLblPos', NS)
        if pos is not None:
            it['pos'] = pos.get('val')
        lay = parse_layout(dl.find('c:layout', NS))
        if lay:
            it['dx'] = lay.get('x', 0); it['dy'] = lay.get('y', 0)
        if dl.find('.//a:fld[@type="CELLRANGE"]', NS) is not None:
            it['cellrange'] = True
        # custom label text via field (c15 ext / rich with fld)
        if tx is None:
            rt = dl.find('.//c:rich', NS)
            if rt is not None:
                it['text'] = rich_text(rt)
        items.append(it)
    if items:
        out['items'] = items
    # Excel 2013+ "value from cells" labels
    rng = d.find('.//{http://schemas.microsoft.com/office/drawing/2012/chart}datalabelsRange', NS)
    if rng is not None:
        cache = rng.find('{http://schemas.microsoft.com/office/drawing/2012/chart}dlblRangeCache')
        if cache is not None:
            vals = {}
            for pt in cache.findall('c:pt', NS):
                vals[int(pt.get('idx'))] = pt.find('c:v', NS).text
            out['range'] = vals
    return out or None


def parse_errbars(book, e):
    if e is None:
        return None
    out = {}
    for k in ('errDir', 'errBarType', 'errValType'):
        x = e.find('c:' + k, NS)
        if x is not None:
            out[k] = x.get('val')
    v = e.find('c:val', NS)
    if v is not None:
        out['val'] = float(v.get('val'))
    for k in ('plus', 'minus'):
        x = e.find('c:' + k, NS)
        if x is not None:
            out[k] = read_cache(x)[0]
    sp = shape_props(book, e.find('c:spPr', NS))
    if 'line' in sp:
        out['line'] = sp['line']
    nec = e.find('c:noEndCap', NS)
    out['noEndCap'] = nec is not None and nec.get('val') == '1'
    return out


def parse_series(book, s, group_type):
    out = {}
    out['idx'] = int(s.find('c:idx', NS).get('val'))
    out['order'] = int(s.find('c:order', NS).get('val'))
    tx = s.find('c:tx', NS)
    if tx is not None:
        v, _, _ = read_cache(tx)
        if v:
            out['name'] = v[0]
        else:
            out['name'] = rich_text(tx) or (tx.find('c:v', NS).text if tx.find('c:v', NS) is not None else None)
    sp = shape_props(book, s.find('c:spPr', NS))
    out.update({k: v for k, v in sp.items()})
    mk = parse_marker(book, s.find('c:marker', NS))
    if mk:
        out['marker'] = mk
    dpts = []
    for dp in s.findall('c:dPt', NS):
        d = {'idx': int(dp.find('c:idx', NS).get('val'))}
        d.update(shape_props(book, dp.find('c:spPr', NS)))
        m = parse_marker(book, dp.find('c:marker', NS))
        if m:
            d['marker'] = m
        dpts.append(d)
    if dpts:
        out['dPt'] = dpts
    dl = parse_dlbls(book, s.find('c:dLbls', NS))
    if dl:
        out['dLbls'] = dl
    eb = s.findall('c:errBars', NS)
    if eb:
        out['errBars'] = [parse_errbars(book, e) for e in eb]
    tl = s.find('c:trendline', NS)
    if tl is not None:
        out['trendline'] = {
            'type': tl.find('c:trendlineType', NS).get('val'),
            **shape_props(book, tl.find('c:spPr', NS)),
        }
        nm = tl.find('c:name', NS)
        if nm is not None:
            out['trendline']['name'] = nm.text
    ref = lambda p: (s.find(p, NS).text if s.find(p, NS) is not None else None)
    if group_type in ('scatter', 'bubble'):
        xv, xf, xk = read_cache(s.find('c:xVal', NS))
        yv, yf, _ = read_cache(s.find('c:yVal', NS))
        out['x'] = xv; out['xFmt'] = xf; out['xKind'] = xk
        out['y'] = yv; out['yFmt'] = yf
        out['xRef'] = ref('c:xVal//c:f')
    else:
        cv, cf, ck = read_cache(s.find('c:cat', NS))
        vv, vf, _ = read_cache(s.find('c:val', NS))
        out['cat'] = cv; out['catFmt'] = cf; out['catKind'] = ck
        out['val'] = vv; out['valFmt'] = vf
        cat_el = s.find('c:cat', NS)
        ml = cat_el.find('.//c:multiLvlStrCache', NS) if cat_el is not None else None
        if ml is not None:
            lv = ml.findall('c:lvl', NS)
            if len(lv) > 1:
                outer = {}
                for pt in lv[1].findall('c:pt', NS):
                    outer[int(pt.get('idx'))] = pt.find('c:v', NS).text
                out['catOuter'] = outer
    # "value from cells" data labels (Excel 2013+), stored in the series extLst
    rng = s.find('.//{http://schemas.microsoft.com/office/drawing/2012/chart}datalabelsRange')
    if rng is not None:
        cache = rng.find('{http://schemas.microsoft.com/office/drawing/2012/chart}dlblRangeCache')
        if cache is not None:
            vals = {}
            for pt in cache.findall('c:pt', NS):
                vals[int(pt.get('idx'))] = (pt.find('c:v', NS).text or '').strip()
            out.setdefault('dLbls', {})['range'] = vals
    sm = s.find('c:smooth', NS)
    if sm is not None and sm.get('val') == '1':
        out['smooth'] = True
    inv = s.find('c:invertIfNegative', NS)
    if inv is not None and inv.get('val') == '1':
        out['invertIfNegative'] = True
    return out


# ---------------------------------------------------------------- axes
def parse_axis(book, ax):
    out = {'kind': etree.QName(ax).localname, 'id': ax.find('c:axId', NS).get('val')}
    g = lambda p: ax.find(p, NS)
    if g('c:delete') is not None:
        out['delete'] = g('c:delete').get('val') == '1'
    if g('c:axPos') is not None:
        out['pos'] = g('c:axPos').get('val')
    sc = g('c:scaling')
    if sc is not None:
        for k in ('min', 'max', 'logBase'):
            e = sc.find('c:' + k, NS)
            if e is not None:
                out[k] = float(e.get('val'))
        o = sc.find('c:orientation', NS)
        if o is not None and o.get('val') == 'maxMin':
            out['reverse'] = True
    nf = g('c:numFmt')
    if nf is not None:
        out['fmt'] = nf.get('formatCode')
        out['fmtLinked'] = nf.get('sourceLinked') == '1'
    for k in ('majorUnit', 'minorUnit', 'tickLblSkip', 'tickMarkSkip', 'lblOffset'):
        e = g('c:' + k)
        if e is not None:
            out[k] = float(e.get('val'))
    for k in ('tickLblPos', 'crosses', 'crossBetween', 'majorTickMark', 'baseTimeUnit', 'majorTimeUnit'):
        e = g('c:' + k)
        if e is not None:
            out[k] = e.get('val')
    e = g('c:crossesAt')
    if e is not None:
        out['crossesAt'] = float(e.get('val'))
    e = g('c:crossAx')
    if e is not None:
        out['crossAx'] = e.get('val')
    mg = g('c:majorGridlines')
    if mg is not None:
        out['grid'] = shape_props(book, mg.find('c:spPr', NS)).get('line', {}) or {'on': True}
        out['grid']['on'] = True
    t = g('c:title')
    if t is not None:
        out['title'] = rich_text(t.find('c:tx', NS)) or rich_text(t)
        ts = text_style(t.find('c:tx', NS)) or text_style(t.find('c:txPr', NS))
        if ts:
            out['titleFont'] = ts
    out['font'] = text_style(g('c:txPr'))
    sp = shape_props(book, g('c:spPr'))
    if 'line' in sp:
        out['line'] = sp['line']
    return out


def parse_layout(el):
    if el is None:
        return None
    ml = el.find('.//c:manualLayout', NS)
    if ml is None:
        return None
    out = {}
    for k in ('layoutTarget', 'xMode', 'yMode'):
        e = ml.find('c:' + k, NS)
        if e is not None:
            out[k] = e.get('val')
    for k in ('x', 'y', 'w', 'h'):
        e = ml.find('c:' + k, NS)
        if e is not None:
            out[k] = float(e.get('val'))
    return out


# ---------------------------------------------------------------- chart
GROUP_TAGS = {
    'lineChart': 'line', 'line3DChart': 'line', 'barChart': 'bar', 'bar3DChart': 'bar',
    'areaChart': 'area', 'area3DChart': 'area', 'scatterChart': 'scatter', 'pieChart': 'pie',
    'pie3DChart': 'pie', 'doughnutChart': 'doughnut', 'bubbleChart': 'bubble', 'radarChart': 'radar',
}


def parse_chart(book, path):
    root = book.xml(path)
    ch = root.find('c:chart', NS)
    pa = ch.find('c:plotArea', NS)
    out = {'file': os.path.basename(path), 'groups': [], 'axes': []}
    t = ch.find('c:title', NS)
    atd = ch.find('c:autoTitleDeleted', NS)
    if t is not None:
        out['chartTitle'] = rich_text(t.find('c:tx', NS))
        out['chartTitleFont'] = text_style(t.find('c:tx', NS))
        out['chartTitleLayout'] = parse_layout(t.find('c:layout', NS))
    out['plotLayout'] = parse_layout(pa.find('c:layout', NS))
    db = ch.find('c:dispBlanksAs', NS)
    if db is not None:
        out['blanks'] = db.get('val')
    for el in pa:
        tag = etree.QName(el).localname
        if tag in GROUP_TAGS:
            gt = GROUP_TAGS[tag]
            grp = {'type': gt, 'series': []}
            for k in ('grouping', 'barDir', 'scatterStyle', 'varyColors'):
                e = el.find('c:' + k, NS)
                if e is not None:
                    grp[k] = e.get('val')
            for k in ('gapWidth', 'overlap', 'holeSize', 'firstSliceAng'):
                e = el.find('c:' + k, NS)
                if e is not None:
                    grp[k] = int(e.get('val'))
            grp['axIds'] = [a.get('val') for a in el.findall('c:axId', NS)]
            dl = parse_dlbls(book, el.find('c:dLbls', NS))
            if dl:
                grp['dLbls'] = dl
            for s in el.findall('c:ser', NS):
                grp['series'].append(parse_series(book, s, gt))
            for k in ('hiLowLines', 'upDownBars', 'dropLines'):
                e = el.find('c:' + k, NS)
                if e is not None:
                    grp[k] = shape_props(book, e.find('c:spPr', NS)) or True
            out['groups'].append(grp)
        elif tag in ('catAx', 'valAx', 'dateAx', 'serAx'):
            out['axes'].append(parse_axis(book, el))
    sp = shape_props(book, pa.find('c:spPr', NS))
    if sp.get('fill'):
        out['plotFill'] = sp['fill']
    lg = ch.find('c:legend', NS)
    if lg is not None:
        leg = {'pos': lg.find('c:legendPos', NS).get('val') if lg.find('c:legendPos', NS) is not None else 'r'}
        leg['layout'] = parse_layout(lg.find('c:layout', NS))
        dels = []
        for le in lg.findall('c:legendEntry', NS):
            d = le.find('c:delete', NS)
            if d is not None and d.get('val') == '1':
                dels.append(int(le.find('c:idx', NS).get('val')))
        leg['deleted'] = dels
        leg['font'] = text_style(lg.find('c:txPr', NS))
        out['legend'] = leg
    # chart-space user shapes (text boxes)
    out['shapes'] = []
    for typ, tgt in book.rels(path).values():
        if typ == 'chartUserShapes':
            out['shapes'] = parse_user_shapes(book, tgt)
    return out


def parse_user_shapes(book, path):
    root = book.xml(path)
    shapes = []
    for anc in root:
        loc = etree.QName(anc).localname
        fr = anc.find('cdr:from', NS); to = anc.find('cdr:to', NS)
        box = None
        if fr is not None:
            box = {'x': float(fr.find('cdr:x', NS).text), 'y': float(fr.find('cdr:y', NS).text)}
            if to is not None:
                box['x2'] = float(to.find('cdr:x', NS).text); box['y2'] = float(to.find('cdr:y', NS).text)
        if anc.find('.//a:blip', NS) is not None:
            shapes.append({'kind': 'pic', 'box': box})
            continue
        # lines / connectors / arrows
        cx = anc.find('.//cdr:cxnSp', NS)
        if cx is not None:
            sp = shape_props(book, cx.find('cdr:spPr', NS))
            shapes.append({'kind': 'line', 'box': box, **sp,
                           'flipH': cx.find('.//a:xfrm', NS) is not None and cx.find('.//a:xfrm', NS).get('flipH') == '1',
                           'flipV': cx.find('.//a:xfrm', NS) is not None and cx.find('.//a:xfrm', NS).get('flipV') == '1'})
            continue
        for sp_el in anc.iter('{%s}sp' % NS['cdr']):
            tb = sp_el.find('cdr:txBody', NS)
            geom = sp_el.find('.//a:prstGeom', NS)
            spp = shape_props(book, sp_el.find('cdr:spPr', NS))
            paras = []
            if tb is not None:
                bp = tb.find('a:bodyPr', NS)
                for p in tb.findall('a:p', NS):
                    runs = []
                    algn = p.find('a:pPr', NS).get('algn') if p.find('a:pPr', NS) is not None else None
                    for r in p:
                        rt = etree.QName(r).localname
                        if rt in ('r', 'fld'):
                            rp = r.find('a:rPr', NS)
                            t = r.find('a:t', NS)
                            run = {'t': t.text if t is not None and t.text else ''}
                            if rp is not None:
                                if rp.get('sz'):
                                    run['sz'] = int(rp.get('sz')) / 100
                                if rp.get('b') == '1':
                                    run['b'] = True
                                if rp.get('i') == '1':
                                    run['i'] = True
                                if rp.get('baseline') and rp.get('baseline') != '0':
                                    run['baseline'] = int(rp.get('baseline'))
                                f = rp.find('a:solidFill', NS)
                                if f is not None:
                                    run['color'] = color_of(book, f)
                            runs.append(run)
                        elif rt == 'br':
                            runs.append({'t': '\n'})
                    paras.append({'runs': runs, 'algn': algn})
                    # paragraph default size
                    ep = p.find('a:endParaRPr', NS)
                    if ep is not None and ep.get('sz'):
                        paras[-1]['sz'] = int(ep.get('sz')) / 100
                rot = None
                if bp is not None and bp.get('vert') in ('vert270', 'vert'):
                    rot = bp.get('vert')
            text = '\n'.join(''.join(r['t'] for r in p['runs']) for p in paras).strip()
            xf = sp_el.find('.//a:xfrm', NS)
            item = {'kind': 'text' if text else 'shape', 'box': box, 'text': text, 'paras': paras,
                    'geom': geom.get('prst') if geom is not None else None}
            if xf is not None and xf.get('rot'):
                item['rot'] = int(xf.get('rot')) / 60000
            if tb is not None and tb.find('a:bodyPr', NS) is not None and tb.find('a:bodyPr', NS).get('vert'):
                item['vert'] = tb.find('a:bodyPr', NS).get('vert')
            if 'fill' in spp:
                item['fill'] = spp['fill']
            if 'line' in spp:
                item['line'] = spp['line']
            shapes.append(item)
    return shapes


def classify_shapes(shapes):
    """Split chart text boxes into title / subtitle / source / annotations."""
    texts = [s for s in shapes if s['kind'] == 'text']

    def size(s):
        szs = [r.get('sz') for p in s['paras'] for r in p['runs'] if r.get('sz')]
        szs += [p.get('sz') for p in s['paras'] if p.get('sz')]
        return max(szs) if szs else 10

    def bold(s):
        rs = [r for p in s['paras'] for r in p['runs'] if r['t'].strip()]
        return bool(rs) and all(r.get('b') for r in rs)

    out = {'title': None, 'heading': None, 'subtitle': [], 'source': None, 'annotations': []}
    for s in texts:
        sz = size(s)
        t = s['text']
        y = s['box']['y'] if s.get('box') else 0
        if sz >= 13 and bold(s) and y < 0.2 and out['title'] is None:
            out['title'] = s
        elif bold(s) and y < 0.2 and out['heading'] is None and re.match(r'^[A-Z]\.\s', t.strip()):
            out['heading'] = s          # panel label such as "A. ..." under the figure title
        elif re.match(r'^(Source|Sources|Note|Notes|Shaded)\b', t) and y > 0.6:
            out['source'] = s if out['source'] is None else out['source']
            if out['source'] is not s:
                out['annotations'].append(s)
        elif y < 0.2 and sz <= 11 and not bold(s):
            out['subtitle'].append(s)
        else:
            out['annotations'].append(s)
    return out


def theme_accents(xlsx_path):
    th = Book(xlsx_path).theme
    return ['#' + th['accent%d' % i].upper() for i in range(1, 7)]


def extract(xlsx_path):
    book = Book(xlsx_path)
    wb = book.xml('xl/workbook.xml')
    wbr = book.rels('xl/workbook.xml')
    figs = []
    for sh in wb.iter('{%s}sheet' % NS['s']):
        name = sh.get('name')
        m = re.match(r'Fig (\d+)([a-z]?)- (.*)', name)   # "Fig 47b- ..." splits a figure in two
        if not m:
            continue
        num = (int(m.group(1)), m.group(2))
        sp = wbr[sh.get('{%s}id' % NS['r'])][1]
        charts = []
        anchors = []
        for typ, tgt in book.rels(sp).values():
            if typ != 'drawing':
                continue
            dr = book.rels(tgt)
            droot = book.xml(tgt)
            for anc in droot:
                gf = anc.find('.//xdr:graphicFrame', NS)
                if gf is None:
                    continue
                cref = gf.find('.//c:chart', NS)
                rid = cref.get('{%s}id' % NS['r'])
                fr = anc.find('xdr:from', NS)
                pos = (int(fr.find('xdr:row', NS).text), int(fr.find('xdr:col', NS).text))
                to = anc.find('xdr:to', NS)
                pos2 = (int(to.find('xdr:row', NS).text), int(to.find('xdr:col', NS).text)) if to is not None else None
                ext = anc.find('xdr:ext', NS)
                size = (int(ext.get('cx')), int(ext.get('cy'))) if ext is not None else None
                charts.append((pos, pos2, dr[rid][1], size))
        charts.sort(key=lambda x: (x[0][1], x[0][0]))
        if not charts:
            continue
        panels = []
        for pos, pos2, cp, size in charts:
            ch = parse_chart(book, cp)
            ch['anchor'] = {'from': pos, 'to': pos2, 'size': size}
            ch['text'] = classify_shapes(ch['shapes'])
            panels.append(ch)
        figs.append({'num': num, 'sheet': name, 'panels': panels})
    # tabs in workbook order (47, 47b, 47c, 48 ...) map one-to-one onto the report's figures in order
    figs.sort(key=lambda f: f['num'])
    for k, f in enumerate(figs, 1):
        f['num'] = k
    return figs


if __name__ == '__main__':
    import json, sys
    figs = extract(sys.argv[1])
    for f in figs:
        print('Fig', f['num'], f['sheet'])
        for p in f['panels']:
            tt = p['text']
            print('   ', p['file'], 'title=', (tt['title'] or {}).get('text') if tt['title'] else p.get('chartTitle'))
            print('      subtitle=', [s['text'] for s in tt['subtitle']], '| source=', (tt['source'] or {}).get('text', '')[:60])
            if tt['annotations']:
                print('      annotations=', [(a['text'][:50], round(a['box']['x'], 2), round(a['box']['y'], 2)) for a in tt['annotations']])
            for g in p['groups']:
                print('      group', g['type'], g.get('grouping'), g.get('barDir'), 'axes', g['axIds'], 'n_series', len(g['series']),
                      [(s.get('name'), len(s.get('val') or s.get('y') or [])) for s in g['series']][:8])
            print('      axes', [(a['kind'], a.get('pos'), 'del' if a.get('delete') else '', a.get('min'), a.get('max'), a.get('fmt')) for a in p['axes']])
            if p.get('legend'):
                print('      legend', p['legend']['pos'], 'deleted', p['legend']['deleted'], 'layout' if p['legend']['layout'] else '')
            other = [s['kind'] for s in p['shapes'] if s['kind'] not in ('text', 'pic')]
            if other:
                print('      other shapes', other)
