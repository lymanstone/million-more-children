"""Build the "A Million More Children" web page from the report and its figure workbook.

    python web/_build/build.py

Reads  ../A_Million_More_Babies_Final_reviewed.docx   (text, tables, endnotes, figure order)
       ../Pronatal Policy Rep Figures v1.xlsx         (chart data for the interactive figures)
Writes web/index.html, web/assets/js/figures-data.js, web/assets/img/*

Tracked changes in the report are read as if accepted (insertions kept, deletions dropped).
"""
import html
import io
import json
import os
import re
import sys
import zipfile

from lxml import etree
from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
WEB = os.path.dirname(HERE)
ROOT = os.path.dirname(WEB)
DOCX = os.path.join(ROOT, 'A_Million_More_Babies_Final_reviewed.docx')
XLSX = os.path.join(ROOT, 'Pronatal Policy Rep Figures v1.xlsx')
sys.path.insert(0, HERE)
import charts  # noqa: E402
import figspec  # noqa: E402

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS = {'w': W, 'r': R, 'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'}


def q(t):
    return '{%s}%s' % (W, t)


esc = lambda s: html.escape(s, quote=False)


# =============================================================== docx reading
class Doc:
    def __init__(self, path):
        self.z = zipfile.ZipFile(path)
        self.doc = etree.fromstring(self.z.read('word/document.xml'))
        self.rels = self._rels('word/_rels/document.xml.rels')
        self.nrels = self._rels('word/_rels/endnotes.xml.rels')
        st = etree.fromstring(self.z.read('word/styles.xml'))
        self.styles = {s.get(q('styleId')): s.find('w:name', NS).get(q('val')) for s in st.findall('w:style', NS)}
        self.note_order = []

    def _rels(self, name):
        try:
            r = etree.fromstring(self.z.read(name))
        except KeyError:
            return {}
        return {e.get('Id'): e.get('Target') for e in r}


def deleted(el, stop):
    p = el.getparent()
    while p is not None and p is not stop:
        if p.tag in (q('del'), q('moveFrom')):
            return True
        p = p.getparent()
    return False


def run_props(r):
    rp = r.find('w:rPr', NS)

    def on(tag):
        if rp is None:
            return False
        e = rp.find('w:' + tag, NS)
        return e is not None and e.get(q('val')) not in ('0', 'false')
    return on('b'), on('i'), (rp is not None and rp.find('w:vertAlign', NS) is not None and
                              rp.find('w:vertAlign', NS).get(q('val')) == 'superscript')


def para_runs(p, doc, rels=None, notes=True):
    """Return list of segments: dict(t=text, b, i, href) or dict(note=n) or dict(img=target)."""
    rels = rels if rels is not None else doc.rels
    segs = []
    for el in p.iter():
        if el.tag == q('r'):
            if deleted(el, p):
                continue
            b, i, sup = run_props(el)
            href = None
            anc = el.getparent()
            while anc is not None and anc is not p:
                if anc.tag == q('hyperlink'):
                    rid = anc.get('{%s}id' % R)
                    href = rels.get(rid) if rid else None
                    if href is None and anc.get(q('anchor')):
                        href = None
                    break
                anc = anc.getparent()
            for c in el:
                if c.tag == q('t'):
                    segs.append({'t': c.text or '', 'b': b, 'i': i, 'href': href})
                elif c.tag == q('tab'):
                    segs.append({'t': '\t', 'b': b, 'i': i, 'href': href})
                elif c.tag in (q('br'), q('cr')):
                    segs.append({'t': '\n', 'b': b, 'i': i, 'href': href})
                elif c.tag == q('noBreakHyphen'):
                    segs.append({'t': '‑', 'b': b, 'i': i, 'href': href})
                elif c.tag == q('endnoteReference') and notes:
                    segs.append({'note': c.get(q('id'))})
                elif c.tag == q('drawing'):
                    bl = c.find('.//a:blip', NS)
                    if bl is not None:
                        segs.append({'img': doc.rels.get(bl.get('{%s}embed' % R))})
    return segs


def segs_text(segs):
    return ''.join(s.get('t', '') for s in segs)


def segs_html(segs, note_num=None, strip_lead_tab=False):
    """Merge segments into HTML with <strong>/<em>/<a>/<sup> notes."""
    out = []
    cur = None
    buf = ''

    def flush():
        nonlocal buf, cur
        if buf:
            h = esc(buf)
            b, i, href = cur
            # keep surrounding whitespace outside of tags
            lead = re.match(r'^\s*', h).group(0); trail = re.search(r'\s*$', h).group(0)
            core = h[len(lead):len(h) - len(trail)] if trail else h[len(lead):]
            if core:
                if i:
                    core = '<em>%s</em>' % core
                if b:
                    core = '<strong>%s</strong>' % core
                if href:
                    core = '<a href="%s" target="_blank" rel="noopener">%s</a>' % (html.escape(href), core)
            out.append(lead + core + trail)
        buf = ''

    for s in segs:
        if 'note' in s:
            flush(); cur = None
            n = note_num(s['note']) if note_num else s['note']
            out.append('<sup class="fn"><a href="#note-%s" data-note="%s" aria-label="Note %s">%s</a></sup>' % (n, n, n, n))
            continue
        if 'img' in s:
            continue
        key = (s['b'], s['i'], s['href'])
        if key != cur:
            flush(); cur = key
        buf += s['t']
    flush()
    h = ''.join(out)
    h = h.replace('\t', ' ').replace('\n', '<br>')
    h = re.sub(r'</strong>(\s*)<strong>', r'\1', h)
    h = re.sub(r'</em>(\s*)<em>', r'\1', h)
    return h.strip()


def read_blocks(doc):
    body = doc.doc.find('w:body', NS)
    blocks = []
    for el in body:
        if el.tag == q('p'):
            ppr = el.find('w:pPr', NS)
            style = ''
            is_list = False
            if ppr is not None:
                s = ppr.find('w:pStyle', NS)
                if s is not None:
                    style = doc.styles.get(s.get(q('val')), s.get(q('val')))
                is_list = ppr.find('w:numPr', NS) is not None
            segs = para_runs(el, doc)
            imgs = [s['img'] for s in segs if 'img' in s]
            text = segs_text(segs).strip()
            if text or (is_list and not imgs):
                blocks.append({'type': 'p', 'style': style, 'list': is_list, 'segs': segs, 'text': text})
            for im in imgs:
                blocks.append({'type': 'img', 'target': im})
        elif el.tag == q('tbl'):
            rows = []
            for tr in el.findall('w:tr', NS):
                cells = []
                for tc in tr.findall('w:tc', NS):
                    paras = []
                    for p in tc.findall('.//w:p', NS):
                        segs = para_runs(p, doc)
                        if segs_text(segs).strip() or any('img' in s for s in segs):
                            paras.append(segs)
                    cells.append(paras)
                rows.append(cells)
            blocks.append({'type': 'table', 'rows': rows})
    return blocks


def read_endnotes(doc):
    root = etree.fromstring(doc.z.read('word/endnotes.xml'))
    notes = {}
    for en in root.findall('w:endnote', NS):
        nid = en.get(q('id'))
        if int(nid) <= 0:
            continue
        parts = []
        for p in en.findall('w:p', NS):
            segs = [s for s in para_runs(p, doc, rels=doc.nrels, notes=False)]
            parts.append(segs_html(segs))
        h = ' '.join(x for x in parts if x).strip()
        # bare URLs that are not already links
        notes[nid] = h
    return notes


# =============================================================== structure
def is_h1(b):
    return b['type'] == 'p' and b['style'].lower() == 'heading 1'


def is_h2(b):
    return b['type'] == 'p' and b['style'].lower() == 'heading 2'


def segment(blocks):
    idx = {b['text']: i for i, b in enumerate(blocks) if is_h1(b)}
    h1s = [(i, b['text']) for i, b in enumerate(blocks) if is_h1(b)]

    def between(a, b):
        return blocks[a + 1:b]
    names = [t for _, t in h1s]
    pos = {t: i for i, t in h1s}
    nxt = {h1s[k][1]: (h1s[k + 1][0] if k + 1 < len(h1s) else len(blocks)) for k in range(len(h1s))}
    S = {}
    for t, i in pos.items():
        S[t] = blocks[i + 1:nxt[t]]
    return S, names


# =============================================================== html helpers
class Ctx:
    def __init__(self, doc, figs):
        self.doc = doc
        self.figs = figs  # dict n -> spec
        self.img_to_fig = {}
        self.note_map = {}
        self.used_notes = []

    def note_num(self, nid):
        if nid not in self.note_map:
            self.note_map[nid] = len(self.note_map) + 1
            self.used_notes.append(nid)
        return self.note_map[nid]

    def h(self, segs):
        return segs_html(segs, self.note_num)


def figure_html(ctx, n, reveal=True):
    f = ctx.figs[n]
    title = esc(f['title'] or '')
    parts = ['<figure class="fig%s" id="figure-%d" data-fig="%d">' % (' reveal' if reveal else '', n, n)]
    parts.append('<div class="fig-card">')
    parts.append('<div class="fig-head"><p class="fig-title">%s</p>' % title)
    if f.get('subtitle'):
        parts.append('<p class="fig-sub">%s</p>' % esc(f['subtitle']).replace('\n', '<br>'))
    parts.append('</div>')
    for k, p in enumerate(f['panels']):
        parts.append('<div class="fig-panel" data-panel="%d">' % k)
        if p.get('heading'):
            parts.append('<p class="panel-head">%s</p>' % esc(p['heading']))
        if p.get('sub'):
            parts.append('<p class="panel-sub">%s</p>' % esc(p['sub']).replace('\n', '<br>'))
        parts.append('<div class="fig-legend" hidden></div>')
        parts.append('<div class="fig-plot" style="--ratio:%s"></div>' % p['ratio'])
        parts.append('</div>')
    parts.append('<img class="fig-fallback" src="assets/img/fig-%02d.png" alt="%s" loading="lazy" decoding="async">' % (n, html.escape(f['title'] or 'Figure', quote=True)))
    foot = []
    for nt in f.get('notes') or []:
        foot.append('<p class="fig-note">%s</p>' % esc(nt).replace('\n', '<br>'))
    if f.get('source'):
        foot.append('<p class="fig-source">%s</p>' % esc(f['source']).replace('\n', '<br>'))
    parts.append('<div class="fig-foot"><div class="fig-foot-text">%s</div><img class="fig-logo" src="assets/img/family-studies-logo.png" alt="Institute for Family Studies" width="74" height="34"></div>' % ''.join(foot))
    parts.append('</div></figure>')
    return ''.join(parts)


def table_html(ctx, rows, caption=None, note=None, cls='data-table'):
    out = ['<div class="table-wrap reveal"><table class="%s">' % cls]
    if caption:
        out.append('<caption>%s</caption>' % caption)
    head = rows[0]
    out.append('<thead><tr>%s</tr></thead><tbody>' % ''.join(
        '<th scope="col">%s</th>' % '<br>'.join(ctx.h(p) for p in c) for c in head))
    labels = [re.sub('<[^>]+>', '', '<br>'.join(ctx.h(p) for p in c)) for c in head]
    for r in rows[1:]:
        cells = []
        for j, c in enumerate(r):
            content = '<br>'.join(ctx.h(p) for p in c)
            tag = 'th scope="row"' if j == 0 else 'td'
            cells.append('<%s data-label="%s">%s</%s>' % (tag, html.escape(labels[j] if j < len(labels) else '', quote=True), content, tag.split()[0]))
        out.append('<tr>%s</tr>' % ''.join(cells))
    out.append('</tbody></table>')
    if note:
        out.append('<p class="table-note">%s</p>' % note)
    out.append('</div>')
    return ''.join(out)


def render_blocks(ctx, blocks, reveal=True, facts=False):
    """Render a run of body blocks (paragraphs, lists, figures, tables)."""
    out = []
    i = 0
    rv = ' reveal' if reveal else ''
    while i < len(blocks):
        b = blocks[i]
        if b['type'] == 'img':
            n = ctx.img_to_fig.get(b['target'])
            if n:
                out.append(figure_html(ctx, n, reveal))
            i += 1
            continue
        if b['type'] == 'table':
            out.append(table_html(ctx, b['rows']))
            i += 1
            continue
        if is_h2(b):
            out.append('<h3 class="sub-head%s">%s</h3>' % (rv, esc(b['text'])))
            i += 1
            continue
        if b['list']:
            items = []
            while i < len(blocks) and blocks[i]['type'] == 'p' and blocks[i]['list']:
                if blocks[i]['text']:
                    items.append('<li>%s</li>' % ctx.h(blocks[i]['segs']))
                # an image anchored in a list paragraph
                i += 1
                while i < len(blocks) and blocks[i]['type'] == 'img':
                    n = ctx.img_to_fig.get(blocks[i]['target'])
                    if n:
                        items.append('<li class="li-fig">%s</li>' % figure_html(ctx, n, False))
                    i += 1
            out.append('<ul class="body-list%s">%s</ul>' % (rv, ''.join(items)))
            continue
        text = b['text']
        # table caption + table + note
        m = re.match(r'^Table \d+\.', text)
        if m and i + 1 < len(blocks) and blocks[i + 1]['type'] == 'table':
            cap = ctx.h(b['segs'])
            note = None
            j = i + 2
            if j < len(blocks) and blocks[j]['type'] == 'p' and re.match(r'^(Source|Sources)', blocks[j]['text']):
                note = ctx.h(blocks[j]['segs'])
                j += 1
            out.append(table_html(ctx, blocks[i + 1]['rows'], cap, note))
            i = j
            continue
        if facts and re.match(r'^(Cost|Fertility effect)\s*:', text):
            # group consecutive Cost / Fertility effect paragraphs into a fact strip
            cards = []
            while i < len(blocks) and blocks[i]['type'] == 'p' and re.match(r'^(Cost|Fertility effect)\s*:', blocks[i]['text']):
                hh = ctx.h(blocks[i]['segs'])
                mm = re.match(r'^<strong>(.*?)</strong>\s*(.*)$', hh, flags=re.S)
                if mm:
                    lab, rest = mm.group(1).strip(), mm.group(2)
                    lab_txt = lab.rstrip(':').strip()
                    if not lab.endswith(':') and rest.startswith(':'):
                        rest = rest[1:].strip()
                    cards.append('<div class="fact"><p class="fact-label">%s</p><p class="fact-body">%s</p></div>' % (lab_txt, rest))
                else:
                    cards.append('<div class="fact"><p class="fact-body">%s</p></div>' % hh)
                i += 1
            out.append('<div class="facts%s">%s</div>' % (rv, ''.join(cards)))
            continue
        cls = 'body'
        hh = ctx.h(b['segs'])
        if hh.startswith('<strong>Proposal.'):
            cls = 'body proposal'
        elif hh.startswith('<strong>Why This Will Work'):
            cls = 'body proposal why'      # same blue box as the proposals
        elif re.match(r'^<strong>[^<]{2,90}</strong>', hh) and not hh.startswith('<strong>“'):
            cls = 'body lead'
        if b['segs'] and all(s.get('i') for s in b['segs'] if s.get('t', '').strip()) and text.startswith('Source'):
            cls = 'table-note'
        out.append('<p class="%s%s">%s</p>' % (cls, rv, hh))
        i += 1
    return ''.join(out)


def group_objections(blocks):
    """Split blocks into objections (a paragraph opening with a bold quotation, plus anything that
    follows it, such as a figure) and any blocks that come before the first one."""
    objs, intro, cur = [], [], None
    for b in blocks:
        if b['type'] == 'p' and b['segs'] and b['segs'][0].get('b') and b['text'].startswith('“'):
            cur = {'p': b, 'rest': []}
            objs.append(cur)
        elif cur is not None:
            cur['rest'].append(b)
        else:
            intro.append(b)
    return objs, intro


def objection_items(ctx, objections, prefix):
    """<li> items: the bold quotation is the button; the rest of the paragraph and its figure collapse."""
    out = []
    for k, o in enumerate(objections, 1):
        lead, rest = split_lead(ctx, o['p']['segs'])
        lead_txt = re.sub(r'</?strong>', '', lead)
        oid = '%s-%d' % (prefix, k)
        out.append(
            '<li class="objection" id="%s"><button class="objection-q" aria-expanded="false" aria-controls="%s-a">'
            '<span class="q-num">%d</span><span class="q-text">%s</span>%s</button>'
            '<div class="collapse" id="%s-a"><div class="collapse-inner"><div class="objection-a">'
            '<p class="body">%s</p>%s</div></div></div></li>'
            % (oid, oid, k, lead_txt, CHEV, oid, rest, render_blocks(ctx, o['rest'], reveal=False)))
    return out


def split_lead(ctx, segs):
    """Split a paragraph into its bold lead (objection quote) and the rest."""
    lead, rest, in_lead = [], [], True
    for s in segs:
        if in_lead and ('t' in s) and (s.get('b') or not s['t'].strip()):
            lead.append(s)
        else:
            in_lead = False
            rest.append(s)
    while lead and not lead[-1].get('b'):
        rest.insert(0, lead.pop())
    return ctx.h(lead), ctx.h(rest)


def slug(s):
    return re.sub(r'[^a-z0-9]+', '-', s.lower()).strip('-')[:60]


# =============================================================== page
ICONS = {
    'Work and Family Budgets': '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3" y="7" width="18" height="13" rx="2"/><path d="M8 7V5a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/><path d="M3 12h18"/></svg>',
    'Health': '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 20s-7-4.4-7-10a4 4 0 0 1 7-2.6A4 4 0 0 1 19 10c0 5.6-7 10-7 10z"/></svg>',
    'Screens and Social Life': '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="7" y="2.5" width="10" height="19" rx="2"/><path d="M11 18h2"/></svg>',
    'Getting Around': '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M5 16l1.5-5A2 2 0 0 1 8.4 9.5h7.2a2 2 0 0 1 1.9 1.5L19 16"/><rect x="3" y="16" width="18" height="4" rx="1.5"/><circle cx="7" cy="20" r="1.2"/><circle cx="17" cy="20" r="1.2"/></svg>',
    'Better Data': '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/></svg>',
}
GROUP_KEYS = {'Work and Family Budgets': 'work', 'Health': 'health', 'Screens and Social Life': 'screens',
              'Getting Around': 'around', 'Better Data': 'data'}
CHEV = '<svg class="chev" viewBox="0 0 24 24" aria-hidden="true"><path d="M6 9l6 6 6-6"/></svg>'

# ---- demonstration bills and executive orders (made by legal_export.py from ../Legal Language)
LEGAL_MANIFEST = os.path.join(HERE, 'legal_manifest.json')
LEGAL = json.load(open(LEGAL_MANIFEST, encoding='utf-8'))['fixes'] if os.path.exists(LEGAL_MANIFEST) else {}
LAW_ICON = ('<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M7 3h7l5 5v13H7z"/><path d="M14 3v5h5"/>'
            '<path d="M10 12h6M10 15.5h6M10 19h4"/></svg>')


def law_button(key):
    """Button at the end of a fix that opens its demonstration bill(s) and executive order(s)."""
    if not LEGAL.get(key, {}).get('docs'):
        return ''
    return ('<div class="law-demo"><button type="button" class="law-btn" data-law="%s" aria-haspopup="dialog">%s'
            '<span>See a loose demonstration of how this might look as a law.</span></button></div>' % (key, LAW_ICON))


def law_data():
    out = {}
    for key, fx in LEGAL.items():
        out[key] = [{'name': d['name'], 'kind': d['kind'], 'title': d['title'], 'pages': d['pages'],
                     'pdf': 'assets/legal/%s.pdf?v=%s' % (d['file'], d['sha'][:10]),
                     'docx': 'assets/legal/%s.docx?v=%s' % (d['file'], d['sha'][:10])} for d in fx['docs']]
    return json.dumps(out, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/')


def build():
    doc = Doc(DOCX)
    blocks = read_blocks(doc)
    endnotes = read_endnotes(doc)
    S, h1_names = segment(blocks)

    # ---- figure order: images in the body between the summary and Notes, in order
    body_imgs = []
    started = False
    for b in blocks:
        if is_h1(b) and b['text'] == 'Executive Summary':
            started = True
        if is_h1(b) and b['text'] == 'Notes':
            break
        if started and b['type'] == 'img':
            body_imgs.append(b['target'])
    n_tabs = len(re.findall(r'<sheet name="Fig \d+[a-z]?- ', zipfile.ZipFile(XLSX).read('xl/workbook.xml').decode('utf-8')))
    assert len(body_imgs) == n_tabs, (len(body_imgs), n_tabs)   # report figures and workbook "Fig N-" tabs must line up

    # ---- images: fallbacks + sizes
    imgdir = os.path.join(WEB, 'assets', 'img')
    os.makedirs(imgdir, exist_ok=True)
    sizes = {}
    for k, tgt in enumerate(body_imgs, 1):
        data = doc.z.read('word/' + tgt)
        im = Image.open(io.BytesIO(data))
        sizes[k] = im.size
        im.save(os.path.join(imgdir, 'fig-%02d.png' % k), optimize=True)
    xz = zipfile.ZipFile(XLSX)
    logo = Image.open(io.BytesIO(xz.read('xl/media/image1.png'))).convert('RGBA')
    logo = logo.crop(logo.getbbox())
    logo.thumbnail((440, 440))
    logo.save(os.path.join(imgdir, 'family-studies-logo.png'), optimize=True)
    fav = Image.new('RGBA', (64, 64), (255, 248, 243, 255))
    mark = logo.copy(); mark.thumbnail((56, 56))
    fav.paste(mark, ((64 - mark.size[0]) // 2, (64 - mark.size[1]) // 2), mark)
    fav.save(os.path.join(imgdir, 'favicon.png'))
    # IFS wordmark from the report cover
    first_img = next(b['target'] for b in blocks if b['type'] == 'img')
    wm = Image.open(io.BytesIO(doc.z.read('word/' + first_img))).convert('RGBA')
    wm.save(os.path.join(imgdir, 'ifs-wordmark.png'), optimize=True)

    # ---- figures from the workbook
    raw = charts.extract(XLSX)
    names_lookup = make_names_lookup(XLSX)
    figs = figspec.build_figures(raw, sizes, names_lookup, OVERRIDES, charts.theme_accents(XLSX))
    figmap = {f['n']: f for f in figs}
    with open(os.path.join(WEB, 'assets', 'js', 'figures-data.js'), 'w', encoding='utf-8') as fh:
        fh.write('/* Generated by _build/build.py from the figures workbook. Do not edit by hand. */\n')
        fh.write('window.FIGS = ')
        json.dump({f['n']: f for f in figs}, fh, ensure_ascii=False, separators=(',', ':'))
        fh.write(';\n')

    ctx = Ctx(doc, figmap)
    ctx.img_to_fig = {t: k for k, t in enumerate(body_imgs, 1)}

    # ---- front matter
    title_tbl = next(b for b in blocks if b['type'] == 'table')
    cover_lines = [segs_text(p).strip() for p in title_tbl['rows'][0][0]]
    date_line, title, dek = cover_lines[0], cover_lines[1], cover_lines[2]
    authors = []
    for b in blocks:
        if b['type'] == 'p' and b['text'] in ('Lyman Stone', 'Peter Foreshaw Brookes') and b['text'] not in authors:
            authors.append(b['text'])
        if is_h1(b):
            break

    es = S['Executive Summary']
    es_paras = [b for b in es if b['type'] == 'p' and not b['text'].startswith('Table')]
    es_tables = [b for b in es if b['type'] == 'table']
    big_tbl, small_tbl, t1 = es_tables[0], es_tables[1], es_tables[2]
    t1_cap = next(b for b in es if b['type'] == 'p' and b['text'].startswith('Table 1'))

    # ---- problem narrative
    intro_name = next(n for n in h1_names if n.startswith('Introduction'))
    intro = S[intro_name]
    obj_i = next(i for i, b in enumerate(intro) if is_h2(b) and b['text'] == 'Objections')
    pre_obj, obj_blocks = intro[:obj_i], intro[obj_i + 1:]

    narrative = []
    narrative.append('<h2 class="section-kicker reveal">Executive Summary</h2>')
    for b in es_paras:
        narrative.append('<p class="body reveal">%s</p>' % ctx.h(b['segs']))
    narrative.append('<h2 class="section-kicker reveal">%s</h2>' % esc(intro_name))
    # principles: consecutive bold-lead paragraphs become a card list
    narrative.append(render_blocks(ctx, pre_obj))

    # ---- objections
    objections, _ = group_objections(obj_blocks)
    obj_html = objection_items(ctx, objections, 'objection')

    # ---- big fixes
    big_names = [n for n in h1_names if n.startswith('Fix ')]
    big_items = []
    for row in big_tbl['rows'][1:]:
        for p in row[0] if len(row) == 1 else row[-1]:
            pass
    big_paras = []
    for row in big_tbl['rows'][1:]:
        for cell in row:
            for p in cell:
                if segs_text(p).strip():
                    big_paras.append(p)
    big_tbl_head = segs_text(big_tbl['rows'][0][0][0]).strip()
    big_html = []
    for k, (p, sec) in enumerate(zip(big_paras, big_names), 1):
        segs = [dict(s) for s in p]
        # strip the leading "1<tab>" number
        txt = segs_html(segs, ctx.note_num)
        txt = re.sub(r'^\s*\d+\s*', '', txt)
        sec_blocks = S[sec]
        subs = []
        cur = None
        pre = []
        for b in sec_blocks:
            if is_h2(b):
                cur = {'title': b['text'], 'blocks': []}
                subs.append(cur)
            elif cur is None:
                pre.append(b)
            else:
                cur['blocks'].append(b)
        fid = 'fix-%s' % slug(sec.replace('Fix ', ''))
        sub_html = []
        for j, sb in enumerate(subs, 1):
            sid = '%s-%d' % (fid, j)
            if sb['title'] == 'Objections':
                # list only the bolded objections; each opens to its full response
                objs, intro = group_objections(sb['blocks'])
                inner = (render_blocks(ctx, intro, reveal=False) +
                         '<ol class="objection-list objection-list-nested">%s</ol>'
                         % ''.join(objection_items(ctx, objs, '%s-objection' % fid)))
            else:
                inner = render_blocks(ctx, sb['blocks'], reveal=False, facts=True)
            sub_html.append(
                '<li class="sub"><button class="sub-q" aria-expanded="false" aria-controls="%s"><span>%s</span>%s</button>'
                '<div class="collapse" id="%s"><div class="collapse-inner"><div class="sub-a">%s</div></div></div></li>'
                % (sid, esc(sb['title']), CHEV, sid, inner))
        big_html.append(
            '<li class="fix fix-big" id="%s"><button class="fix-q" aria-expanded="false" aria-controls="%s-a">'
            '<span class="fix-num">%d</span><span class="fix-text">%s</span>%s</button>'
            '<div class="collapse" id="%s-a"><div class="collapse-inner"><div class="fix-a">'
            '<h3 class="fix-title">%s</h3>%s<ol class="subs">%s</ol>%s</div></div></div></li>'
            % (fid, fid, k, txt, CHEV, fid, esc(sec), render_blocks(ctx, pre, reveal=False), ''.join(sub_html),
               law_button('big-%d' % k)))

    # ---- small fixes
    small_name = next(n for n in h1_names if n.endswith('Small Fixes'))
    sm = S[small_name]
    small_intro = []
    groups = []
    curg = None
    curf = None
    for b in sm:
        if is_h2(b):
            m = re.match(r'^(\d+)\s+(.*)$', b['text'])
            if m:
                curf = {'n': int(m.group(1)), 'title': m.group(2).strip(), 'blocks': []}
                curg['fixes'].append(curf)
            else:
                curg = {'name': b['text'], 'fixes': []}
                groups.append(curg)
                curf = None
        elif curf is not None:
            curf['blocks'].append(b)
        elif curg is None:
            small_intro.append(b)
    small_paras = [p for row in small_tbl['rows'][1:] for cell in row for p in cell if segs_text(p).strip()]
    small_head = segs_text(small_tbl['rows'][0][0][0]).strip()
    summaries = {}
    for p in small_paras:
        t = segs_text(p)
        m = re.match(r'^\s*(\d+)\s*', t)
        if m:
            h = re.sub(r'^\s*\d+\s*', '', segs_html(p, ctx.note_num))
            summaries[int(m.group(1))] = h
    assert len(summaries) == 25, len(summaries)
    small_html = []
    for g in groups:
        key = GROUP_KEYS.get(g['name'], slug(g['name']))
        nums = [f['n'] for f in g['fixes']]
        items = []
        for f in g['fixes']:
            fid = 'small-fix-%d' % f['n']
            items.append(
                '<li class="fix fix-small" id="%s"><button class="fix-q" aria-expanded="false" aria-controls="%s-a">'
                '<span class="fix-num">%d</span><span class="fix-text">%s</span>%s</button>'
                '<div class="collapse" id="%s-a"><div class="collapse-inner"><div class="fix-a">'
                '<h4 class="fix-title">%s</h4>%s%s</div></div></div></li>'
                % (fid, fid, f['n'], summaries[f['n']], CHEV, fid, esc(f['title']),
                   render_blocks(ctx, f['blocks'], reveal=False, facts=True), law_button('small-%d' % f['n'])))
        rng = '%d–%d' % (nums[0], nums[-1]) if len(nums) > 1 else str(nums[0])
        small_html.append(
            '<section class="fix-group reveal" data-group="%s" aria-label="%s">'
            '<header class="group-head"><span class="group-icon">%s</span><h4>%s</h4><span class="group-range">%s</span></header>'
            '<ol class="fixes">%s</ol></section>'
            % (key, html.escape(g['name'], quote=True), ICONS.get(g['name'], ''), esc(g['name']), rng, ''.join(items)))

    # ---- conclusion, appendix
    concl_name = next(n for n in h1_names if n.startswith('Conclusion'))
    concl = render_blocks(ctx, S[concl_name])
    appx_name = next(n for n in h1_names if n.startswith('Appendix'))
    appx = render_blocks(ctx, S[appx_name], reveal=False)
    t1_html = table_html(ctx, t1['rows'], ctx.h(t1_cap['segs']), None, 'data-table table-1')

    # ---- back matter: author bio, contact
    notes_blocks = S['Notes']
    bio = []
    for i, b in enumerate(notes_blocks):
        if b['type'] == 'p' and b['text'] == 'Lyman Stone' and i + 1 < len(notes_blocks):
            bio.append(notes_blocks[i + 1]['text'])
    contact_tbl = next((b for b in notes_blocks if b['type'] == 'table' and 'Contact' in segs_text(b['rows'][0][0][0] if b['rows'][0][0] else [])), None)
    contact = []
    if contact_tbl:
        for p in contact_tbl['rows'][0][0][1:]:
            t = segs_text(p).strip()
            if t:
                contact.append(t)
    copyright_line = next((b['text'] for b in notes_blocks if b['type'] == 'p' and '©' in b['text']), '© 2026 Institute for Family Studies')

    # ---- notes list (in order of first reference)
    notes_html = ''.join('<li id="note-%d">%s</li>' % (ctx.note_map[nid], endnotes.get(nid, '')) for nid in ctx.used_notes)

    # version tags make browsers fetch an asset again whenever its contents change
    import hashlib

    def ver(rel):
        with open(os.path.join(WEB, rel), 'rb') as fh:
            return hashlib.sha1(fh.read()).hexdigest()[:10]
    page = TEMPLATE.format(
        v_css=ver('assets/css/site.css'), v_data=ver('assets/js/figures-data.js'),
        v_charts=ver('assets/js/charts.js'), v_site=ver('assets/js/site.js'), v_legal=ver('assets/js/legal.js'),
        law_json=law_data(),
        title=esc(title), dek=esc(dek), date=esc(date_line),
        authors=' <span class="dot" aria-hidden="true">·</span> '.join(esc(a) for a in authors),
        narrative=''.join(narrative),
        objections=''.join(obj_html),
        big_head=esc(big_tbl_head), big=''.join(big_html),
        small_head=esc(small_head), small_intro=render_blocks(ctx, small_intro),
        small=''.join(small_html), table1=t1_html,
        concl_name=esc(concl_name), conclusion=concl,
        appx_name=esc(appx_name), appendix=appx,
        notes=notes_html,
        bio=esc(bio[0]) if bio else '',
        contact=''.join('<li>%s</li>' % esc(c) for c in contact),
        copyright=esc(copyright_line.replace('\t', ' ').strip()),
        meta_desc=html.escape(re.sub(r'\s+', ' ', es_paras[0]['text'])[:280], quote=True),
    )
    with open(os.path.join(WEB, 'index.html'), 'w', encoding='utf-8') as fh:
        fh.write(page)
    # side-by-side QA page (not part of the site; ignored by git)
    rows = ''.join('<div class="qa-row"><div class="qa-l">%s</div><div class="qa-r"><p>Fig %d (report image)</p><img src="assets/img/fig-%02d.png"></div></div>'
                   % (figure_html(ctx, f['n'], False), f['n'], f['n']) for f in figs)
    qa = ('<!doctype html><html><head><meta charset="utf-8"><title>Figure QA</title>'
          '<link href="https://fonts.googleapis.com/css2?family=Lato:wght@400;700;900&display=swap" rel="stylesheet">'
          '<link rel="stylesheet" href="assets/css/site.css"><style>body{padding:20px}.qa-row{display:grid;grid-template-columns:1fr 1fr;gap:24px;'
          'margin:0 0 40px;align-items:start}.qa-l .fig{margin:0}.qa-r img{width:100%%}.qa-r p{margin:0;font-size:12px}</style>'
          '<script>document.documentElement.classList.add("js")</script></head><body>%s'
          '<script src="https://cdn.jsdelivr.net/npm/echarts@5.5.1/dist/echarts.min.js"></script>'
          '<script src="assets/js/figures-data.js"></script><script src="assets/js/charts.js"></script><script src="assets/js/site.js"></script>'
          '</body></html>') % rows
    with open(os.path.join(WEB, '_qa.html'), 'w', encoding='utf-8') as fh:
        fh.write(qa)
    print('wrote index.html: %d objections, %d big fixes, %d small-fix groups, %d notes, %d figures'
          % (len(objections), len(big_html), len(groups), len(ctx.used_notes), len(figs)))


def make_names_lookup(path):
    """Given a scatter X range like 'Sheet'!$G$8:$G$40, return the text labels in the column to its left."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)

    def look(ref):
        m = re.match(r"^'?(.*?)'?!\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)$", ref or '')
        if not m:
            return None
        sheet, col, r1, _, r2 = m.groups()
        from openpyxl.utils import column_index_from_string, get_column_letter
        ci = column_index_from_string(col)
        if ci <= 1:
            return None
        ws = wb[sheet]
        for back in (1, 2):
            if ci - back < 1:
                break
            letter = get_column_letter(ci - back)
            vals = [ws['%s%d' % (letter, r)].value for r in range(int(r1), int(r2) + 1)]
            if vals and all(isinstance(v, str) and v.strip() for v in vals):
                return [v.strip() for v in vals]
        return None
    return look


# ---- per-figure adjustments, as {figure number: function(fig_spec)}. The figures workbook is the
# source of truth for figure text; add an entry here only for a deliberate web-only change.
OVERRIDES = {}

TEMPLATE = open(os.path.join(HERE, 'template.html'), encoding='utf-8').read()

if __name__ == '__main__':
    os.makedirs(os.path.join(WEB, 'assets', 'js'), exist_ok=True)
    build()
