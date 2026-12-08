"""Export the demonstration bills and executive orders for the web edition.

Reads  ../Legal Language/<Big Fix N - ...|Small Fix NN - ...>/*.docx  (drafting notes are left out)
Writes assets/legal/<key>_<slug>.docx and .pdf, and _build/legal_manifest.json, which build.py
reads to put a "See a loose demonstration..." button at the end of each fix.

Needs Microsoft Word (PDFs are made with Word's own export, so they match the .docx exactly).
Run it again after the drafts change, then run build.py:
    python _build/legal_export.py
"""
import hashlib
import json
import os
import re
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
WEB = os.path.dirname(HERE)
ROOT = os.path.dirname(WEB)
SRC = os.path.join(ROOT, 'Legal Language')
OUT = os.path.join(WEB, 'assets', 'legal')
MANIFEST = os.path.join(HERE, 'legal_manifest.json')


def slug(s):
    return re.sub(r'[^a-z0-9]+', '-', s.lower()).strip('-')


def sha(path):
    with open(path, 'rb') as fh:
        return hashlib.sha1(fh.read()).hexdigest()


def collect():
    fixes = {}
    for folder in sorted(os.listdir(SRC)):
        m = re.match(r'^(Big|Small) Fix (\d+) - (.+)$', folder)
        if not m or not os.path.isdir(os.path.join(SRC, folder)):
            continue
        key = '%s-%d' % (m.group(1).lower(), int(m.group(2)))
        docs = []
        for f in sorted(os.listdir(os.path.join(SRC, folder))):
            if not f.lower().endswith('.docx') or f.startswith('~$') or 'drafting notes' in f.lower():
                continue
            name = os.path.splitext(f)[0]
            name = re.sub(r'^\d+\s+', '', name)                     # "01 Bill - X" -> "Bill - X"
            dm = re.match(r'^(Bill|Executive Order)\s+-\s+(.+)$', name)
            kind, title = (dm.group(1), dm.group(2)) if dm else ('Document', name)
            docs.append({'src': os.path.join(SRC, folder, f), 'name': name, 'kind': kind, 'title': title,
                         'file': '%s_%s' % (key, slug(name))})
        fixes[key] = {'folder': folder, 'fix': m.group(3), 'docs': docs}
    return fixes


def main():
    fixes = collect()
    os.makedirs(OUT, exist_ok=True)
    old = {}
    if os.path.exists(MANIFEST):
        with open(MANIFEST, encoding='utf-8') as fh:
            for docs in json.load(fh)['fixes'].values():
                for d in docs['docs']:
                    old[d['file']] = d
    todo = []
    for fx in fixes.values():
        for d in fx['docs']:
            d['sha'] = sha(d['src'])
            pdf = os.path.join(OUT, d['file'] + '.pdf')
            prev = old.get(d['file'])
            if prev and prev.get('sha') == d['sha'] and os.path.exists(pdf):
                d['pages'] = prev.get('pages')
                continue
            todo.append(d)
    if todo:
        import fitz
        import win32com.client
        word = win32com.client.DispatchEx('Word.Application')   # a private instance; never the user's open Word
        word.Visible = False
        word.DisplayAlerts = 0
        try:
            for d in todo:
                pdf = os.path.join(OUT, d['file'] + '.pdf')
                doc = word.Documents.Open(d['src'], ReadOnly=True, AddToRecentFiles=False)
                doc.ExportAsFixedFormat(pdf, 17, OpenAfterExport=False, OptimizeFor=0, CreateBookmarks=1,
                                        DocStructureTags=True, BitmapMissingFonts=True, UseISO19005_1=False)
                doc.Close(False)
                with fitz.open(pdf) as p:
                    d['pages'] = p.page_count
                print('  exported %-70s %3d pages' % (d['file'], d['pages']))
        finally:
            word.Quit()
    keep = set()
    for fx in fixes.values():
        for d in fx['docs']:
            shutil.copyfile(d['src'], os.path.join(OUT, d['file'] + '.docx'))
            keep |= {d['file'] + '.docx', d['file'] + '.pdf'}
    for f in os.listdir(OUT):                                       # drop files for drafts that no longer exist
        if f not in keep:
            os.remove(os.path.join(OUT, f))
            print('  removed', f)
    manifest = {'fixes': {k: {'folder': v['folder'], 'fix': v['fix'],
                              'docs': [{x: d[x] for x in ('file', 'name', 'kind', 'title', 'pages', 'sha')} for d in v['docs']]}
                          for k, v in fixes.items()}}
    with open(MANIFEST, 'w', encoding='utf-8') as fh:
        json.dump(manifest, fh, ensure_ascii=False, indent=1)
    n = sum(len(v['docs']) for v in fixes.values())
    print('legal documents: %d fixes, %d documents (%d exported this run)' % (len(fixes), n, len(todo)))


if __name__ == '__main__':
    sys.exit(main())
