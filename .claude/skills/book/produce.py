"""Produce a finished chapter or cumulative-book DOCX (Windows, Word + Zotero). Python 3.8+, stdlib only.

usage:
  produce.py chapter TEMPLATE REGISTRY SRC.book.txt OUT.docx "title" WORKDIR [PREFIX.book.txt ...]
  produce.py book    TEMPLATE REGISTRY OUT.docx "title" WORKDIR SRC1.book.txt [...] --bib CH1.docx [...]

Steps: build_docx (markup -> DOCX)  ->  word_render.ps1 (-Zotero for chapters: Zotero Refresh; fields, TOC,
footnote pages)  ->  build_docx marks (*, **, ... per page)  ->  word_render.ps1 again, repeated until the
page of every note is unchanged (max 4 rounds). Intermediate files and the check PDF go to WORKDIR;
only OUT.docx is written outside it.
"""
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import build_docx  # noqa: E402


def winpath(p):
    return str(Path(p).resolve()).replace('/', '\\')


def render(src, out, pdf, pages, zotero=False):
    cmd = ['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(HERE / 'word_render.ps1'),
           '-InDocx', winpath(src), '-OutDocx', winpath(out), '-PagesJson', winpath(pages)]
    if pdf:
        cmd += ['-OutPdf', winpath(pdf)]
    if zotero:
        cmd.append('-Zotero')
    p = subprocess.run(cmd, capture_output=True, timeout=900)
    log = p.stdout.decode('utf-8', 'replace') + p.stderr.decode('utf-8', 'replace')
    if p.returncode != 0:
        raise RuntimeError('word_render failed:\n' + log)
    info = dict(line.split('=', 1) for line in log.splitlines() if '=' in line and ' ' not in line.split('=', 1)[0])
    return info, json.loads(Path(pages).read_text(encoding='utf-8-sig') or '[]')


def finish(raw, out, work, stem, zotero):
    """raw DOCX -> rendered, marked, stable OUT.docx; returns a report."""
    work = Path(work)
    s1, p1 = work / (stem + '-s1.docx'), work / (stem + '-pages1.json')
    info, pages = render(raw, s1, None, p1, zotero=zotero)
    report = {'zotero': info.get('zoteroFields'), 'rounds': []}
    cur = s1
    for rnd in range(1, 5):
        marked = work / ('%s-m%d.docx' % (stem, rnd))
        mk = build_docx.set_marks(str(cur), pages, str(marked))
        nxt, pj = work / ('%s-r%d.docx' % (stem, rnd)), work / ('%s-pages%d.json' % (stem, rnd + 1))
        info, new_pages = render(marked, nxt, work / (stem + '.pdf'), pj)
        report['rounds'].append({'marks': mk, 'pages': info.get('pages'), 'fieldErrors': info.get('fieldErrors'),
                                 'stable': new_pages == pages})
        cur = nxt
        if new_pages == pages:
            break
        pages = new_pages
    else:
        raise RuntimeError('footnote pages did not settle after 4 rounds')
    if int(report['rounds'][-1]['fieldErrors'] or 0):
        raise RuntimeError('field errors in %s' % cur)
    shutil.copyfile(cur, out)
    report['out'] = str(out)
    report['pdf'] = str(work / (stem + '.pdf'))
    return report


def main(a):
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8')
    if a and a[0] == 'chapter' and len(a) >= 7:
        tpl, reg, src, out, title, work = a[1:7]
        Path(work).mkdir(parents=True, exist_ok=True)
        stem = Path(src).name.split('.')[0]
        raw = Path(work) / (stem + '-raw.docx')
        d = build_docx.Doc(tpl, reg)
        prefix = ''.join(d.render(x) for x in a[7:])
        d.save(prefix + d.render(src), str(raw), title)
        rep = finish(raw, out, work, stem, zotero=True)
        rep.update(footnotes=len(d.fns), cited=len(d.cited))
    elif a and a[0] == 'book' and '--bib' in a:
        tpl, reg, out, title, work = a[1:6]
        rest = a[6:]
        srcs, bibs = rest[:rest.index('--bib')], rest[rest.index('--bib') + 1:]
        Path(work).mkdir(parents=True, exist_ok=True)
        raw = Path(work) / 'book-raw.docx'
        d = build_docx.Doc(tpl, reg, mode='static', bibs=[build_docx.extract_bibliography(b) for b in bibs])
        front, dropped = d.front_matter()
        d.save(front + ''.join(d.render(s) for s in srcs), str(raw), title)
        rep = finish(raw, out, work, 'book', zotero=False)
        rep.update(footnotes=len(d.fns), dropped_template_placeholders=dropped, bibliographies=len(bibs))
    else:
        print(__doc__)
        sys.exit(2)
    print(json.dumps(rep, ensure_ascii=False, indent=1))


if __name__ == '__main__':
    main(sys.argv[1:])
