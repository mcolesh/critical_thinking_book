"""Per-version source registry for /book (Python 3.8+, stdlib only).

usage:
  sources.py build SEED.json OUTDIR [--previous REGISTRY.json]
      SEED: {"version":N,"covers":[...],"sources":[{id,status,read,chapters,claims,csl:{...}}],"claims":[...]}
      Fills bibliographic data for DOI items from doi.org (publisher registration). Seed values that the
      publisher record lacks are kept; conflicts are reported, never silently overwritten.
      Writes OUTDIR/sources.json, sources.csl.json (snapshot), id-map.csv, pending-sync.md, conflicts.json.
      With --previous, Zotero mappings (library type/id, item key) are carried forward by source id.
"""
import csv
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zotero  # noqa: E402

STATUSES = ('Verified', 'Needs Review', 'Candidate', 'Rejected')
KEEP = ('type', 'title', 'author', 'issued', 'container-title', 'volume', 'issue', 'page', 'DOI', 'ISBN',
        'publisher', 'URL', 'edition')


def norm_publisher(c):
    out = {k: c[k] for k in KEEP if c.get(k)}
    sub = c.get('subtitle')
    sub = sub[0] if isinstance(sub, list) and sub else sub
    if sub and out.get('title') and sub.lower() not in out['title'].lower():
        out['title'] = out['title'] + ': ' + sub
    if isinstance(out.get('container-title'), list):
        out['container-title'] = out['container-title'][0] if out['container-title'] else ''
    if 'author' in out:
        out['author'] = [{k: a[k] for k in ('family', 'given', 'literal') if a.get(k)} for a in out['author']]
    if 'issued' in out:
        out['issued'] = {'date-parts': out['issued'].get('date-parts', [[]])[:1]}
    return out


def build(seed_path, outdir, previous=None):
    seed = json.loads(Path(seed_path).read_text(encoding='utf-8'))
    prev = {}
    if previous:
        prev = {s['id']: s for s in json.loads(Path(previous).read_text(encoding='utf-8')).get('sources', [])}
    out, conflicts = [], []
    for s in seed['sources']:
        assert s['status'] in STATUSES, s['id']
        csl = dict(s.get('csl', {}))
        csl['id'] = s['id']
        if csl.get('DOI'):
            pub = zotero.doi_csl(csl['DOI'])
            if pub:
                p = norm_publisher(pub)
                for k, v in p.items():
                    if k in csl and csl[k] and k in ('volume', 'issue', 'page') and str(csl[k]) != str(v):
                        conflicts.append({'id': s['id'], 'field': k, 'seed': csl[k], 'publisher': v})
                    csl[k] = v
                s['bibliographic_check'] = 'doi.org publisher record'
            else:
                s['bibliographic_check'] = 'DOI lookup failed - needs review'
        else:
            s.setdefault('bibliographic_check', 'no DOI - manual details from evidence map')
        z = (prev.get(s['id']) or {}).get('zotero') or {'library_type': None, 'library_id': None, 'item_key': None}
        s['csl'] = csl
        s['zotero'] = z
        s['sync'] = 'mapped' if z.get('item_key') else ('pending' if needs_sync(s) else 'local-only')
        out.append(s)
    reg = {'version': seed['version'], 'collection_path': seed.get('collection_path'),
           'covers': seed.get('covers', []), 'sources': out, 'claims': seed.get('claims', [])}
    pend = write_registry(reg, outdir, conflicts)
    return {'sources': len(out), 'pending_sync': len(pend), 'conflicts': len(conflicts),
            'doi_filled': sum(1 for s in out if s.get('bibliographic_check') == 'doi.org publisher record'),
            'doi_failed': [s['id'] for s in out if s.get('bibliographic_check', '').startswith('DOI lookup failed')]}


def needs_sync(s):
    """Author decision 14.12.2026: cited sources go to Zotero whatever their review status; others only when Verified."""
    return s['status'] != 'Rejected' and (s.get('cited') or s['status'] == 'Verified')


def write_registry(reg, outdir, conflicts):
    out = reg['sources']
    o = Path(outdir)
    o.mkdir(parents=True, exist_ok=True)
    (o / 'sources.json').write_text(json.dumps(reg, ensure_ascii=False, indent=1), encoding='utf-8')
    (o / 'sources.csl.json').write_text(json.dumps([s['csl'] for s in out], ensure_ascii=False, indent=1), encoding='utf-8')
    (o / 'conflicts.json').write_text(json.dumps(conflicts, ensure_ascii=False, indent=1), encoding='utf-8')
    with (o / 'id-map.csv').open('w', encoding='utf-8', newline='') as f:
        w = csv.writer(f)
        w.writerow(['source_id', 'status', 'read', 'doi', 'zotero_library_type', 'zotero_library_id', 'zotero_item_key', 'sync'])
        for s in out:
            z = s['zotero']
            w.writerow([s['id'], s['status'], s.get('read', ''), s['csl'].get('DOI', ''), z.get('library_type') or '',
                        z.get('library_id') or '', z.get('item_key') or '', s['sync']])
    pend = [s for s in out if s['sync'] in ('pending', 'conflict')]
    lines = ['# ממתינים לסנכרון Zotero (גרסה %s)' % reg['version'], '',
             'מקורות מצוטטים נכנסים לספרייה בתגית מצב הבדיקה שלהם. מקורות שאינם מצוטטים נכנסים רק כשהם Verified.',
             'מקור במצב conflict דורש הכרעה ידנית בין כמה פריטים קיימים ב־Zotero.', '']
    lines += ['- %s [%s] — %s (%s)' % (s['id'], s['sync'], s['csl'].get('title', '[כותרת חסרה]'), s['csl'].get('DOI', 'ללא DOI'))
              for s in pend]
    if not pend:
        lines.append('אין פריטים ממתינים.')
    (o / 'pending-sync.md').write_text('\n'.join(lines) + '\n', encoding='utf-8')
    return pend


if __name__ == '__main__':
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8')
    a = sys.argv[1:]
    if len(a) >= 3 and a[0] == 'build':
        prev = a[a.index('--previous') + 1] if '--previous' in a else None
        print(json.dumps(build(a[1], a[2], prev), ensure_ascii=False, indent=1))
    else:
        print(__doc__)
        sys.exit(2)
