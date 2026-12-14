"""Zotero bridge for /book. Python 3.8+, standard library only.

Read paths: Zotero connector (always, when Zotero runs), Zotero local API (when enabled in
Zotero > Settings > Advanced > "Allow other applications on this computer to communicate with Zotero"),
Zotero Web API (when ZOTERO_API_KEY + ZOTERO_LIBRARY_ID are set in the environment).
Write paths: Zotero Web API only. Never the database. Never prints or stores the key.

Project collection: an existing top-level collection (default name "CriticalThinking", override with
ZOTERO_PROJECT_COLLECTION). Under it one subcollection per book version ("גרסה N"), and under that the
three parts and 28 chapters of the master spec.
"""
import json
import os
import re
import urllib.request
import urllib.error
import urllib.parse
from pathlib import Path

CONNECTOR = 'http://127.0.0.1:23119'
WEB = 'https://api.zotero.org'
PROJECT = os.environ.get('ZOTERO_PROJECT_COLLECTION', 'CriticalThinking')
TAGS = ('Candidate', 'Verified', 'Needs Review', 'Rejected', 'Cited')
_noproxy = urllib.request.build_opener(urllib.request.ProxyHandler({}))
_web = urllib.request.build_opener()


def _req(opener, method, url, headers=None, body=None, timeout=10):
    data = None if body is None else json.dumps(body).encode('utf-8')
    r = urllib.request.Request(url, data=data, method=method, headers=headers or {})
    if data is not None:
        r.add_header('Content-Type', 'application/json')
    try:
        with opener.open(r, timeout=timeout) as resp:
            raw = resp.read()
            return resp.status, dict(resp.headers), (json.loads(raw) if raw[:1] in (b'{', b'[') else raw.decode('utf-8', 'replace'))
    except urllib.error.HTTPError as e:
        return e.code, dict(e.headers or {}), e.read().decode('utf-8', 'replace')[:300]
    except (urllib.error.URLError, OSError, ValueError) as e:
        return None, {}, str(e)[:200]


# ---------------- availability ----------------
def connector():
    s, _, b = _req(_noproxy, 'GET', CONNECTOR + '/connector/ping', timeout=4)
    out = {'running': s == 200}
    if s == 200:
        s2, _, sel = _req(_noproxy, 'POST', CONNECTOR + '/connector/getSelectedCollection',
                          {'X-Zotero-Connector-API-Version': '3'}, {}, timeout=6)
        if s2 == 200 and isinstance(sel, dict):
            out.update(library=sel.get('libraryName'), editable=sel.get('libraryEditable'),
                       collections=[{'id': t.get('id'), 'name': t.get('name'), 'level': t.get('level')}
                                    for t in sel.get('targets', [])])
    return out


def local_api():
    s, _, _ = _req(_noproxy, 'GET', CONNECTOR + '/api/users/0/collections?limit=1', timeout=4)
    return {'status': s, 'enabled': s == 200,
            'hint': None if s == 200 else 'Enable Zotero > Settings > Advanced > allow other applications to communicate'}


def _env(name):
    """Process environment first; on Windows fall back to the user's stored variables,
    so a value set after the editor started is still found. Never printed or logged."""
    val = os.environ.get(name)
    if val or os.name != 'nt' or os.environ.get('ZOTERO_NO_USER_ENV'):
        return val
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, 'Environment') as k:
            return winreg.QueryValueEx(k, name)[0] or None
    except OSError:
        return None


def web_config():
    key, lib = _env('ZOTERO_API_KEY'), _env('ZOTERO_LIBRARY_ID')
    typ = _env('ZOTERO_LIBRARY_TYPE') or 'user'
    return (key, typ, lib) if key and lib and typ in ('user', 'group') else None


def web_access():
    cfg = web_config()
    if not cfg:
        return {'configured': False, 'write': False,
                'hint': 'Set ZOTERO_API_KEY (write access) and ZOTERO_LIBRARY_ID as user environment variables'}
    key, typ, lib = cfg
    s, _, b = _req(_web, 'GET', '%s/keys/current' % WEB, {'Zotero-API-Key': key, 'Zotero-API-Version': '3'})
    if s != 200 or not isinstance(b, dict):
        return {'configured': True, 'write': False, 'status': s}
    acc = b.get('access', {})
    if typ == 'user' and str(b.get('userID')) != str(lib):
        return {'configured': True, 'library_type': typ, 'library_id': lib, 'read': False, 'write': False,
                'hint': 'ZOTERO_LIBRARY_ID must be the numeric userID shown at zotero.org/settings/keys, not the username'}
    scope = acc.get('user', {}) if typ == 'user' else acc.get('groups', {}).get(lib, acc.get('groups', {}).get('all', {}))
    return {'configured': True, 'library_type': typ, 'library_id': lib,
            'read': bool(scope.get('library')), 'write': bool(scope.get('write'))}


def word_plugin():
    startup = Path(os.environ.get('APPDATA', '')) / 'Microsoft' / 'Word' / 'STARTUP'
    return {'Zotero.dotm': (startup / 'Zotero.dotm').is_file(), 'startup_folder': str(startup)}


def check():
    con = connector()
    proj = [c for c in con.get('collections', []) if c['name'] == PROJECT]
    return {'connector': con, 'project_collection': PROJECT,
            'project_collection_found': bool(proj), 'project_collection_ids': [c['id'] for c in proj],
            'local_api': local_api(), 'web_api': web_access(), 'word_plugin': word_plugin(),
            'can_search': local_api()['enabled'] or web_config() is not None,
            'can_write': web_access().get('write', False)}


# ---------------- structure ----------------
def plan_structure(master_md, version):
    """Version subcollection, parts and chapters as named in the master spec (TOC section)."""
    text = Path(master_md).read_text(encoding='utf-8')
    toc = text[text.index('## תוכן העניינים'):text.index('\n---', text.index('## תוכן העניינים'))]
    parts, cur = [], None
    for line in toc.splitlines():
        m = re.match(r'^### (חלק .+)$', line.strip())
        if m:
            cur = {'name': m.group(1).strip(), 'chapters': []}
            parts.append(cur)
            continue
        m = re.match(r'^- (\d+)\\?\.\s+(.+)$', line.strip())
        if m and cur:
            cur['chapters'].append('פרק %02d — %s' % (int(m.group(1)), m.group(2).strip()))
    n = sum(len(p['chapters']) for p in parts)
    if n != 28 or len(parts) != 3:
        raise ValueError('Master TOC parse mismatch: %d parts, %d chapters' % (len(parts), n))
    return {'root': PROJECT, 'version': 'גרסה %d' % version, 'parts': parts}


def chapter_collection_name(structure, chapter):
    for p in structure['parts']:
        for c in p['chapters']:
            if c.startswith('פרק %02d ' % chapter):
                return p['name'], c
    raise KeyError(chapter)


# ---------------- web API writes (idempotent, no deletes, no merges) ----------------
class Web:
    def __init__(self):
        cfg = web_config()
        if not cfg:
            raise RuntimeError('Zotero Web API not configured')
        self.key, self.typ, self.lib = cfg
        self.base = '%s/%ss/%s' % (WEB, self.typ, self.lib)

    def _h(self):
        return {'Zotero-API-Key': self.key, 'Zotero-API-Version': '3'}

    def get(self, path):
        s, h, b = _req(_web, 'GET', self.base + path, self._h(), timeout=20)
        if s != 200:
            raise RuntimeError('Zotero GET %s -> %s' % (path.split('?')[0], s))
        return b

    def post(self, path, body):
        s, h, b = _req(_web, 'POST', self.base + path, self._h(), body, timeout=30)
        if s != 200 or not isinstance(b, dict) or b.get('failed'):
            raise RuntimeError('Zotero POST %s -> %s %s' % (path, s, str(b.get('failed') if isinstance(b, dict) else '')[:200]))
        return b

    def collections(self):
        out, start = [], 0
        while True:
            page = self.get('/collections?limit=100&start=%d' % start)
            out += page
            if len(page) < 100:
                return out
            start += 100

    def ensure_collection(self, name, parent_key, existing):
        for c in existing:
            d = c['data']
            if d['name'] == name and (d.get('parentCollection') or False) == (parent_key or False):
                return d['key'], False
        res = self.post('/collections', [{'name': name, 'parentCollection': parent_key or False}])
        key = res['successful']['0']['key']
        existing.append({'data': {'key': key, 'name': name, 'parentCollection': parent_key or False}})
        return key, True

    def ensure_structure(self, structure):
        cols = self.collections()
        roots = [c for c in cols if c['data']['name'] == structure['root'] and not c['data'].get('parentCollection')]
        if len(roots) != 1:
            raise RuntimeError('Project collection "%s" must exist exactly once at top level (found %d)'
                               % (structure['root'], len(roots)))
        created, keys = [], {}
        vkey, new = self.ensure_collection(structure['version'], roots[0]['data']['key'], cols)
        keys['version'] = vkey
        if new: created.append(structure['version'])
        for p in structure['parts']:
            pkey, new = self.ensure_collection(p['name'], vkey, cols)
            keys[p['name']] = pkey
            if new: created.append(p['name'])
            for ch in p['chapters']:
                ckey, new = self.ensure_collection(ch, pkey, cols)
                keys[ch] = ckey
                if new: created.append(ch)
        return keys, created

    def find(self, csl):
        """Candidate matches by DOI, ISBN or title+year. Returns list of (key, reason)."""
        hits = []
        for field, reason in (('DOI', 'doi'), ('ISBN', 'isbn')):
            v = (csl.get(field) or '').strip()
            if v:
                for it in self.get('/items?q=%s&qmode=everything&limit=10' % urllib.parse.quote(v)):
                    d = it['data']
                    if v.lower() in (d.get('DOI', '') + ' ' + d.get('ISBN', '') + ' ' + d.get('extra', '')).lower():
                        hits.append((d['key'], reason))
                if hits:
                    return hits
        t = (csl.get('title') or '').strip()
        if t:
            for it in self.get('/items?q=%s&limit=10' % urllib.parse.quote(t[:80])):
                d = it['data']
                if d.get('title', '').strip().lower() == t.lower():
                    hits.append((d['key'], 'title'))
        return hits

    def add_to_collections(self, key, collection_keys, tags):
        it = self.get('/items/%s' % key)
        d = it['data']
        cols = sorted(set(d.get('collections', [])) | set(collection_keys))
        tg = {t['tag'] for t in d.get('tags', [])} | set(tags)
        self.post('/items', [{'key': key, 'version': d['version'], 'collections': cols,
                              'tags': [{'tag': t} for t in sorted(tg)]}])

    def update_fields(self, key, fields):
        """Change some fields of one item (optimistic concurrency on the item version); returns the new data."""
        d = self.get('/items/%s' % key)['data']
        body = dict(fields, key=key, version=d['version'])
        self.post('/items', [body])
        return self.get('/items/%s' % key)['data']

    def create_from_csl(self, csl, collection_keys, tags):
        item = csl_to_zotero(csl)
        item['collections'] = list(collection_keys)
        item['tags'] = [{'tag': t} for t in tags]
        res = self.post('/items', [item])
        return res['successful']['0']['key']


# ---------------- CSL <-> Zotero ----------------
_TYPES = {'article-journal': 'journalArticle', 'journal-article': 'journalArticle', 'book': 'book',
          'chapter': 'bookSection', 'book-chapter': 'bookSection', 'entry-encyclopedia': 'encyclopediaArticle',
          'webpage': 'webpage', 'article-magazine': 'magazineArticle', 'report': 'report',
          'paper-conference': 'conferencePaper', 'proceedings-article': 'conferencePaper',
          'article-newspaper': 'newspaperArticle'}
# CSL variable -> Zotero field, per Zotero item type (only fields valid for that type).
_FIELDS = {
    'journalArticle': {'container-title': 'publicationTitle', 'volume': 'volume', 'issue': 'issue', 'page': 'pages', 'DOI': 'DOI', 'ISSN': 'ISSN'},
    'book': {'publisher': 'publisher', 'publisher-place': 'place', 'ISBN': 'ISBN', 'edition': 'edition'},
    'bookSection': {'container-title': 'bookTitle', 'publisher': 'publisher', 'publisher-place': 'place', 'page': 'pages', 'ISBN': 'ISBN'},
    'conferencePaper': {'container-title': 'proceedingsTitle', 'event-title': 'conferenceName', 'publisher': 'publisher',
                        'publisher-place': 'place', 'page': 'pages', 'DOI': 'DOI', 'ISBN': 'ISBN'},
    'magazineArticle': {'container-title': 'publicationTitle', 'volume': 'volume', 'issue': 'issue', 'page': 'pages'},
    'encyclopediaArticle': {'container-title': 'encyclopediaTitle', 'publisher': 'publisher', 'edition': 'edition'},
    'webpage': {'container-title': 'websiteTitle'},
    'report': {'publisher': 'institution', 'publisher-place': 'place', 'number': 'reportNumber', 'page': 'pages'},
    'newspaperArticle': {'container-title': 'publicationTitle', 'page': 'pages'},
    'document': {'publisher': 'publisher'},
}


def _date(c, key):
    parts = (c.get(key, {}) or {}).get('date-parts') or [[]]
    return '-'.join('%02d' % x if i else str(x) for i, x in enumerate(parts[0]))


def _plain(v):
    """Publisher records sometimes carry HTML entities or tags (&amp;, <i>); Zotero fields hold plain text."""
    import html
    if isinstance(v, str):
        return re.sub(r'<[^>]+>', '', html.unescape(v))
    if isinstance(v, list):
        return [_plain(x) for x in v]
    if isinstance(v, dict):
        return {k: _plain(x) for k, x in v.items()}
    return v


def csl_to_zotero(c):
    c = _plain(c)
    t = _TYPES.get(c.get('type'), 'document')
    creators = []
    for role in ('author', 'editor'):
        for a in c.get(role, []):
            if a.get('literal'):
                creators.append({'creatorType': role, 'name': a['literal']})
            else:
                creators.append({'creatorType': role, 'firstName': a.get('given', ''), 'lastName': a.get('family', '')})
    it = {'itemType': t, 'title': c.get('title', ''), 'creators': creators, 'date': _date(c, 'issued'), 'url': c.get('URL', '')}
    fields = _FIELDS[t]
    for var, fld in fields.items():
        if c.get(var):
            it[fld] = str(c[var])
    extra = []
    if c.get('DOI') and 'DOI' not in fields:
        extra.append('DOI: %s' % c['DOI'])
    if c.get('accessed') and t == 'webpage':
        it['accessDate'] = _date(c, 'accessed')
    extra.append('book-source-id: %s' % c.get('id', ''))
    it['extra'] = '\n'.join(extra)
    return it


def doi_csl(doi, timeout=20):
    """Publisher-registered CSL JSON via doi.org content negotiation (Crossref/DataCite)."""
    r = urllib.request.Request('https://doi.org/' + urllib.parse.quote(doi, safe='/:()._-;'),
                               headers={'Accept': 'application/vnd.citationstyles.csl+json', 'User-Agent': 'book-sources/1.0'})
    try:
        with _web.open(r, timeout=timeout) as resp:
            return json.loads(resp.read().decode('utf-8'))
    except Exception:
        return None


# ---------------- sync (registry -> Zotero) ----------------
CITE_RE = re.compile(r'\[(@[^\]]+)\]')


def cited_ids(manuscripts):
    """{source_id: set(chapters)} from [@id; @id] markers in chapter manuscripts {chapter: path}."""
    out = {}
    for ch, path in manuscripts.items():
        for m in CITE_RE.finditer(Path(path).read_text(encoding='utf-8')):
            for sid in re.findall(r'@([\w\-]+)', m.group(1)):
                out.setdefault(sid, set()).add(int(ch))
    return out


def item_uri(typ, lib, key):
    return 'http://zotero.org/%ss/%s/items/%s' % (typ, lib, key)


def _year(csl):
    return str(((csl.get('issued') or {}).get('date-parts') or [[None]])[0][0] or '')


def sync(reg_in, outdir, version, master_md, manuscripts, review_tag='Needs Review'):
    """Create/locate cited sources in Zotero under CriticalThinking > גרסה N > part > chapter.
    Search before create; a single DOI/ISBN hit, or a title+year hit, is reused (collections and tags are
    added, nothing removed); several hits are left as a conflict for the author. Writes a new registry."""
    import sources as srcmod
    reg = json.loads(Path(reg_in).read_text(encoding='utf-8'))
    cited = cited_ids(manuscripts)
    known = {s['id'] for s in reg['sources']}
    missing = sorted(set(cited) - known)
    if missing:
        raise ValueError('Cited but not in registry: %s' % ', '.join(missing))
    web = Web()
    structure = plan_structure(master_md, version)
    keys, created_cols = web.ensure_structure(structure)
    log, conflicts = [], []
    for s in reg['sources']:
        if s['id'] in cited:
            s['cited'] = True
            s['chapters'] = sorted(set(s.get('chapters') or []) | cited[s['id']])
            # Author decision 14.12.2026: the author verifies sources in Zotero; until then every cited one is Needs Review.
            s.setdefault('evidence_team_status', s['status'])
            if s['status'] != 'Rejected':
                s['status'] = review_tag
        z = s.get('zotero') or {}
        # Only cited sources go in now: the author verifies them in Zotero (an uncited source waits until cited).
        if z.get('item_key') or not s.get('cited') or s['status'] == 'Rejected':
            s['sync'] = 'mapped' if z.get('item_key') else 'local-only'
            continue
        cols = [keys[chapter_collection_name(structure, ch)[1]] for ch in s.get('chapters') or []]
        tags = [s['status']] + (['Cited'] if s.get('cited') else [])
        csl = s['csl']
        hits = []
        for key, reason in web.find(csl):
            if reason == 'title':
                d = web.get('/items/%s' % key)['data']
                if _year(csl) and _year(csl) not in d.get('date', ''):
                    continue
            if key not in [h[0] for h in hits]:
                hits.append((key, reason))
        if len(hits) > 1:
            s['sync'] = 'conflict'
            conflicts.append({'id': s['id'], 'kind': 'several Zotero matches', 'candidates': hits})
            log.append({'id': s['id'], 'action': 'conflict'})
            continue
        if hits:
            key = hits[0][0]
            web.add_to_collections(key, cols, tags)
            action = 'matched existing by ' + hits[0][1]
        else:
            key = web.create_from_csl(csl, cols, tags)
            action = 'created'
        s['zotero'] = {'library_type': web.typ, 'library_id': web.lib, 'item_key': key,
                       'uri': item_uri(web.typ, web.lib, key)}
        s['zotero_csl'] = web.get('/items/%s?format=csljson' % key)['items'][0]
        s['sync'] = 'synced'
        log.append({'id': s['id'], 'action': action, 'item_key': key, 'collections': len(cols), 'tags': tags})
    reg['collection_path'] = '%s > %s' % (PROJECT, structure['version'])
    pend = srcmod.write_registry(reg, outdir, conflicts)
    Path(outdir, 'sync-log.json').write_text(json.dumps({'collections_created': created_cols, 'items': log},
                                                        ensure_ascii=False, indent=1), encoding='utf-8')
    return {'collections_created': len(created_cols), 'created': sum(1 for x in log if x['action'] == 'created'),
            'matched': sum(1 for x in log if x['action'].startswith('matched')), 'conflicts': len(conflicts),
            'still_pending': len(pend)}


if __name__ == '__main__':
    import sys
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8')
    a = sys.argv[1:]
    if len(a) >= 6 and a[0] == 'sync':
        # zotero.py sync REG_IN OUTDIR VERSION MASTER_MD CH=PATH [CH=PATH ...]
        mans = dict(x.split('=', 1) for x in a[5:])
        print(json.dumps(sync(a[1], a[2], int(a[3]), a[4], mans), ensure_ascii=False, indent=1))
    else:
        print('usage: zotero.py sync REG_IN OUTDIR VERSION MASTER_MD CH=MANUSCRIPT ...')
        sys.exit(2)


def clean_items(reg_in, outdir):
    """Plain-text clean-up of items this project created (HTML entities/tags in text fields), then refresh
    zotero_csl in a new registry. Only fields that change are written; nothing is deleted."""
    import sources as srcmod
    reg = json.loads(Path(reg_in).read_text(encoding='utf-8'))
    web = Web()
    log = []
    for s in reg['sources']:
        key = (s.get('zotero') or {}).get('item_key')
        if not key:
            continue
        d = web.get('/items/%s' % key)['data']
        changes = {k: _plain(v) for k, v in d.items()
                   if isinstance(v, str) and k not in ('key', 'url', 'extra', 'dateAdded', 'dateModified') and _plain(v) != v}
        if changes:
            web.update_fields(key, changes)
            log.append({'id': s['id'], 'item_key': key, 'fields': sorted(changes)})
        s['csl'] = _plain(s['csl'])
        s['zotero_csl'] = web.get('/items/%s?format=csljson' % key)['items'][0]
    srcmod.write_registry(reg, outdir, [])
    Path(outdir, 'clean-log.json').write_text(json.dumps(log, ensure_ascii=False, indent=1), encoding='utf-8')
    return {'items_changed': len(log), 'log': log}
