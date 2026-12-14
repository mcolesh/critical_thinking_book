"""Isolated tests for /book version manager and Zotero commands.
Run: py -3 -m unittest discover -s .claude/skills/book/tests -v
Nothing here touches the real book/ folder or the Zotero library (no write credentials are used)."""
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

SKILL = Path(__file__).resolve().parents[1]
MASTER = SKILL.parents[2] / 'book instructions' / 'critical_thinking_book_master_final_v4.md'


CHAT = {'messages': [{'who': 'author', 'at': '2026-12-14T10:00', 'text': 'q'},
                     {'who': 'claude', 'at': '2026-12-14T10:01', 'text': 'a'}]}


def write_chat(run):
    (run / 'chat.json').write_text(json.dumps(CHAT), encoding='utf-8')


def tiny_docx(p):
    with zipfile.ZipFile(p, 'w') as z:
        z.writestr('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')
        z.writestr('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>')


class Book(unittest.TestCase):
    def setUp(self):
        self.root = Path(tempfile.mkdtemp(prefix='booktest-'))
        sk = self.root / '.claude' / 'skills' / 'book'
        sk.mkdir(parents=True)
        for f in ('versions.py', 'zotero.py', 'sources.py', 'chat.py'):
            shutil.copy(SKILL / f, sk / f)
        (self.root / 'CLAUDE.md').write_text('x', encoding='utf-8')
        bi = self.root / 'book instructions'
        bi.mkdir()
        shutil.copy(MASTER, bi / MASTER.name)
        tiny_docx(bi / 'חשיבה ביקורתית - תבנית ספר.docx')
        self.script = sk / 'versions.py'
        self.env = {k: v for k, v in os.environ.items() if not k.startswith('ZOTERO_')}
        self.env['PYTHONIOENCODING'] = 'utf-8'
        self.env['ZOTERO_NO_USER_ENV'] = '1'   # do not pick up the real user's stored Zotero credentials

    def tearDown(self):
        shutil.rmtree(self.root, ignore_errors=True)

    def run_v(self, *args, ok=True):
        p = subprocess.run([sys.executable, str(self.script)] + list(args), capture_output=True, env=self.env)
        out = p.stdout.decode('utf-8', 'replace')
        if ok:
            self.assertEqual(p.returncode, 0, out + p.stderr.decode('utf-8', 'replace'))
            return json.loads(out)
        self.assertNotEqual(p.returncode, 0)
        return out

    def start_and_finish(self, with_evidence=True):
        r = self.run_v('start')
        run = Path(r['write_only_here'])
        if with_evidence:
            (run / 'work' / 'agents').mkdir(parents=True)
            (run / 'work' / 'agents' / '01-evidence-ch01-prewrite.md').write_text('# map', encoding='utf-8')
        (run / 'state.md').write_text('state', encoding='utf-8')
        write_chat(run)
        self.run_v('finish', '--version', '1', '--run', r['new_run'])
        return r

    # --- existing commands keep working ---
    def test_existing_commands(self):
        self.assertEqual(self.run_v('versions')['versions'], [])
        r = self.start_and_finish(with_evidence=False)
        self.assertEqual(r['version'], 1)
        st = self.run_v('status', '-v', '1')
        self.assertEqual(st['completed'], [r['new_run']])
        self.assertFalse(st['needs_consultation'])
        self.assertIn('sources', st)
        self.run_v('write', '1', ok=False)                 # no version -> refused
        self.run_v('status', '-v', '9', ok=False)          # unknown version -> refused

    def test_empty_output_is_valid_and_non_docx_rejected(self):
        r = self.run_v('start')
        run = Path(r['write_only_here'])
        (run / 'state.md').write_text('s', encoding='utf-8')
        write_chat(run)
        (run / 'output' / 'report.pdf').write_bytes(b'%PDF')
        self.run_v('finish', '--version', '1', '--run', r['new_run'], ok=False)

    # --- per-run chat summary ---
    def test_finish_requires_chat_and_chat_is_not_protected_content(self):
        r = self.run_v('start')
        run = Path(r['write_only_here'])
        (run / 'state.md').write_text('s', encoding='utf-8')
        self.run_v('finish', '--version', '1', '--run', r['new_run'], ok=False)   # no chat summary yet
        (self.root / 'msgs').mkdir()
        msgs = self.root / 'msgs' / 'm.json'   # message files live outside the book
        msgs.write_text(json.dumps(CHAT['messages']), encoding='utf-8')
        chat = [sys.executable, str(self.script.parent / 'chat.py')]
        p = subprocess.run(chat + ['add', '-v', '1', '--run', r['new_run'], '--messages', str(msgs)], capture_output=True, env=self.env)
        self.assertEqual(p.returncode, 0, p.stderr.decode('utf-8', 'replace'))
        self.assertIn('dir="rtl"', (run / 'chat.html').read_text(encoding='utf-8'))
        self.run_v('finish', '--version', '1', '--run', r['new_run'])
        # appending to a closed run's chat later is not an author edit
        msgs.with_name('m2.json').write_text(json.dumps([{'who': 'author', 'at': '2026-12-14T11:00', 'text': 'more'}]), encoding='utf-8')
        subprocess.run(chat + ['add', '-v', '1', '--run', r['new_run'], '--messages', str(msgs.with_name('m2.json'))], check=True, env=self.env)
        self.assertFalse(self.run_v('status', '-v', '1')['needs_consultation'])
        bad = msgs.with_name('bad.json')
        bad.write_text(json.dumps([{'who': 'claude', 'at': '2026-12-14T12:00', 'text': 'mail me at a.b@example.com'}]), encoding='utf-8')
        p = subprocess.run(chat + ['add', '-v', '1', '--run', r['new_run'], '--messages', str(bad)], capture_output=True, env=self.env)
        self.assertNotEqual(p.returncode, 0)

    # --- zotero commands ---
    def test_migrate_is_idempotent(self):
        self.start_and_finish()
        m = self.run_v('zotero', 'migrate', '-v', '1')
        self.assertIn('zotero-migrate', m['new_run'])
        self.assertEqual(m['migration_todo'], ['runs/000001-start/work/agents/01-evidence-ch01-prewrite.md'])
        run = Path(m['write_only_here'])
        (run / 'work' / 'sources').mkdir(parents=True)
        reg = {'version': 1, 'covers': m['migration_todo'], 'sources': [
            {'id': 'a', 'status': 'Verified', 'csl': {'title': 'T', 'author': [{'family': 'X'}], 'issued': {'date-parts': [[2000]]}, 'DOI': '10.1/x'},
             'zotero': {'item_key': None}}], 'claims': []}
        (run / 'work' / 'sources' / 'sources.json').write_text(json.dumps(reg), encoding='utf-8')
        (run / 'state.md').write_text('s', encoding='utf-8')
        write_chat(run)
        self.run_v('finish', '--version', '1', '--run', m['new_run'])
        again = self.run_v('zotero', 'migrate', '-v', '1')
        self.assertTrue(again.get('nothing_to_do'))
        self.assertEqual(again['pending_sync'], ['a'])
        runs = sorted(p.name for p in (self.root / 'book' / '1' / 'runs').iterdir())
        self.assertEqual(len(runs), 2)                      # no duplicate run created

    def test_sync_without_write_access_opens_no_run(self):
        self.start_and_finish()
        s = self.run_v('zotero', 'sync', '-v', '1')
        self.assertTrue(s.get('nothing_to_do'))
        self.assertEqual(len(list((self.root / 'book' / '1' / 'runs').iterdir())), 1)

    def test_audit_detects_problems_read_only(self):
        sys.path.insert(0, str(self.script.parent))
        import importlib.util
        spec = importlib.util.spec_from_file_location('v', self.script)
        v = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(v)
        reg = {'sources': [
            {'id': 'a', 'status': 'Verified', 'csl': {'title': 'Same', 'author': [1], 'issued': 1, 'DOI': '10.1/x'}},
            {'id': 'b', 'status': 'Needs Review', 'cited': True, 'csl': {'title': 'same', 'author': [1], 'issued': 1, 'DOI': '10.1/X'}},
            {'id': 'c', 'status': 'Verified', 'csl': {'author': [1]}, 'zotero': {'item_key': 'ABCD1234'}}],
            'claims': [{'id': 'K1', 'sources': ['a', 'zz']}]}
        kinds = sorted({i['kind'] for i in v.audit(reg)})
        self.assertEqual(kinds, sorted(['claim_references_unknown_source', 'cited_but_not_verified', 'duplicate',
                                 'incomplete_zotero_mapping', 'missing_fields', 'possible_duplicate']))
        self.start_and_finish()
        before = sorted(p.name for p in (self.root / 'book' / '1' / 'runs').iterdir())
        self.run_v('zotero', 'audit', '-v', '1')
        self.assertEqual(before, sorted(p.name for p in (self.root / 'book' / '1' / 'runs').iterdir()))

    def test_check_takes_no_version(self):
        self.run_v('zotero', 'check', '-v', '1', ok=False)
        c = self.run_v('zotero', 'check')
        self.assertIn('word_plugin', c['zotero'])
        self.assertFalse(c['zotero']['web_api']['configured'])   # no credentials in test env

    def test_structure_from_master(self):
        sys.path.insert(0, str(self.script.parent))
        import zotero
        s = zotero.plan_structure(MASTER, 3)
        self.assertEqual(s['version'], 'גרסה 3')
        self.assertEqual([len(p['chapters']) for p in s['parts']], [9, 12, 7])
        self.assertEqual(zotero.chapter_collection_name(s, 22)[1], 'פרק 22 — ממידע לידע')

    def test_csl_to_zotero_keeps_identifiers(self):
        sys.path.insert(0, str(self.script.parent))
        import zotero
        it = zotero.csl_to_zotero({'id': 'k', 'type': 'book', 'title': 'B', 'ISBN': '978', 'author': [{'family': 'F', 'given': 'G'}],
                                   'issued': {'date-parts': [[2011]]}, 'publisher': 'P'})
        self.assertEqual((it['itemType'], it['ISBN'], it['date']), ('book', '978', '2011'))
        self.assertIn('book-source-id: k', it['extra'])


if __name__ == '__main__':
    unittest.main()
