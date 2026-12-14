"""Per-run chat log in WhatsApp style (author decision 14.12.2026).

Each run folder book/<V>/runs/<R>/ holds:
  chat.json  the data: a short summary of what the author asked and what Claude delivered in that run
             (not a transcript), as a list of messages.
  chat.html  generated from chat.json, opens in any browser, no external resources.

Both files are a log, not book content: versions.py leaves them out of the inventory, so they can be
added to a closed run when the conversation about that run continues. Never put keys, tokens, email
addresses or manuscript passages in them.

Usage (texts always come from a JSON file, never from the command line):
  chat.py add --version V --run R --messages FILE.json [--title "..."]
      FILE.json: [{"who": "author"|"claude", "at": "2026-12-14T14:48", "text": "...", "files": ["output/x.docx"]}]
      Appends the messages and re-renders every chat.html in version V (so prev/next links stay right).
  chat.py render --version V
  chat.py check --version V --run R      exit 0 only when the run has at least one author and one Claude message
Text markup: blank line = new paragraph, lines starting with "- " = bullets, **bold**, `code`.
Python 3.8+, standard library only.
"""
import argparse
import datetime
import html
import json
import re
import sys
import urllib.parse
from pathlib import Path

ROOT = Path(__file__).resolve().parents[3]
BOOK = ROOT / 'book'
RUN = re.compile(r'([0-9]{6,18})-([a-z-]+?)(?:-ch([0-9]+))?')
WHO = {'author': 'המחבר', 'claude': 'Claude – עורך'}
ACTION_HE = {'start': 'הכנת גרסה', 'continue': 'המשך', 'write': 'כתיבת פרק', 'review': 'ביקורת פרק',
             'verify': 'אימות פרק', 'build': 'הפקה', 'fork': 'שכפול גרסה',
             'zotero-migrate': 'Zotero: העברת מקורות', 'zotero-sync': 'Zotero: סנכרון'}
MONTHS = ['ינואר', 'פברואר', 'מרץ', 'אפריל', 'מאי', 'יוני', 'יולי', 'אוגוסט', 'ספטמבר', 'אוקטובר', 'נובמבר', 'דצמבר']
SECRET = re.compile(r'(api[_-]?key\s*[:=]\s*\S{8,}|[A-Za-z0-9]{24}(?![A-Za-z0-9])|[\w.+-]+@[\w-]+\.[\w.]+)', re.I)


def fail(msg):
    raise ValueError(msg)


def runs_of(v):
    d = BOOK / str(v) / 'runs'
    if not d.is_dir():
        fail('No runs in version %s' % v)
    return sorted((p for p in d.iterdir() if p.is_dir() and RUN.fullmatch(p.name)), key=lambda p: int(p.name.split('-')[0]))


def run_dir(v, r):
    if not RUN.fullmatch(r or ''):
        fail('Bad run name')
    p = BOOK / str(v) / 'runs' / r
    if not p.is_dir():
        fail('Unknown run: %s' % r)
    return p


def load(run):
    p = run / 'chat.json'
    if p.is_file():
        return json.loads(p.read_text(encoding='utf-8'))
    return {'messages': []}


def validate(msgs):
    if not isinstance(msgs, list) or not msgs:
        fail('messages must be a non-empty list')
    for m in msgs:
        if m.get('who') not in WHO:
            fail('who must be author or claude')
        if not isinstance(m.get('text'), str) or not m['text'].strip():
            fail('empty message text')
        datetime.datetime.fromisoformat(m.get('at', ''))
        if SECRET.search(m['text']):
            fail('Message looks like it contains a key or an email address. Remove it.')
        for f in m.get('files', []):
            if Path(f).is_absolute() or '..' in Path(f).parts:
                fail('files must be paths relative to the run folder')


# ---------- rendering ----------

def inline(s):
    s = html.escape(s, quote=False)
    s = re.sub(r'`([^`]+)`', r'<code>\1</code>', s)
    s = re.sub(r'\*\*(.+?)\*\*', r'<b>\1</b>', s)
    return s


def body(text):
    out, items = [], []
    def flush():
        if items:
            out.append('<ul>' + ''.join('<li>%s</li>' % i for i in items) + '</ul>')
            items.clear()
    para = []
    def flush_para():
        if para:
            out.append('<p>' + '<br>'.join(para) + '</p>')
            para.clear()
    for line in text.strip().split('\n'):
        st = line.strip()
        if st.startswith('- '):
            flush_para()
            items.append(inline(st[2:]))
        elif not st:
            flush_para(); flush()
        else:
            flush()
            para.append(inline(st))
    flush_para(); flush()
    return ''.join(out)


def he_date(d):
    return '%d ב%s %d' % (d.day, MONTHS[d.month - 1], d.year)


def label(run):
    m = RUN.fullmatch(run.name)
    act = ACTION_HE.get(m[2], m[2])
    return act + (' %s' % int(m[3]) if m[3] else '')


def href(rel):
    return urllib.parse.quote(rel.replace('\\', '/'))


CSS = """
*{box-sizing:border-box}
body{margin:0;font-family:"Segoe UI",Arial,"Noto Sans Hebrew",sans-serif;background:#d1d7db;color:#111b21}
.app{max-width:820px;margin:0 auto;min-height:100vh;display:flex;flex-direction:column;background:#efeae2;
 background-image:radial-gradient(rgba(0,0,0,.035) 1px,transparent 1px),radial-gradient(rgba(0,0,0,.025) 1px,transparent 1px);
 background-size:22px 22px,22px 22px;background-position:0 0,11px 11px;box-shadow:0 0 12px rgba(0,0,0,.15)}
header{position:sticky;top:0;z-index:2;background:#008069;color:#fff;display:flex;align-items:center;gap:12px;padding:10px 16px}
.avatar{width:42px;height:42px;border-radius:50%;background:#fff;color:#008069;display:flex;align-items:center;justify-content:center;font-weight:700;font-size:15px;flex:none}
header h1{font-size:16px;margin:0;font-weight:600}
header .sub{font-size:12.5px;opacity:.85;margin-top:2px}
header nav{margin-inline-start:auto;display:flex;gap:6px}
header nav a{color:#fff;text-decoration:none;font-size:12.5px;border:1px solid rgba(255,255,255,.55);border-radius:14px;padding:3px 10px;white-space:nowrap}
header nav a:hover{background:rgba(255,255,255,.15)}
header nav span{opacity:.35;font-size:12.5px;border:1px solid rgba(255,255,255,.3);border-radius:14px;padding:3px 10px}
main{flex:1;padding:14px 5% 28px}
.chip{display:table;margin:10px auto;background:#fff;color:#54656f;font-size:12.5px;padding:5px 12px;border-radius:8px;box-shadow:0 1px .5px rgba(11,20,26,.13)}
.note{background:#ffeecd;color:#54656f;max-width:85%;text-align:center}
.row{display:flex;margin:3px 0}
.row.in{justify-content:flex-start}
.row.out{justify-content:flex-end}
.bubble{position:relative;max-width:78%;padding:6px 9px 18px;border-radius:8px;font-size:14.5px;line-height:1.5;box-shadow:0 1px .5px rgba(11,20,26,.13)}
.in .bubble{background:#fff;border-top-right-radius:0}
.out .bubble{background:#d9fdd3;border-top-left-radius:0}
.in.first .bubble:before,.out.first .bubble:before{content:"";position:absolute;top:0;width:10px;height:13px}
.in.first .bubble:before{right:-8px;background:linear-gradient(to bottom left,#fff 50%,transparent 50%)}
.out.first .bubble:before{left:-8px;background:linear-gradient(to bottom right,#d9fdd3 50%,transparent 50%)}
.row:not(.first) .bubble{border-radius:8px}
.row.first{margin-top:10px}
.name{font-size:12.5px;font-weight:600;color:#008069;margin-bottom:2px}
.out .name{color:#1f7aec}
.bubble p{margin:0 0 6px}.bubble p:last-child{margin:0}
.bubble ul{margin:2px 0 6px;padding-inline-start:20px}
.bubble code{font-family:Consolas,monospace;font-size:12.5px;background:rgba(0,0,0,.06);padding:0 3px;border-radius:3px;direction:ltr;unicode-bidi:embed}
.time{position:absolute;bottom:3px;left:9px;font-size:11px;color:#667781;direction:ltr}
.out .time:after{content:" \\2713\\2713";color:#53bdeb;letter-spacing:-3px;margin-left:2px}
.files{margin-top:6px;display:flex;flex-direction:column;gap:4px}
.file{display:flex;align-items:center;gap:8px;background:rgba(0,0,0,.045);border-radius:6px;padding:6px 8px;text-decoration:none;color:#111b21;font-size:13px}
.file:hover{background:rgba(0,0,0,.08)}
.file .ic{width:30px;height:34px;border-radius:3px;background:#2b579a;color:#fff;font-size:10px;font-weight:700;display:flex;align-items:center;justify-content:center;flex:none}
.file .ic.md{background:#6b7c85}.file .ic.html{background:#e8710a}.file .ic.json{background:#5f6368}.file .ic.pdf{background:#d93025}
footer{font-size:12px;color:#667781;text-align:center;padding:10px}
footer a{color:#008069}
"""


def render(v):
    runs = runs_of(v)
    for i, run in enumerate(runs):
        data = load(run)
        msgs = sorted(data.get('messages', []), key=lambda m: m['at'])
        prev_ = runs[i - 1] if i else None
        next_ = runs[i + 1] if i + 1 < len(runs) else None
        def nav(r, text):
            if r is None:
                return '<span>%s</span>' % text
            ok = (r / 'chat.json').is_file()
            return '<a href="../%s/chat.html" title="%s">%s</a>' % (href(r.name), html.escape(r.name), text) if ok else '<span>%s</span>' % text
        title = data.get('title') or label(run)
        rows, last_day, last_who = [], None, None
        for m in msgs:
            t = datetime.datetime.fromisoformat(m['at'])
            if t.date() != last_day:
                rows.append('<div class="chip">%s</div>' % he_date(t))
                last_day, last_who = t.date(), None
            side = 'out' if m['who'] == 'author' else 'in'
            first = m['who'] != last_who
            last_who = m['who']
            files = ''
            if m.get('files'):
                fs = []
                for f in m['files']:
                    ext = Path(f).suffix.lower().lstrip('.')
                    tag = {'docx': 'W', 'md': 'MD', 'html': 'HTML', 'json': '{ }', 'pdf': 'PDF'}.get(ext, ext.upper()[:4])
                    cls = ext if ext in ('md', 'html', 'json', 'pdf') else ''
                    fs.append('<a class="file" href="%s"><span class="ic %s">%s</span><span>%s</span></a>'
                              % (href(f), cls, html.escape(tag), html.escape(Path(f).stem if ext == 'docx' else Path(f).name)))
                files = '<div class="files">%s</div>' % ''.join(fs)
            rows.append('<div class="row %s%s"><div class="bubble">%s%s%s<span class="time">%s</span></div></div>' % (
                side, ' first' if first else '',
                '<div class="name">%s</div>' % WHO[m['who']] if first else '',
                body(m['text']), files, t.strftime('%H:%M')))
        if not msgs:
            rows.append('<div class="chip note">עדיין אין סיכום התכתבות לריצה זו.</div>')
        page = """<!DOCTYPE html>
<html lang="he" dir="rtl"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>%(t)s · ריצה %(r)s</title><style>%(css)s</style></head>
<body><div class="app">
<header><div class="avatar">CT</div><div><h1>%(t)s</h1><div class="sub">גרסה %(v)s · ריצה <bdi dir="ltr">%(r)s</bdi></div></div>
<nav>%(prev)s%(next)s</nav></header>
<main>
<div class="chip note">סיכום קצר של מה שביקשת ומה שסופק בריצה זו. זה לא תמליל מלא. הפרטים המלאים נמצאים ב־<a href="state.md">state.md</a>.</div>
%(rows)s
</main>
<footer>גרסה %(v)s · <a href="state.md">state.md</a> · <a href="output/">output</a> · <a href="work/">work</a></footer>
</div></body></html>
""" % dict(t=html.escape(title), r=html.escape(run.name), v=v, css=CSS, rows='\n'.join(rows),
           prev=nav(prev_, '→ הריצה הקודמת'), next=nav(next_, 'הריצה הבאה ←'))
        if msgs or (run / 'chat.html').is_file():
            (run / 'chat.html').write_text(page, encoding='utf-8')


def check(v, r):
    msgs = load(run_dir(v, r)).get('messages', [])
    who = {m.get('who') for m in msgs}
    if not {'author', 'claude'} <= who:
        fail('chat.json needs at least one author message and one Claude message (summary of this run)')
    return dict(run=r, messages=len(msgs))


def main():
    ap = argparse.ArgumentParser(allow_abbrev=False)
    ap.add_argument('cmd', choices=('add', 'render', 'check'))
    ap.add_argument('--version', '-v', type=int, required=True)
    ap.add_argument('--run')
    ap.add_argument('--messages')
    ap.add_argument('--title')
    a = ap.parse_args()
    if a.cmd == 'render':
        render(a.version)
        return dict(rendered=a.version)
    if a.cmd == 'check':
        return check(a.version, a.run)
    run = run_dir(a.version, a.run)
    new = json.loads(Path(a.messages).read_text(encoding='utf-8'))
    validate(new)
    data = load(run)
    data.update(version=a.version, run=run.name)
    if a.title:
        data['title'] = a.title
    seen = {(m['who'], m['at'], m['text']) for m in data['messages']}
    added = [m for m in new if (m['who'], m['at'], m['text']) not in seen]
    data['messages'] = sorted(data['messages'] + added, key=lambda m: m['at'])
    (run / 'chat.json').write_text(json.dumps(data, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    render(a.version)
    return dict(run=run.name, added=len(added), total=len(data['messages']), html=str(run / 'chat.html'))


if __name__ == '__main__':
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8')
    try:
        print(json.dumps(main(), ensure_ascii=False, indent=2))
    except (ValueError, OSError, json.JSONDecodeError) as e:
        print('STOP: ' + str(e), file=sys.stderr)
        sys.exit(2)
