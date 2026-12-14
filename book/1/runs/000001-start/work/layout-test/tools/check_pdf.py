import sys, re, pymupdf
sys.stdout.reconfigure(encoding="utf-8")
pdf = sys.argv[1]
pngdir = sys.argv[2] if len(sys.argv) > 2 else None
doc = pymupdf.open(pdf)
print('PDF', pdf.split('\\')[-1], 'pages', doc.page_count)
names = doc.resolve_names() if hasattr(doc, 'resolve_names') else {}
print('named destinations:', len(names))
for pno, page in enumerate(doc):
    d = page.get_text('dict')
    sups, brackets = [], []
    for b in d['blocks']:
        for l in b.get('lines', []):
            for s in l['spans']:
                t = s['text'].strip()
                if s['flags'] & 1 and re.fullmatch(r'\d+', t):
                    sups.append((t, round(s['bbox'][1])))
    txt = page.get_text()
    brackets = re.findall(r'\[\d+\]', txt)
    links = page.get_links()
    lk = []
    for L in links:
        tgt = L.get('page', None)
        txtl = page.get_textbox(L['from']).strip().replace('\n', ' ')
        kind = {1: 'GOTO', 2: 'URI', 4: 'NAMED', 5: 'GOTOR'}.get(L['kind'], L['kind'])
        lk.append(f"{kind}:{txtl!r}->p{(tgt + 1) if isinstance(tgt, int) and tgt >= 0 else L.get('nameddest') or L.get('uri')}")
    head = txt.strip().split('\n')[:2]
    print(f'--- page {pno + 1}: header={head}')
    print('   superscripts (num,y):', sups)
    print('   brackets in text:', brackets)
    print('   links:', lk)
    if pngdir:
        page.get_pixmap(dpi=80).save(f'{pngdir}/p{pno + 1:02d}.png')
toc = doc.get_toc()
print('outline bookmarks:', toc[:20])
