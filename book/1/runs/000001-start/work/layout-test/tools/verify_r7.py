import sys, re, zipfile, pymupdf
sys.stdout.reconfigure(encoding="utf-8")
lt = sys.argv[1]; png = sys.argv[2]
results = []
def check(name, ok, detail=''):
    results.append((name, ok, detail)); print(('PASS ' if ok else 'FAIL ') + name + ('  | ' + detail if detail else ''))

def page_info(doc):
    out = []
    for i, p in enumerate(doc):
        t = p.get_text()
        links = [(p.get_textbox(L['from']).strip().replace('\n', ' '), L.get('page'), L.get('to'), L['from']) for L in p.get_links()]
        out.append((t, links))
    return out

for v in ('A', 'B', 'A-wordedit'):
    f = f'{lt}/layout-test-r7-{v}.pdf'
    d = pymupdf.open(f)
    info = page_info(d)
    alltext = ''.join(t for t, _ in info)
    check(f'{v}: no field errors in PDF text', 'Error' not in alltext and 'שגיאה' not in alltext)
    # footnote marks in note area restart per page: collect superscript-sized numbers at line starts in bottom zone
    per_page = {}
    for i, p in enumerate(d):
        nums = []
        for b in p.get_text('dict')['blocks']:
            for l in b.get('lines', []):
                for s in l['spans']:
                    if s['bbox'][1] > 480 and re.fullmatch(r'\d+', s['text'].strip()) and (s['flags'] & 1):
                        nums.append(int(s['text'].strip()))
        if nums: per_page[i + 1] = nums
    ok = all(sorted(n) == list(range(1, len(n) + 1)) for n in per_page.values())
    check(f'{v}: footnote numbers restart at 1 on every page', ok, str(per_page))
    # every internal link lands on a page and a non-top position
    bad = [(i + 1, t[:12]) for i, (_, links) in enumerate(info) for (t, pg, to, fr) in links if pg is None or pg < 0 or (to is not None and to.y < 5)]
    check(f'{v}: all links resolve to precise targets', not bad, str(bad[:5]))
    nlinks = sum(len(l) for _, l in info)
    toc = d.get_toc()
    check(f'{v}: PDF outline holds headings only (no internal IDs)', all(not t[1].startswith('_') for t in toc), f'{len(toc)} entries, {nlinks} links')

# chapter-level expectations on A
d = pymupdf.open(f'{lt}/layout-test-r7-A.pdf')
t7 = d[6].get_text()
check('A: chapter 2 restarts reference numbering ([1],[2],[3])', '[3]' in t7 and t7.count('Test Source') == 3, re.sub(r'\s+', ' ', t7[t7.find('מקורות'):])[:200])
check('A: figure numbering resets per chapter (איור 2.1)', '2.1' in t7)
dB = pymupdf.open(f'{lt}/layout-test-r7-B.pdf')
src_page = [p.get_text() for p in dB if 'Test Source Zero' in p.get_text()][0]
order = re.findall(r'\[(\d)\] Test Source (\w+)', src_page)
check('B: inserted earlier source becomes [1] and others shift', order[:4] == [('1', 'Zero'), ('2', 'One'), ('3', 'Two'), ('4', 'Three')], str(order))
# docx validity: Word-saved files open as zip and have document.xml
for v in ('A', 'B', 'A-wordedit'):
    z = zipfile.ZipFile(f'{lt}/layout-test-r7-{v}.docx')
    check(f'{v}.docx is a valid Office zip', z.testzip() is None and 'word/document.xml' in z.namelist())
for i in (1, 3, 6):
    d[i].get_pixmap(dpi=100).save(f'{png}/r7A-p{i + 1:02d}.png')
print('SUMMARY', sum(1 for r in results if r[1]), '/', len(results))

