import sys; sys.stdout.reconfigure(encoding="utf-8")
# Markdown (subset) -> DOCX using the book template's package (styles, numbering, theme, headers).
# Body is built from scratch; no template content is imported. Local fixes: footnote separator
# without stray footnoteRef; running header STYLEREF with CHARFORMAT.
# usage: md2docx.py TEMPLATE IN.md OUT.docx "Document title"
import zipfile, re
from xml.sax.saxutils import escape

TEMPLATE, IN, OUT, TITLE = sys.argv[1:5]
tz = zipfile.ZipFile(TEMPLATE)
tdoc = tz.read('word/document.xml').decode('utf8')
head = tdoc[:tdoc.index('<w:body>') + len('<w:body>')]
sects = re.findall(r'<w:sectPr>.*?</w:sectPr>', tdoc, re.S)
sect = next(s for s in sects if '<w:titlePg/>' in s)
sect = sect.replace('<w:sectPr>', '<w:sectPr><w:footnotePr><w:numFmt w:val="decimal"/><w:numRestart w:val="eachPage"/></w:footnotePr>', 1)
sect = re.sub(r'<w:pgNumType[^>]*/>', '<w:pgNumType w:start="1" w:fmt="decimal"/>', sect)

HEB = re.compile(r'[֐-׿]')
TOK = r"[A-Za-z0-9_\-./:+&’'#=*%]*[A-Za-z][A-Za-z0-9_\-./:+&’'#=*%]*"
LATIN_SEG = re.compile(TOK + r"(?:[^\u0590-\u05FF\n]*?" + TOK + r")*")

def runs(text, rpr=''):
    """split into Latin (LTR) segments and the rest (RTL) so Hebrew/Latin fonts stay correct"""
    out, pos = [], 0
    for m in LATIN_SEG.finditer(text):
        seg = m.group(0); end = m.end()
        while seg and seg[-1] in '.,:;-/' and not seg.endswith('al.'):  # sentence punctuation stays RTL
            seg = seg[:-1]; end -= 1
        # keep parenthesised Latin groups balanced: extend over a trailing "(...)" or a closing ")"
        while True:
            if seg.count('(') > seg.count(')') and end < len(text) and text[end] == ')':
                seg += ')'; end += 1; continue
            m2 = re.match(r'\s*\([^()\u0590-\u05FF]*\)', text[end:])
            if m2 and seg.count('(') == seg.count(')'):
                seg += m2.group(0); end += len(m2.group(0)); continue
            break
        if not seg: continue
        if m.start() > pos: out.append((text[pos:m.start()], True))
        out.append((seg, False)); pos = end
    if pos < len(text): out.append((text[pos:], True))
    xml = ''
    for seg, rtl in out:
        if not seg: continue
        xml += f'<w:r><w:rPr>{rpr}{"<w:rtl/>" if rtl else ""}</w:rPr><w:t xml:space="preserve">{escape(seg)}</w:t></w:r>'
    return xml

def inline(text, base=''):
    xml = ''
    for part in re.split(r'(\*\*[^*]+\*\*|`[^`]+`)', text):
        if not part: continue
        if part.startswith('**') and part.endswith('**'):
            xml += runs(part[2:-2], base + '<w:b/><w:bCs/>')
        elif part.startswith('`') and part.endswith('`'):
            xml += runs(part[1:-1], base)
        else:
            xml += runs(part, base)
    return xml

def para(style, inner, ppr=''):
    return f'<w:p><w:pPr><w:pStyle w:val="{style}"/>{ppr}<w:bidi/></w:pPr>{inner}</w:p>'

CELL_B = ('<w:tcBorders><w:top w:val="single" w:color="C8CDD2" w:sz="4"/><w:left w:val="single" w:color="C8CDD2" w:sz="4"/>'
          '<w:bottom w:val="single" w:color="C8CDD2" w:sz="4"/><w:right w:val="single" w:color="C8CDD2" w:sz="4"/></w:tcBorders>')
CELL_M = '<w:tcMar><w:top w:type="dxa" w:w="60"/><w:left w:type="dxa" w:w="90"/><w:bottom w:type="dxa" w:w="60"/><w:right w:type="dxa" w:w="90"/></w:tcMar>'
TOTAL = 6180

def table(rows):
    ncol = max(len(r) for r in rows)
    rows = [r + [''] * (ncol - len(r)) for r in rows]
    def longest_word(t): return max((len(w) for w in re.split(r'[\s/–—]+', re.sub(r'[*`]', '', t)) if w), default=1)
    mins = [max(520, min(1500, 180 + 95 * max(longest_word(r[i]) for r in rows))) for i in range(ncol)]
    if sum(mins) > TOTAL:
        extra = sum(mins) - TOTAL
        big = [m - 520 for m in mins]
        mins = [mins[i] - int(extra * big[i] / sum(big)) - 1 for i in range(ncol)]
    spare = TOTAL - sum(mins)
    weights = [max(1, sum(min(120, len(r[i])) for r in rows[1:]) or len(rows[0][i])) for i in range(ncol)]
    ws = sum(weights)
    widths = [mins[i] + int(spare * weights[i] / ws) for i in range(ncol)]
    widths[-1] += TOTAL - sum(widths)
    xml = ('<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:type="dxa" w:w="6180"/><w:tblLayout w:type="fixed"/>'
           '<w:tblBorders><w:top w:val="single" w:color="auto" w:sz="4"/><w:left w:val="single" w:color="auto" w:sz="4"/>'
           '<w:bottom w:val="single" w:color="auto" w:sz="4"/><w:right w:val="single" w:color="auto" w:sz="4"/>'
           '<w:insideH w:val="single" w:color="auto" w:sz="4"/><w:insideV w:val="single" w:color="auto" w:sz="4"/></w:tblBorders></w:tblPr><w:tblGrid>'
           + ''.join(f'<w:gridCol w:w="{w}"/>' for w in widths) + '</w:tblGrid>')
    for ri, r in enumerate(rows):
        hdr = ri == 0
        xml += f'<w:tr><w:trPr><w:cantSplit/>{"<w:tblHeader/>" if hdr else ""}</w:trPr>'
        for ci, c in enumerate(r):
            shd = '<w:shd w:fill="2E5E6E" w:color="auto" w:val="clear"/>' if hdr else ('<w:shd w:fill="F5F7F8" w:color="auto" w:val="clear"/>' if ri % 2 == 0 else '')
            base = '<w:color w:val="FFFFFF"/><w:b/><w:bCs/>' if hdr else ''
            cell_paras = ''.join(para('TableText', inline(seg.strip(), base)) for seg in re.split(r'<br\s*/?>', c)) or para('TableText', '')
            xml += f'<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="{widths[ci]}"/>{CELL_B}{shd}{CELL_M}</w:tcPr>{cell_paras}</w:tc>'
        xml += '</w:tr>'
    return xml + '</w:tbl>' + para('Normal', '')

lines = open(IN, encoding='utf8').read().splitlines()
body, i, after_heading = [], 0, True
while i < len(lines):
    ln = lines[i].rstrip()
    s = ln.strip()
    if not s or s == '---':
        i += 1; continue
    if s.startswith('|'):
        rows = []
        while i < len(lines) and lines[i].strip().startswith('|'):
            cells = [c.strip() for c in lines[i].strip().strip('|').split('|')]
            if not all(re.fullmatch(r':?-{2,}:?', c) for c in cells if c): rows.append(cells)
            i += 1
        body.append(table(rows)); after_heading = False; continue
    m = re.match(r'^(#{1,4})\s+(.*)$', s)
    if m:
        lvl = len(m.group(1))
        style = {1: 'Heading1', 2: 'Heading3', 3: 'Heading4', 4: 'Heading4'}[lvl]
        body.append(para(style, inline(m.group(2))))
        after_heading = True; i += 1; continue
    m = re.match(r'^(\s*)[-*]\s+(.*)$', ln)
    if m:
        depth = len(m.group(1)) // 2
        ppr = f'<w:ind w:left="{400 + 360 * depth}" w:hanging="260"/>' if depth else ''
        body.append(para('KeyPointPlain', inline(m.group(2)), ppr)); i += 1; after_heading = False; continue
    m = re.match(r'^(\s*)(\d+)[.)]\s+(.*)$', ln)
    if m:
        depth = len(m.group(1)) // 2
        body.append(para('Normal', runs(m.group(2) + '. ') + inline(m.group(3)),
                         f'<w:ind w:left="{400 + 360 * depth}" w:hanging="340" w:firstLine="0"/>'))
        i += 1; after_heading = False; continue
    if s.startswith('>'):
        body.append(para('Normal', inline(s.lstrip('> ').strip(), '<w:i/><w:iCs/>'), '<w:ind w:left="340" w:right="340" w:firstLine="0"/>'))
        i += 1; continue
    body.append(para('FirstPara' if after_heading else 'Normal', inline(s)))
    after_heading = False; i += 1

doc = head + ''.join(body) + sect + '</w:body></w:document>'

HDR_RPR = '<w:rFonts w:ascii="Arial" w:cs="Arial" w:hAnsi="Arial"/><w:color w:val="6B7280"/><w:sz w:val="17"/><w:szCs w:val="17"/><w:rtl/>'
def fld(instr, result, rpr):
    return (f'<w:r><w:rPr>{rpr}</w:rPr><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:rPr>{rpr}</w:rPr><w:instrText xml:space="preserve"> {instr} </w:instrText></w:r>'
            f'<w:r><w:rPr>{rpr}</w:rPr><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr>{rpr}</w:rPr><w:t>{result}</w:t></w:r><w:r><w:rPr>{rpr}</w:rPr><w:fldChar w:fldCharType="end"/></w:r>')
def fix_header(x):
    m = re.search(r'<w:fldSimple w:instr=" STYLEREF 1 \\\* MERGEFORMAT ">.*?</w:fldSimple>', x, re.S)
    return x.replace(m.group(0), fld('STYLEREF 1 \\* CHARFORMAT', ' ', HDR_RPR)) if m else x

tfn = tz.read('word/footnotes.xml').decode('utf8')
fn_head = tfn[:tfn.index('<w:footnote ')]
seps = ''.join(re.findall(r'<w:footnote w:type="(?:separator|continuationSeparator)".*?</w:footnote>', tfn, re.S))
seps = seps.replace('<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>', '')
fn = fn_head + seps + '</w:footnotes>'
settings = tz.read('word/settings.xml').decode('utf8').replace('<w:updateFields/>', '')
settings = settings.replace('<w:compat>', '<w:footnotePr><w:numFmt w:val="decimal"/><w:numRestart w:val="eachPage"/><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr><w:endnotePr><w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr><w:compat>', 1)

with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as oz:
    for item in tz.infolist():
        n = item.filename
        if n.startswith('word/media/'): continue  # no template images in reports
        data = tz.read(n)
        if n == 'word/document.xml': data = doc.encode('utf8')
        elif n == 'word/footnotes.xml': data = fn.encode('utf8')
        elif n == 'word/settings.xml': data = settings.encode('utf8')
        elif n == 'docProps/core.xml':
            data = re.sub(r'<dc:title>.*?</dc:title>', f'<dc:title>{escape(TITLE)}</dc:title>', data.decode('utf8')).encode('utf8')
        elif n == 'docProps/custom.xml':
            continue
        elif re.fullmatch(r'word/header\d+\.xml', n): data = fix_header(data.decode('utf8')).encode('utf8')
        elif n == 'word/_rels/document.xml.rels':
            x = data.decode('utf8')
            x = re.sub(r'<Relationship [^>]*Target="media/[^"]+"[^>]*/>', '', x)
            x = re.sub(r'<Relationship [^>]*Target="\.\./customXml[^"]*"[^>]*/>', '', x)
            data = x.encode('utf8')
        elif n == '[Content_Types].xml':
            data = re.sub(r'<Override [^>]*PartName="/docProps/custom.xml"[^>]*/>', '', data.decode('utf8')).encode('utf8')
        elif n == '_rels/.rels':
            data = re.sub(r'<Relationship [^>]*Target="docProps/custom.xml"[^>]*/>', '', data.decode('utf8')).encode('utf8')
        elif n.startswith('word/_rels/header') or n.startswith('word/_rels/footer'):
            x = data.decode('utf8'); x = re.sub(r'<Relationship [^>]*Target="media/[^"]+"[^>]*/>', '', x); data = x.encode('utf8')
        oz.writestr(item, data)
print('ok', OUT, 'paragraphs', len(body))
