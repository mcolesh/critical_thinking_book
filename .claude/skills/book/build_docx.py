"""Build chapter DOCX files and the cumulative partial book from book-markup sources (stdlib only).

usage:
  build_docx.py chapter TEMPLATE REGISTRY.json SRC.book.txt OUT.docx "title" [PREFIX.book.txt ...]
  build_docx.py book    TEMPLATE REGISTRY.json OUT.docx "title" SRC1.book.txt [SRC2 ...] --bib CH1.docx [CH2.docx ...]
  build_docx.py marks   IN.docx PAGES.json OUT.docx      footnote marks *, **, *** restarting on every page

Markup (one item per line):
  #H1 / #PS / #GROUP / #H2 / #EN / #H3 / #H4 text      headings (template styles by role)
  #FIG a|b|c   #CAP caption   #FIGSRC source line      figure as a flow diagram + caption
  #TASK label|title   @task text   @lines N            practice sheet (TaskTitle/TaskLabel/Task, writing lines)
  @take + "- point" lines                              "מה לקחת מהפרק" box (template one-cell frame with kite)
  @kp text  @check text                                bullet (KeyPointPlain) / rubric (Checklist)
  @sources                                             "מקורות ומראי מקום" for the current chapter
  #TABLE + "| a | b |" lines (first row = header)      data table (TableText)
  @pagebreak                                           page break
  plain line                                           paragraph (FirstPara after a heading)
Inline: **bold**, {{term|English|definition}} (Term + footnote), {{fn|text}} (footnote), [@id] or [@a; @b] (citations).
Reference system (author decision 14.12.2026):
  Citations are live Zotero fields (ADDIN ZOTERO_ITEM) in each chapter file, linked by URI to the item in the
  user's Zotero library, shown as superscript numbers in order of first citation (style
  critical-thinking-apa-numeric). "מקורות ומראי מקום" starts on a new page after the practice sheet and is a
  Zotero bibliography field (ADDIN ZOTERO_BIBL); Zotero fills both on Refresh (word_render.ps1 -Zotero).
  The cumulative book holds one Zotero-generated list per chapter, copied as text from the refreshed chapter
  files (--bib), because the Zotero plugin numbers a whole document and makes a single list.
  Footnotes (concepts and notes): native Word footnotes with custom marks *, **, *** counted per page; the
  marks command sets them from the page of each note reference, measured in Word after layout.
"""
import html
import json
import re
import sys
import zipfile
from xml.sax.saxutils import escape

HEB_RANGE = '֐-׿'
TOK = r"[A-Za-z0-9_\-./:+&’'#=*%]*[A-Za-z][A-Za-z0-9_\-./:+&’'#=*%]*"
LATIN_SEG = re.compile(TOK + r"(?:[^" + HEB_RANGE + r"\n]*?" + TOK + r")*")


CSL_STYLE = 'http://www.zotero.org/styles/critical-thinking-apa-numeric'
CSL_SCHEMA = 'https://github.com/citation-style-language/schema/raw/master/csl-citation.json'
BIB_PLACEHOLDER = '{Bibliography}'


def collapse(nums):
    """Superscript label as the numeric style renders it: 1,2 / 1–3 / 1,4–6."""
    nums, out, i = sorted(set(nums)), [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        out.append('%d–%d' % (nums[i], nums[j]) if j - i >= 2 else ','.join(str(n) for n in nums[i:j + 1]))
        i = j + 1
    return ','.join(out)


class Doc:
    def __init__(self, template, registry, mode='zotero', bibs=None):
        self.tz = zipfile.ZipFile(template)
        self.tdoc = self.tz.read('word/document.xml').decode('utf8')
        self.reg = {s['id']: s for s in json.load(open(registry, encoding='utf8'))['sources']}
        self.mode = mode            # 'zotero': live Zotero fields; 'static': Zotero output copied (cumulative book)
        self.bibs = bibs or []      # static mode: per-chapter bibliography paragraphs from refreshed chapter files
        self.ncit = 0
        self.bm = 1000
        self.fns = []
        self.rels = []
        self.docpr = 5000
        self.cited = set()
        self.chap = None
        self.kite = self._kite_drawing()

    # ---------- runs ----------
    def runs(self, text, rpr=''):
        out, pos = [], 0
        for m in LATIN_SEG.finditer(text):
            seg, end = m.group(0), m.end()
            while seg and seg[-1] in '.,:;-/' and not seg.endswith('al.'):
                seg, end = seg[:-1], end - 1
            m3 = re.match(r' \d+(?:\.\d+)+', text[end:])
            if m3:
                seg, end = seg + m3.group(0), end + len(m3.group(0))
            while True:
                if seg.count('(') > seg.count(')') and end < len(text) and text[end] == ')':
                    seg, end = seg + ')', end + 1
                    continue
                m2 = re.match(r'\s*\([^()' + HEB_RANGE + r']*\)', text[end:])
                if m2 and seg.count('(') == seg.count(')'):
                    seg, end = seg + m2.group(0), end + len(m2.group(0))
                    continue
                break
            if not seg:
                continue
            if m.start() > pos:
                out.append((text[pos:m.start()], True))
            out.append((seg, False))
            pos = end
        if pos < len(text):
            out.append((text[pos:], True))
        return ''.join('<w:r><w:rPr>%s%s</w:rPr><w:t xml:space="preserve">%s</w:t></w:r>' % (rpr, '<w:rtl/>' if r else '', escape(s))
                       for s, r in out if s)

    def bmk(self, name, inner):
        self.bm += 1
        return '<w:bookmarkStart w:id="%d" w:name="%s"/>%s<w:bookmarkEnd w:id="%d"/>' % (self.bm, name, inner, self.bm)

    @staticmethod
    def field(instr, result, rpr=''):
        r = '<w:r><w:rPr>%s</w:rPr>' % rpr
        return (r + '<w:fldChar w:fldCharType="begin"/></w:r>' + r + '<w:instrText xml:space="preserve"> %s </w:instrText></w:r>' % instr
                + r + '<w:fldChar w:fldCharType="separate"/></w:r>' + r + '<w:t>%s</w:t></w:r>' % result
                + r + '<w:fldChar w:fldCharType="end"/></w:r>')

    def footnote(self, label, english, definition):
        fid = len(self.fns) + 1
        head = ''
        if label:
            head = ('<w:hyperlink w:anchor="_fnref_%d" w:history="1">' % fid + self.runs(label, '<w:b/><w:bCs/>') + '</w:hyperlink>'
                    + (self.runs(' (%s)' % english) if english else '') + self.runs(' — '))
        # custom mark: '*' until `marks` sets *, **, ... from the page layout measured in Word
        body = ('<w:p><w:pPr><w:pStyle w:val="FootnoteText"/><w:bidi/></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>'
                '<w:t>*</w:t></w:r>' + self.runs(' ') + head + self.runs(definition) + '</w:p>')
        self.fns.append('<w:footnote w:id="%d">%s</w:footnote>' % (fid, body))
        ref = ('<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>'
               '<w:footnoteReference w:customMarkFollows="1" w:id="%d"/><w:t>*</w:t></w:r>' % fid)
        return self.bmk('_fnref_%d' % fid, ref)

    def cite(self, ids):
        """One citation (one or more sources) as a superscript number label."""
        ch = self.chap
        nums, items = [], []
        for sid in ids:
            if sid not in self.reg:
                raise KeyError('unknown source id ' + sid)
            self.cited.add(sid)
            ch['occ'][sid] = ch['occ'].get(sid, 0) + 1
            if sid not in ch['order']:
                ch['order'].append(sid)
            nums.append(ch['order'].index(sid) + 1)
            items.append(self.reg[sid])
        label = collapse(nums)
        sup = '<w:vertAlign w:val="superscript"/>'
        if self.mode == 'static':
            return self.ltr(label, sup)
        cits = []
        for s in items:
            z = s.get('zotero') or {}
            if not (z.get('uri') and s.get('zotero_csl')):
                raise ValueError('source %s is not in Zotero yet: run /book zotero sync first' % s['id'])
            cits.append({'id': s['zotero_csl']['id'], 'uris': [z['uri']], 'itemData': s['zotero_csl']})
        self.ncit += 1
        code = 'ADDIN ZOTERO_ITEM CSL_CITATION ' + json.dumps(
            {'citationID': 'ct%s%03d' % (ch['key'], self.ncit),
             'properties': {'formattedCitation': label, 'plainCitation': label, 'noteIndex': 0},
             'citationItems': cits, 'schema': CSL_SCHEMA}, ensure_ascii=False, separators=(',', ':'))
        return self.field(escape(code), escape(label), sup)

    def inline(self, text, base=''):
        xml = ''
        for part in re.split(r'(\*\*[^*]+\*\*|\{\{[^}]+\}\}|\[@[^\]]+\])', text):
            if not part:
                continue
            if part.startswith('**'):
                xml += self.runs(part[2:-2], base + '<w:b/><w:bCs/>')
            elif part.startswith('{{'):
                bits = part[2:-2].split('|')
                if bits[0] == 'fn':
                    xml += self.footnote(None, None, bits[1])
                else:
                    term, eng, dfn = bits
                    xml += ('<w:r><w:rPr><w:rStyle w:val="Term"/><w:rtl/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r>' % escape(term)
                            + self.footnote(term, eng, dfn))
            elif part.startswith('[@'):
                xml += self.cite([x.strip().lstrip('@') for x in part[1:-1].split(';')])
            else:
                xml += self.runs(part, base)
        return xml

    @staticmethod
    def para(style, inner, ppr=''):
        return '<w:p><w:pPr><w:pStyle w:val="%s"/>%s<w:bidi/></w:pPr>%s</w:p>' % (style, ppr, inner)

    # ---------- blocks ----------
    def _kite_drawing(self):
        d = self.tdoc
        i = d.find('TakeTitle')
        m = re.search(r'<w:drawing>.*?</w:drawing>', d[d.rfind('<w:tbl>', 0, i):d.find('</w:tbl>', i)], re.S)
        return m.group(0) if m else ''

    def take(self, points):
        self.docpr += 1
        kite = re.sub(r'(<wp:docPr id=")\d+', r'\g<1>%d' % self.docpr, self.kite)
        kite = re.sub(r'(<pic:cNvPr id=")\d+', r'\g<1>%d' % self.docpr, kite)
        b = '<w:tcBorders>' + ''.join('<w:%s w:val="single" w:color="3A4048" w:sz="8"/>' % s for s in ('top', 'left', 'bottom', 'right')) + '</w:tcBorders>'
        cell = (self.para('TakeTitle', ('<w:r>%s</w:r>' % kite if kite else '') + self.runs('מה לקחת מהפרק'))
                + ''.join(self.para('TakePoint', self.inline(p)) for p in points))
        return ('<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:type="dxa" w:w="6180"/><w:tblInd w:w="0" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="6180"/></w:tblGrid>'
                '<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="6180"/>%s'
                '<w:tcMar><w:top w:type="dxa" w:w="200"/><w:left w:type="dxa" w:w="220"/><w:bottom w:type="dxa" w:w="160"/><w:right w:type="dxa" w:w="220"/></w:tcMar>'
                '</w:tcPr>%s</w:tc></w:tr></w:tbl>' % (b, cell) + self.para('Normal', ''))

    def figure(self, cells):
        n = len(cells)
        arrow_w = 300
        w = (6180 - arrow_w * (n - 1)) // n
        grid, row = '', ''
        bd = '<w:tcBorders>' + ''.join('<w:%s w:val="single" w:color="2E5E6E" w:sz="8"/>' % s for s in ('top', 'left', 'bottom', 'right')) + '</w:tcBorders>'
        nob = '<w:tcBorders>' + ''.join('<w:%s w:val="nil"/>' % s for s in ('top', 'left', 'bottom', 'right')) + '</w:tcBorders>'
        for i, c in enumerate(cells):
            grid += '<w:gridCol w:w="%d"/>' % w
            row += ('<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="%d"/>%s<w:shd w:val="clear" w:color="auto" w:fill="F5F7F8"/><w:vAlign w:val="center"/></w:tcPr>%s</w:tc>'
                    % (w, bd, self.para('TableText', self.inline(c.strip()), '<w:keepNext/><w:jc w:val="center"/>')))
            if i < n - 1:
                grid += '<w:gridCol w:w="%d"/>' % arrow_w
                row += ('<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="%d"/>%s<w:vAlign w:val="center"/></w:tcPr>%s</w:tc>'
                        % (arrow_w, nob, self.para('TableText', self.runs('←', '<w:color w:val="2E5E6E"/><w:b/>'), '<w:keepNext/><w:jc w:val="center"/>')))
        return (self.para('FigureImage', '') + '<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:type="dxa" w:w="6180"/><w:tblLayout w:type="fixed"/></w:tblPr>'
                '<w:tblGrid>%s</w:tblGrid><w:tr><w:trPr><w:cantSplit/></w:trPr>%s</w:tr></w:tbl>' % (grid, row))

    def table(self, rows):
        ncol = max(len(r) for r in rows)
        weights = [max(8, max(len(r[c]) if c < len(r) else 0 for r in rows)) for c in range(ncol)]
        widths = [int(6180 * w / sum(weights)) for w in weights]
        b = '<w:tcBorders>' + ''.join('<w:%s w:val="single" w:color="C8CDD2" w:sz="4"/>' % x for x in ('top', 'left', 'bottom', 'right')) + '</w:tcBorders>'
        xml = ('<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:type="dxa" w:w="6180"/><w:tblLayout w:type="fixed"/>'
               '<w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>'
               + ''.join('<w:gridCol w:w="%d"/>' % w for w in widths) + '</w:tblGrid>')
        for ri, r in enumerate(rows):
            hdr = ri == 0
            xml += '<w:tr><w:trPr><w:cantSplit/>%s</w:trPr>' % ('<w:tblHeader/>' if hdr else '')
            for ci in range(ncol):
                c = r[ci] if ci < len(r) else ''
                shd = '<w:shd w:val="clear" w:color="auto" w:fill="2E5E6E"/>' if hdr else ''
                rpr = '<w:b/><w:bCs/><w:color w:val="FFFFFF"/>' if hdr else ''
                xml += ('<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="%d"/>%s%s</w:tcPr>%s</w:tc>'
                        % (widths[ci], b, shd, self.para('TableText', self.inline(c, rpr), '<w:keepNext/>' if ri < len(rows) - 1 else '')))
            xml += '</w:tr>'
        return xml + '</w:tbl>' + self.para('Normal', '')

    def write_lines(self, n):
        out = ''
        for i in range(n):
            out += self.para('Normal', '', ('<w:keepNext/>' if i < n - 1 else '') + '<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="9CA3AF"/></w:pBdr>'
                             '<w:spacing w:before="300" w:after="0"/><w:ind w:firstLine="0" w:right="%d"/>' % (i % 2))
        return out + self.para('Normal', '')

    def ext_link(self, url, text):
        rid = 'rIdExt%d' % (len(self.rels) + 1)
        self.rels.append('<Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="%s" TargetMode="External"/>'
                         % (rid, escape(url, {'"': '&quot;'})))
        return '<w:hyperlink r:id="%s" w:history="1">%s</w:hyperlink>' % (rid, self.ltr(text, '<w:rStyle w:val="Hyperlink"/>'))

    @staticmethod
    def ltr(text, rpr=''):
        return '<w:r><w:rPr>%s</w:rPr><w:t xml:space="preserve">%s</w:t></w:r>' % (rpr, escape(text))

    def sources(self):
        """'מקורות ומראי מקום' on a new page after the practice sheet: a Zotero bibliography field (chapter file)
        or the list Zotero produced for that chapter (cumulative book)."""
        ch = self.chap
        out = self.para('SourcesTitle', self.runs('מקורות ומראי מקום'), '<w:pageBreakBefore/>')
        if self.mode == 'static':
            idx = self.chapters.index(ch)
            if idx >= len(self.bibs):
                raise ValueError('no Zotero bibliography given for chapter %d (--bib)' % (idx + 1))
            return out + self.bibs[idx]
        code = 'ADDIN ZOTERO_BIBL {"uncited":[],"omitted":[],"custom":[]} CSL_BIBLIOGRAPHY'
        return out + '<w:p><w:pPr><w:pStyle w:val="Bibliography"/><w:bidi w:val="0"/></w:pPr>%s</w:p>' % self.field(
            escape(code), escape(BIB_PLACEHOLDER))

    # ---------- markup ----------
    def render(self, src):
        lines = open(src, encoding='utf8').read().splitlines()
        out, i, after_h = [], 0, True
        while i < len(lines):
            ln = lines[i].rstrip()
            i += 1
            if not ln.strip():
                continue
            tag, _, rest = ln.partition(' ')
            if tag == '#H2':
                self.chap = {'key': 'c%d' % (len(getattr(self, 'chapters', [])) + 1), 'order': [], 'occ': {}}
                self.chapters = getattr(self, 'chapters', []) + [self.chap]
                out.append(self.para('Heading2', self.runs(rest), '<w:jc w:val="right"/>'))
                after_h = True
            elif tag in ('#H1', '#H3', '#H4', '#PS', '#EN', '#GROUP'):
                style = {'#H1': 'Heading1', '#H3': 'Heading3', '#H4': 'Heading4', '#PS': 'PartSubtitle', '#EN': 'ChapterEn', '#GROUP': 'Heading4'}[tag]
                ppr = '<w:jc w:val="center"/>' if tag == '#GROUP' else ''
                if tag == '#EN':
                    out.append('<w:p><w:pPr><w:pStyle w:val="ChapterEn"/><w:bidi w:val="0"/></w:pPr>%s</w:p>' % self.runs(rest))
                else:
                    out.append(self.para(style, self.inline(rest), ppr))
                after_h = True
            elif tag == '#FIG':
                out.append(self.figure(rest.split('|')))
            elif tag in ('#CAP', '#FIGSRC'):
                ppr = '' if tag == '#CAP' else '<w:spacing w:before="0" w:after="240"/>'
                out.append(self.para('Caption', self.inline(rest, '' if tag == '#CAP' else '<w:sz w:val="16"/><w:szCs w:val="16"/>'), ppr))
                after_h = tag == '#FIGSRC'
            elif tag == '#TASK':
                label, title = rest.split('|')
                out.append(self.para('TaskTitle', '<w:r><w:rPr><w:rStyle w:val="TaskLabel"/><w:rtl/></w:rPr><w:t xml:space="preserve"> ✎ %s </w:t></w:r>' % escape(label)
                                     + self.runs('  ' + title), '<w:pageBreakBefore/>'))
            elif tag == '@task':
                nxt = lines[i].strip() if i < len(lines) else ''
                out.append(self.para('Task', self.inline(rest), '<w:keepNext/>' if nxt.startswith('@lines') else ''))
            elif tag == '@lines':
                out.append(self.write_lines(int(rest)))
            elif tag == '@kp':
                out.append(self.para('KeyPointPlain', self.inline(rest)))
            elif tag == '@check':
                out.append(self.para('Checklist', self.inline(rest)))
            elif tag == '@take':
                pts = []
                while i < len(lines) and lines[i].startswith('- '):
                    pts.append(lines[i][2:].strip())
                    i += 1
                out.append(self.take(pts))
            elif tag == '@pagebreak':
                out.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
            elif tag == '#TABLE':
                rows = []
                while i < len(lines) and lines[i].strip().startswith('|'):
                    rows.append([c.strip() for c in lines[i].strip().strip('|').split('|')])
                    i += 1
                out.append(self.table(rows))
            elif tag == '@sources':
                out.append(self.sources())
            else:
                out.append(self.para('FirstPara' if after_h else 'Normal', self.inline(ln.strip())))
                after_h = False
        return ''.join(out)

    # ---------- template slicing ----------
    def top_level(self):
        body = self.tdoc[self.tdoc.index('<w:body>') + 8:self.tdoc.rindex('</w:body>')]
        items, pos = [], 0
        rx = re.compile(r'<(w:p|w:tbl|w:sdt)(?=[ >])')
        while True:
            m = rx.search(body, pos)
            if not m:
                break
            name, depth, j = m.group(1), 0, m.start()
            tag = re.compile(r'<(/?)%s(?=[ >/])[^>]*?(/?)>' % name)
            for t in tag.finditer(body, m.start()):
                if t.group(1):
                    depth -= 1
                elif not t.group(2):
                    depth += 1
                if depth == 0:
                    j = t.end()
                    break
            items.append(body[m.start():j])
            pos = j
        return items

    def front_matter(self):
        """Cover, title page, dedication, TOC and the author's introduction, verbatim; work notes and placeholders dropped."""
        out, sections, dropped = [], 0, []
        for el in self.top_level():
            style = re.search(r'<w:pStyle w:val="([^"]+)"', el)
            style = style.group(1) if style else ''
            text = ''.join(re.findall(r'<w:t[^>]*>([^<]*)</w:t>', el))
            has_sect = '<w:sectPr' in el
            if style in ('AuthorNote', 'Colophon', 'ColophonGap') or (('[' in text) and not has_sect):
                if text.strip():
                    dropped.append(text.strip()[:60])
                continue
            out.append(el)
            if has_sect:
                sections += 1
                if sections == 3:
                    break
        front = ''.join(out)
        txt = load_author_texts().get('how_to_read')
        if txt:
            front = self._replace_section_paragraphs(front, txt['heading'], txt['paragraphs'])
        return front, dropped

    def _replace_section_paragraphs(self, xml, heading, paragraphs):
        """Replace the body paragraphs that follow a heading (up to the next heading or section break) with the author's text."""
        m = re.search(r'<w:p>(?:(?!</w:p>).)*?<w:t[^>]*>%s</w:t>.*?</w:p>' % re.escape(heading), xml, re.S)
        if not m:
            raise ValueError('author text anchor not found: ' + heading)
        rest = xml[m.end():]
        stop = re.search(r'<w:p>(?:(?!</w:p>).)*?(<w:sectPr|w:val="Heading)', rest, re.S)
        end = stop.start() if stop else len(rest)
        body = ''.join(self.para('FirstPara' if k == 0 else 'Normal', self.runs(t)) for k, t in enumerate(paragraphs))
        return xml[:m.end()] + body + rest[end:]

    def part_sect(self):
        sects = re.findall(r'<w:sectPr>.*?</w:sectPr>', self.tdoc, re.S)
        s = next(x for x in sects if '<w:titlePg/>' in x)
        return s

    # ---------- package ----------
    def save(self, body, out, title):
        fnpr = '<w:footnotePr><w:numFmt w:val="decimal"/><w:numRestart w:val="eachPage"/></w:footnotePr>'
        body = re.sub(r'<w:sectPr>', '<w:sectPr>' + fnpr, body)
        sect = self.part_sect().replace('<w:sectPr>', '<w:sectPr>' + fnpr, 1)
        head = self.tdoc[:self.tdoc.index('<w:body>') + 8]
        doc = head + body + sect + '</w:body></w:document>'
        st = load_author_style()
        if st.get('toc_levels'):
            doc = re.sub(r'(TOC \\h \\o &quot;)1-\d(&quot;)', r'\g<1>%s\g<2>' % st['toc_levels'], doc)
        for sid in st.get('style_colors', {}):   # direct run colours in such paragraphs would hide the style colour
            doc = re.sub(r'(<w:p><w:pPr><w:pStyle w:val="%s"/>.*?</w:p>)' % sid,
                         lambda m: re.sub(r'<w:color w:val="[0-9A-Fa-f]{6}"/>', '', m.group(1)), doc, flags=re.S)
        styles = self.tz.read('word/styles.xml').decode('utf8')
        f = st.get('hebrew_body_font')
        if f:
            styles = styles.replace('w:cs="%s"' % f['from'], 'w:cs="%s"' % f['to'])
        if st.get('toc_levels', '').endswith('3') and 'w:styleId="TOC3"' not in styles:
            m = re.search(r'<w:style [^>]*w:styleId="TOC2".*?</w:style>', styles, re.S)
            if m:
                t3 = m.group(0).replace('w:styleId="TOC2"', 'w:styleId="TOC3"').replace('w:val="toc 2"', 'w:val="toc 3"')
                t3 = re.sub(r'<w:ind w:left="\d+"', '<w:ind w:left="0" w:right="400"', t3).replace('w:val="21"', 'w:val="19"')
                styles = styles.replace(m.group(0), m.group(0) + t3)
        for sid, col in st.get('style_colors', {}).items():
            styles = re.sub(r'(<w:style [^>]*w:styleId="%s".*?<w:color w:val=")[0-9A-Fa-f]{6}(")' % sid, r'\g<1>%s\g<2>' % col, styles, count=1, flags=re.S)
        styles = bibliography_style(styles)
        tfn = self.tz.read('word/footnotes.xml').decode('utf8')
        seps = ''.join(re.findall(r'<w:footnote w:type="(?:separator|continuationSeparator)".*?</w:footnote>', tfn, re.S))
        seps = seps.replace('<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>', '')
        fn = tfn[:tfn.index('<w:footnote ')] + seps + ''.join(self.fns) + '</w:footnotes>'
        settings = self.tz.read('word/settings.xml').decode('utf8').replace('<w:updateFields/>', '')
        settings = settings.replace('<w:compat>', '<w:footnotePr><w:numFmt w:val="decimal"/><w:numRestart w:val="eachPage"/><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>'
                                    '<w:endnotePr><w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr><w:compat>', 1)
        hdr_rpr = '<w:rFonts w:ascii="Arial" w:cs="Arial" w:hAnsi="Arial"/><w:color w:val="6B7280"/><w:sz w:val="17"/><w:szCs w:val="17"/><w:rtl/>'
        with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as oz:
            for item in self.tz.infolist():
                n = item.filename
                data = self.tz.read(n)
                if n == 'word/document.xml':
                    data = doc.encode('utf8')
                elif n == 'word/footnotes.xml':
                    data = fn.encode('utf8')
                elif n == 'word/settings.xml':
                    data = settings.encode('utf8')
                elif n == 'word/styles.xml':
                    data = styles.encode('utf8')
                elif n == 'word/_rels/document.xml.rels':
                    data = data.decode('utf8').replace('</Relationships>', ''.join(self.rels) + '</Relationships>').encode('utf8')
                elif n == 'docProps/custom.xml' and self.mode == 'zotero':
                    data = zotero_prefs_xml(data.decode('utf8')).encode('utf8')
                elif n == 'docProps/core.xml':
                    data = re.sub(r'<dc:title>.*?</dc:title>', '<dc:title>%s</dc:title>' % escape(title), data.decode('utf8')).encode('utf8')
                elif re.fullmatch(r'word/header\d+\.xml', n):
                    x = data.decode('utf8')
                    m = re.search(r'<w:fldSimple w:instr=" STYLEREF 1 \\\* MERGEFORMAT ">.*?</w:fldSimple>', x, re.S)
                    if m:
                        x = x.replace(m.group(0), self.field('STYLEREF 1 \\* CHARFORMAT', ' ', hdr_rpr))
                    data = x.encode('utf8')
                oz.writestr(item, data)


def bibliography_style(styles):
    """Zotero writes its list in the 'Bibliography' style. Give it the look of the template's source-list style
    (SourceItem: left-to-right, small grey type, hanging indent) plus a tab after the number."""
    src = re.search(r'<w:style [^>]*w:styleId="SourceItem".*?</w:style>', styles, re.S)
    bib = re.search(r'<w:style [^>]*w:styleId="Bibliography".*?</w:style>', styles, re.S)
    if not src:
        return styles
    new = (src.group(0).replace('w:styleId="SourceItem"', 'w:styleId="Bibliography"')
           .replace('<w:name w:val="מקור"/>', '<w:name w:val="Bibliography"/>')
           .replace('<w:next w:val="SourceItem"/>', '<w:next w:val="Bibliography"/>')
           .replace('<w:contextualSpacing/>', '<w:tabs><w:tab w:val="left" w:pos="567"/></w:tabs>'))
    return styles.replace(bib.group(0), new) if bib else styles.replace('</w:styles>', new + '</w:styles>')


def zotero_prefs_xml(custom):
    """Zotero document preferences (style, Word fields) as ZOTERO_PREF_n custom properties, 255 chars each."""
    import random
    import string
    session = ''.join(random.choice(string.ascii_letters + string.digits) for _ in range(8))
    pref = ('<data data-version="3" zotero-version="7.0"><session id="%s"/><style id="%s" locale="en-US" '
            'hasBibliography="1" bibliographyStyleHasBeenSet="1"/><prefs><pref name="fieldType" value="Field"/>'
            '</prefs></data>' % (session, CSL_STYLE))
    chunks = [pref[i:i + 255] for i in range(0, len(pref), 255)]
    props = ''.join('<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="%d" name="ZOTERO_PREF_%d">'
                    '<vt:lpwstr>%s</vt:lpwstr></property>' % (i + 2, i + 1, escape(c)) for i, c in enumerate(chunks))
    custom = re.sub(r'<property [^>]*name="ZOTERO_PREF_\d+".*?</property>', '', custom, flags=re.S)
    if custom.rstrip().endswith('/>'):
        custom = re.sub(r'/>\s*$', '>' + props + '</Properties>', custom.rstrip())
    else:
        custom = custom.replace('</Properties>', props + '</Properties>')
    return custom


def extract_bibliography(docx):
    """Paragraphs of the refreshed Zotero bibliography of a chapter file, as plain (field-free) WordprocessingML."""
    x = zipfile.ZipFile(docx).read('word/document.xml').decode('utf8')
    paras = re.findall(r'<w:p[ >].*?</w:p>', x, re.S)
    start = next((i for i, p in enumerate(paras) if 'ZOTERO_BIBL' in p), None)
    if start is None:
        raise ValueError('no Zotero bibliography in ' + docx)
    out, depth = [], 0
    for p in paras[start:]:
        depth += p.count('w:fldCharType="begin"') - p.count('w:fldCharType="end"')
        q = re.sub(r'<w:r(?: [^>]*)?>(?:(?!</w:r>).)*?<w:fldChar [^>]*/></w:r>', '', p, flags=re.S)
        q = re.sub(r'<w:r(?: [^>]*)?>(?:(?!</w:r>).)*?<w:instrText[^>]*>.*?</w:instrText></w:r>', '', q, flags=re.S)
        q = re.sub(r'<w:bookmark(?:Start|End) [^>]*/>', '', q)
        if re.search(r'<w:t[^>]*>[^<]', q):
            out.append(q)
        if depth <= 0:
            break
    text = ''.join(re.findall(r'<w:t[^>]*>([^<]*)</w:t>', ''.join(out)))
    if not out or BIB_PLACEHOLDER in text:
        raise ValueError('Zotero bibliography not refreshed in ' + docx)
    return ''.join(out)


def set_marks(src, pages, out):
    """Footnote marks *, **, *** ... restarting on every page; pages[i] = page of the i-th note reference."""
    z = zipfile.ZipFile(src)
    doc = z.read('word/document.xml').decode('utf8')
    fns = z.read('word/footnotes.xml').decode('utf8')
    ids = re.findall(r'<w:footnoteReference [^>]*?w:id="(\d+)"', doc)
    if len(ids) != len(pages):
        raise ValueError('%d note references but %d page numbers' % (len(ids), len(pages)))
    marks, count, last = {}, 0, None
    for fid, pg in zip(ids, pages):
        count = count + 1 if pg == last else 1
        last = pg
        marks[fid] = '*' * count

    def ref(m):
        fid = re.search(r'w:id="(\d+)"', m.group(1)).group(1)
        return m.group(1) + m.group(2) + marks[fid] + m.group(3)
    doc, n1 = re.subn(r'(<w:footnoteReference [^>]*?w:id="\d+"[^>]*/>)((?:(?!</w:r>).)*?<w:t(?: [^>]*)?>)[^<]*(</w:t>)', ref, doc, flags=re.S)

    def note(m):
        body = re.sub(r'(<w:rStyle w:val="FootnoteReference"/>(?:(?!</w:r>).)*?<w:t(?: [^>]*)?>)[^<]*(</w:t>)',
                      lambda k: k.group(1) + marks[m.group(1)] + k.group(2), m.group(2), count=1, flags=re.S)
        return '<w:footnote w:id="%s"%s</w:footnote>' % (m.group(1), body)
    fns = re.sub(r'<w:footnote w:id="(\d+)"(.*?)</w:footnote>', lambda m: note(m) if m.group(1) in marks else m.group(0), fns, flags=re.S)
    unmarked = [f for f in marks if not re.search(r'<w:footnote w:id="%s"(?:(?!</w:footnote>).)*?<w:rStyle w:val="FootnoteReference"/>' % f, fns, re.S)]
    if unmarked:
        raise ValueError('footnotes without a mark run: %s' % unmarked[:5])
    if n1 != len(ids):
        raise ValueError('custom marks found for %d of %d references' % (n1, len(ids)))
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as oz:
        for item in z.infolist():
            data = z.read(item.filename)
            if item.filename == 'word/document.xml':
                data = doc.encode('utf8')
            elif item.filename == 'word/footnotes.xml':
                data = fns.encode('utf8')
            oz.writestr(item, data)
    return {'notes': len(ids), 'pages_with_notes': len(set(pages)), 'max_per_page': max([len(v) for v in marks.values()] or [0])}


def load_author_texts():
    import os
    p = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'author_texts.json')
    return json.load(open(p, encoding='utf8')) if os.path.isfile(p) else {}


def load_author_style():
    import os
    p = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'author_style.json')
    return json.load(open(p, encoding='utf8')) if os.path.isfile(p) else {}


def main(a):
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8')
    mode = a[0]
    if mode == 'chapter':
        tpl, reg, src, out, title = a[1:6]
        d = Doc(tpl, reg)
        prefix = ''.join(d.render(x) for x in a[6:])   # e.g. part heading, so STYLEREF 1 resolves
        d.save(prefix + d.render(src), out, title)
        print(json.dumps({'out': out, 'footnotes': len(d.fns), 'cited': sorted(d.cited),
                          'chapters': [{'key': c['key'], 'refs': len(c['order'])} for c in getattr(d, 'chapters', [])]}, ensure_ascii=False))
    elif mode == 'book':
        tpl, reg, out, title = a[1:5]
        rest = a[5:]
        srcs, bibdocs = (rest[:rest.index('--bib')], rest[rest.index('--bib') + 1:]) if '--bib' in rest else (rest, [])
        d = Doc(tpl, reg, mode='static', bibs=[extract_bibliography(b) for b in bibdocs])
        front, dropped = d.front_matter()
        body = front + ''.join(d.render(s) for s in srcs)
        d.save(body, out, title)
        print(json.dumps({'out': out, 'footnotes': len(d.fns), 'dropped_template_placeholders': dropped,
                          'cited': sorted(d.cited), 'bibliographies': len(bibdocs)}, ensure_ascii=False))
    elif mode == 'marks':
        src, pages, out = a[1:4]
        print(json.dumps(set_marks(src, json.load(open(pages, encoding='utf-8-sig')), out), ensure_ascii=False))
    else:
        print(__doc__)
        sys.exit(2)


if __name__ == '__main__':
    main(sys.argv[1:])
