import sys; sys.stdout.reconfigure(encoding="utf-8")
# Layout test generator — TEST CONTENT ONLY, never part of the book.
# Builds a DOCX from the template package (styles/settings/headers kept, body and
# footnotes replaced) to test v4's two independent reference systems.
# usage: python make_layout_test.py TEMPLATE OUT.docx VARIANT(A|B)
import sys, zipfile, re
from xml.sax.saxutils import escape

TEMPLATE, OUT, VARIANT = sys.argv[1], sys.argv[2], sys.argv[3]
tz = zipfile.ZipFile(TEMPLATE)
tdoc = tz.read('word/document.xml').decode('utf8')

head = tdoc[:tdoc.index('<w:body>') + len('<w:body>')]
# reuse the section properties of the template's Part A section (titlePg + part/page headers)
sects = re.findall(r'<w:sectPr>.*?</w:sectPr>', tdoc, re.S)
part_sect = next(s for s in sects if '<w:titlePg/>' in s)
FNPR = '<w:footnotePr><w:numFmt w:val="decimal"/><w:numRestart w:val="eachPage"/></w:footnotePr>'
part_sect = part_sect.replace('<w:sectPr>', '<w:sectPr>' + FNPR, 1)
part_sect = re.sub(r'<w:pgNumType[^>]*/>', '<w:pgNumType w:start="1" w:fmt="decimal"/>', part_sect)

bm_id = [100]
def bm(name, inner):
    bm_id[0] += 1
    i = bm_id[0]
    return f'<w:bookmarkStart w:id="{i}" w:name="{name}"/>{inner}<w:bookmarkEnd w:id="{i}"/>'

def run(text, rpr=''):
    return f'<w:r><w:rPr>{rpr}<w:rtl/></w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'
def run_ltr(text, rpr=''):
    return f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'
def field(instr, result, rpr=''):
    return (f'<w:r><w:rPr>{rpr}</w:rPr><w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r><w:rPr>{rpr}</w:rPr><w:instrText xml:space="preserve"> {instr} </w:instrText></w:r>'
            f'<w:r><w:rPr>{rpr}</w:rPr><w:fldChar w:fldCharType="separate"/></w:r>'
            f'<w:r><w:rPr>{rpr}</w:rPr><w:t>{result}</w:t></w:r>'
            f'<w:r><w:rPr>{rpr}</w:rPr><w:fldChar w:fldCharType="end"/></w:r>')

HDR_RPR = '<w:rFonts w:ascii="Arial" w:cs="Arial" w:hAnsi="Arial"/><w:color w:val="6B7280"/><w:sz w:val="17"/><w:szCs w:val="17"/><w:rtl/>'
def fix_header(x):
    m = re.search(r'<w:fldSimple w:instr=" STYLEREF 1 \\\* MERGEFORMAT ">.*?</w:fldSimple>', x, re.S)
    if not m: return x
    return x.replace(m.group(0), field('STYLEREF 1 \\* CHARFORMAT', 'כותרת החלק', HDR_RPR))

def para(style, inner, extra_ppr=''):
    return f'<w:p><w:pPr><w:pStyle w:val="{style}"/>{extra_ppr}</w:pPr>{inner}</w:p>'

# ---------- footnotes ----------
footnotes = []  # (id, xml)
def footnote(term_text, definition, extra=''):
    fid = len(footnotes) + 1
    body = (f'<w:p><w:pPr><w:pStyle w:val="FootnoteText"/><w:bidi/></w:pPr>'
            f'<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>'
            + run(' ') + f'<w:hyperlink w:anchor="_fnref_{fid}" w:history="1">' + run(term_text, '<w:b/><w:bCs/>') + '</w:hyperlink>' + run(' — ' + definition) + extra + '</w:p>')
    footnotes.append(f'<w:footnote w:id="{fid}">{body}</w:footnote>')
    return bm(f'_fnref_{fid}', f'<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="{fid}"/></w:r>')

def term(text, definition, extra=''):
    # bold term (Term style) + footnote mark right after it
    return f'<w:r><w:rPr><w:rStyle w:val="Term"/><w:rtl/></w:rPr><w:t xml:space="preserve">{escape(text)}</w:t></w:r>' + footnote(text, definition, extra)

# ---------- references ----------
class Chapter:
    def __init__(self, key):
        self.key = key; self.order = []; self.occ = {}
    def cite(self, sid):
        self.occ[sid] = self.occ.get(sid, 0) + 1
        k = self.occ[sid]
        num_bm = f'_num_{self.key}_{sid}'
        target = f'_src_{self.key}_{sid}'
        if k == 1:
            self.order.append(sid)
            n = len(self.order)
            numxml = bm(num_bm, field('SEQ Ref \\s 2 \\* ARABIC', str(n)))
        else:
            n = self.order.index(sid) + 1
            numxml = field(f'REF {num_bm} \\* CHARFORMAT', str(n))
        inner = (f'<w:hyperlink w:anchor="{target}" w:history="1">'
                 + run('[') + numxml + run(']') + '</w:hyperlink>')
        return bm(f'_occ_{self.key}_{sid}_{k}', inner)
    def cite_in_note(self, sid):
        """First citation that occurs inside a footnote: the counting SEQ lives as a hidden
        anchor in the body (at the footnote mark); the note shows a REF to it."""
        self.occ[sid] = self.occ.get(sid, 0) + 1
        k = self.occ[sid]
        num_bm = f'_num_{self.key}_{sid}'
        target = f'_src_{self.key}_{sid}'
        assert k == 1
        self.order.append(sid)
        n = len(self.order)
        anchor = bm(num_bm, field('SEQ Ref \\s 2 \\* ARABIC', str(n), '<w:vanish/>'))
        inner = (f'<w:hyperlink w:anchor="{target}" w:history="1">'
                 + run('[') + field(f'REF {num_bm} \\* CHARFORMAT', str(n)) + run(']') + '</w:hyperlink>')
        return anchor, bm(f'_occ_{self.key}_{sid}_{k}', inner)
    def sources(self, catalog):
        out = []
        for sid in self.order:
            n = self.order.index(sid) + 1
            back = ''
            for k in range(1, self.occ[sid] + 1):
                back += (f'<w:hyperlink w:anchor="_occ_{self.key}_{sid}_{k}" w:history="1">'
                         + run_ltr(f'↩{k}', '<w:rStyle w:val="Hyperlink"/>') + '</w:hyperlink>' + run_ltr(' '))
            inner = bm(f'_src_{self.key}_{sid}',
                       run_ltr('[') + field(f'REF _num_{self.key}_{sid} \\* CHARFORMAT', str(n)) + run_ltr('] ')
                       + run_ltr(catalog[sid] + ' ') + back)
            out.append(para('SourceItem', inner))
        return ''.join(out)

CATALOG = {
    'S0': 'Test Source Zero (2001). Dummy reference inserted in variant B only. Layout test — not a real work.',
    'S1': 'Test Source One (2002). Dummy reference for layout testing — not a real work.',
    'S2': 'Test Source Two (2003). Dummy reference for layout testing — not a real work.',
    'S3': 'Test Source Three (2004). Dummy reference for layout testing — not a real work.',
}

FILL = ('זהו טקסט בדיקה בלבד שנועד למלא את העמוד ולבחון את שבירת השורות, את היישור לשני הצדדים ואת '
        'המעבר בין עמודים. המשפטים כאן אינם חלק מהספר ואין להם משמעות תוכנית. נבדק גם שילוב של מספרים '
        'כמו 2026 ו־11 ₪ ושל מילים באנגלית כמו Bounded Rationality בתוך שורה עברית. ')

def filler(n, label):
    return para('Normal', run(f'{label}: ' + FILL * n))

body = []
body.append(para('Heading1', run('חלק בדיקה — חשיבה ביקורתית בעידן המידע והבינה המלאכותית')))
body.append(para('PartSubtitle', run('תוכן בדיקה בלבד. אינו חלק מכתב היד ואין להכניסו לספר.')))
body.append(para('FirstPara', run('מסמך זה בודק שתי מערכות הפניה עצמאיות: הערות שוליים עיליות המתאפסות בכל עמוד, '
                                  'ומראי מקום בסוגריים מרובעים המתאפסים בכל פרק ומקושרים לרשימת המקורות ובחזרה.')))

# ---------------- chapter A ----------------
A = Chapter('c1')
body.append(para('Heading2', run('פרק בדיקה 1: מחשיבה אינטואיטיבית לחשיבה ביקורתית — כותרת ארוכה לבדיקת שבירה')))
body.append(para('ChapterEn', run_ltr('Layout Test Chapter A')))
body.append(para('Heading3', run('תת־פרק בדיקה 1.1')))
if VARIANT == 'B':
    body.append(para('FirstPara', run('פסקה שנוספה בגרסה B כדי להזיז את העימוד ולהוסיף מקור חדש לפני כל האחרים ')
                     + A.cite('S0') + run('. ') + term('מונח נוסף', 'הערת שוליים שנוספה בגרסה B כדי לבדוק מספור מחדש.') + run(' ' + FILL * 4)))
    body.append(filler(3, 'פסקת הזזה B'))
body.append(para('FirstPara' if VARIANT == 'A' else 'Normal',
                 run('פסקת פתיחה עם ') + term('מונח בדיקה ראשון', 'הגדרת בדיקה קצרה בהערת שוליים, בגופן קטן מתחת לקו מפריד.')
                 + run(' ומקור ראשון ') + A.cite('S1') + run('. ') + run(FILL)))
body.append(para('Normal', run('המשך עם ') + term('מונח בדיקה שני', 'הערה שנייה באותו עמוד, אמורה לקבל את הספרה 2.')
                 + run(' ועם מקור שני ') + A.cite('S2') + run('. ') + run(FILL * 2)))
body.append(para('Normal', run('פסקה שלישית עם ') + term('מונח בדיקה שלישי', 'הערה שלישית; אם היא נופלת לעמוד הבא היא צריכה להתחיל מ־1.')
                 + run(' ' + FILL * 3)))
body.append(para('Normal', run('בדיקת מקף עברי: עבודה עם ה־AI, שמירה ב־Document Preferences, שימוש ב־ChatGPT ובכלי ה־API. הפניה אחרי מילה באנגלית: Bounded Rationality ') + A.cite('S3') + run(' ואחרי מספר 2026 ') + A.cite('S1') + run('. ') + run(FILL)))
body.append(filler(3, 'פסקת מילוי'))
body.append(para('Normal', run('פסקה בעמוד הבא עם ') + term('מונח בדיקה רביעי', 'אמורה להתחיל מספור חדש בעמוד זה.')
                 + run(' והפניה חוזרת למקור הראשון ') + A.cite('S1') + run(', שאמורה לשמור על אותו מספר. ') + run(FILL * 2)))
body.append(para('Caption', run('איור ') + run_ltr('1.') + field('SEQ Figure \\s 2 \\* ARABIC', '1')
                 + run(' — כיתוב בדיקה לאיור (ללא תמונה). מקור: תרשים בדיקה.')))
body.append(para('Heading3', run('תת־פרק בדיקה 1.2')))
body.append(para('FirstPara', run('תת־פרק שני: מקור שלישי ') + A.cite('S3') + run(' ועוד הפניה חוזרת למקור השני ')
                 + A.cite('S2') + run('. ') + term('מונח בדיקה חמישי', 'הערה בתת־פרק השני, עם הפניה חוזרת מתוך ההערה ', A.cite('S2') + run('.')) + run(' ' + FILL * 3)))
body.append(filler(3, 'פסקת מילוי'))
body.append(para('TakeTitle', run('מה לקחת מהפרק')))
body.append(para('TakePoint', run('נקודת בדיקה ראשונה.')))
body.append(para('TakePoint', run('נקודת בדיקה שנייה.')))
body.append(para('Heading3', run('מתי כדאי להשתמש בכלי?')))
body.append(para('FirstPara', run('בדיקת מיקום מקטע מצבי השימוש לפני דף התרגול.')))
body.append(para('TaskTitle', run(' ✎ דף תרגול   בדיקת עימוד')))
body.append(para('Task', run('שאלת בדיקה 1: ______________________________')))
body.append(para('Task', run('שאלת בדיקה 2: ______________________________')))
for _i in range(3, 19):
    body.append(para('Task', run(f'שאלת בדיקה {_i}: ' + 'שורת הנחיה ארוכה לבדיקת חציית עמוד בקבוצת משימות. ' * 2)))
body.append(para('SourcesTitle', run('מקורות ומראי מקום')))
body.append(A.sources(CATALOG))

# ---------------- chapter B ----------------
B = Chapter('c2')
body.append(para('Heading2', run('פרק בדיקה 2: איפוס בפרק חדש')))
body.append(para('ChapterEn', run_ltr('Layout Test Chapter B')))
body.append(para('Heading3', run('תת־פרק בדיקה 2.1')))
_b1 = run('בפרק החדש המקור השני מופיע ראשון ') + B.cite('S2') + run(' ולכן אמור לקבל [1]; המקור הראשון ') + B.cite('S1') + run(' אמור לקבל [2]. ')
_anc, _fnc = B.cite_in_note('S3')
body.append(para('FirstPara', _b1 + _anc + term('מונח בפרק ב', 'הערת שוליים בפרק השני; מתחילה מ־1 בעמוד חדש. מקור חדש מתוך ההערה ', _fnc + run(' (צפוי [3]).'))
                 + run(' הפניה חוזרת למקור השני ') + B.cite('S2') + run('. ') + run(FILL * 2)))
body.append(para('Caption', run('איור ') + run_ltr('2.') + field('SEQ Figure \\s 2 \\* ARABIC', '1')
                 + run(' — כיתוב בדיקה; המונה אמור להתאפס לפרק השני.')))
body.append(para('SourcesTitle', run('מקורות ומראי מקום')))
body.append(B.sources(CATALOG))

doc = head + ''.join(body) + part_sect + '</w:body></w:document>'

tfn = tz.read('word/footnotes.xml').decode('utf8')
fn_head = tfn[:tfn.index('<w:footnote ')]
seps = ''.join(re.findall(r'<w:footnote w:type="(?:separator|continuationSeparator)".*?</w:footnote>', tfn, re.S))
seps = seps.replace('<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>', '')
fn = fn_head + seps + ''.join(footnotes) + '</w:footnotes>'

settings = tz.read('word/settings.xml').decode('utf8')
settings = settings.replace('<w:compat>',
    '<w:footnotePr><w:numFmt w:val="decimal"/><w:numRestart w:val="eachPage"/><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>'
    '<w:endnotePr><w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr><w:compat>', 1)

with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as oz:
    for item in tz.infolist():
        if item.filename == 'word/document.xml': data = doc.encode('utf8')
        elif item.filename == 'word/footnotes.xml': data = fn.encode('utf8')
        elif item.filename == 'word/settings.xml': data = settings.encode('utf8')
        elif item.filename in ('docProps/core.xml',):
            data = re.sub(r'<dc:title>.*?</dc:title>', '<dc:title>Layout test (not book content)</dc:title>', tz.read(item.filename).decode('utf8')).encode('utf8')
        elif re.fullmatch(r'word/header\d+\.xml', item.filename): data = fix_header(tz.read(item.filename).decode('utf8')).encode('utf8')
        else: data = tz.read(item.filename)
        oz.writestr(item, data)
print('ok', OUT, 'footnotes', len(footnotes), 'chapA order', A.order, 'chapB order', B.order)
