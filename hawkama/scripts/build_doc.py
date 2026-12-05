"""حوكمة — يبني مستندًا عربيًا رسميًا (محضر اجتماع، تقرير تدقيق، جدول أعمال، دعوة) كملف Word على كليشة الجهة.

الاستخدام:
    python3 -I build_doc.py spec.json [--config path/to/config.json]

spec.json:
{
  "output": "/path/محضر اجتماع لجنة المراجعة ٠١-٢٠٢٦.docx",
  "title": "محضر الاجتماع (٠١-٢٠٢٦) للجنة المراجعة",
  "subtitle": "اختياري",
  "blocks": [ ... ]
}

أنواع الكتل (blocks):
  {"type": "meta", "rows": [["اليوم والتاريخ", "الأحد ٠٨/١١/٢٠٢٦م"], ["المكان", "..."]]}
        جدول معلومات بعمودين (عنوان | قيمة)
  {"type": "heading", "text": "أولًا: الحضور"}
  {"type": "paragraph", "text": "...", "bold": false, "align": "justify|start|center"}
  {"type": "bullets", "items": ["...", "..."], "numbered": false}
        عناصر قائمة بشرطة (-) أو أرقام (١-)
  {"type": "table", "headers": ["م", "الاسم", "الصفة"], "rows": [["١", "...", "..."]],
   "widths": [1, 5, 4], "small": true, "status_col": 3}
        جدول بحدود؛ widths نسب؛ status_col يلوّن خلايا الحالة (مستوفى/جزئي/غير مستوفى)
  {"type": "note", "text": "..."}          سطر صغير مائل (ملاحظة)
  {"type": "signatures", "people": [{"role": "رئيس اللجنة", "name": "...", "tag": "عضو مجلس إدارة"}],
   "per_row": 3, "label": "التوقيع"}
        جدول توقيعات؛ tag يُكتب بخط صغير بجانب الاسم
  {"type": "page_break"}
  {"type": "spacer"}

كل الأرقام اللاتينية تتحول إلى أرقام عربية، إلا داخل الروابط.
"""
import argparse, json, os, re, sys

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.normpath(os.path.join(HERE, '..'))
AR = str.maketrans('0123456789', '٠١٢٣٤٥٦٧٨٩')
START, END, CENTER, JUSTIFY = 'left', 'right', 'center', 'both'   # bidi: left = start (right of page)
ALIGN = {'start': START, 'end': END, 'center': CENTER, 'justify': JUSTIFY}
STATUS_FILL = {'مستوفى': 'E3F1E6', 'جزئي': 'FFF4D6', 'غير مستوفى': 'FBE3E3', 'لا ينطبق': 'EEEEEE',
               'يحتاج تحقق': 'E7EEF9'}


def ar(t):
    t = str(t)
    if re.search(r'https?://', t):
        return t
    return t.translate(AR)


def asset(cfg_dir, p):
    if not p:
        return None
    p = p if os.path.isabs(p) else os.path.join(cfg_dir, p)
    return p if os.path.exists(p) else None


def ppr(p):
    return p._p.get_or_add_pPr()


def set_par(p, align=START, before=0, after=0, line=None, keep=False, ind_first=0.0):
    pp = ppr(p)
    for tag in ('w:bidi', 'w:spacing', 'w:jc', 'w:ind'):
        for old in pp.findall(qn(tag)):
            pp.remove(old)
    pp.append(OxmlElement('w:bidi'))
    sp = OxmlElement('w:spacing')
    sp.set(qn('w:before'), str(int(before * 20)))
    sp.set(qn('w:after'), str(int(after * 20)))
    if line:
        sp.set(qn('w:line'), str(int(line * 240)))
        sp.set(qn('w:lineRule'), 'auto')
    pp.append(sp)
    if ind_first:
        ind = OxmlElement('w:ind')
        ind.set(qn('w:firstLine'), str(int(ind_first * 567)))
        pp.append(ind)
    jc = OxmlElement('w:jc')
    jc.set(qn('w:val'), align)
    pp.append(jc)
    if keep:
        pp.append(OxmlElement('w:keepNext'))
    return p


def run(p, text, font, size, bold=False, italic=False, color=None):
    r = p.add_run(ar(text))
    rp = r._r.get_or_add_rPr()
    f = OxmlElement('w:rFonts')
    for k in ('ascii', 'hAnsi', 'cs', 'eastAsia'):
        f.set(qn('w:' + k), font)
    rp.append(f)
    if bold:
        rp.append(OxmlElement('w:b'))
        rp.append(OxmlElement('w:bCs'))
    if italic:
        rp.append(OxmlElement('w:i'))
        rp.append(OxmlElement('w:iCs'))
    if color:
        c = OxmlElement('w:color')
        c.set(qn('w:val'), color)
        rp.append(c)
    for tag in ('w:sz', 'w:szCs'):
        e = OxmlElement(tag)
        e.set(qn('w:val'), str(int(size * 2)))
        rp.append(e)
    rp.append(OxmlElement('w:rtl'))
    return r


def table_props(t, width_cm, borders=True, header_fill=None):
    tblPr = t._tbl.tblPr
    for old in tblPr.findall(qn('w:tblW')):
        tblPr.remove(old)
    tblPr.append(OxmlElement('w:bidiVisual'))
    tw = OxmlElement('w:tblW'); tw.set(qn('w:w'), str(int(width_cm * 567))); tw.set(qn('w:type'), 'dxa')
    tblPr.append(tw)
    b = OxmlElement('w:tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement('w:' + side)
        if borders:
            e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), '4'); e.set(qn('w:color'), '9A9A9A')
        else:
            e.set(qn('w:val'), 'nil')
        b.append(e)
    tblPr.append(b)
    lay = OxmlElement('w:tblLayout'); lay.set(qn('w:type'), 'fixed'); tblPr.append(lay)
    t.autofit = False


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    s = OxmlElement('w:shd')
    s.set(qn('w:val'), 'clear'); s.set(qn('w:color'), 'auto'); s.set(qn('w:fill'), fill)
    tcPr.append(s)


def repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement('w:tblHeader'))


def no_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.insert(0, OxmlElement('w:cantSplit'))


def base_document(cfg, cfg_dir):
    lh = asset(cfg_dir, cfg.get('letterhead_docx'))
    if lh:
        doc = Document(lh)
        body = doc.element.body
        for el in list(body):
            if el.tag != qn('w:sectPr'):
                body.remove(el)
        return doc, True
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    hdr_img = asset(cfg_dir, cfg.get('header_image'))
    ftr_img = asset(cfg_dir, cfg.get('footer_image'))
    sec.left_margin = sec.right_margin = Cm(2)
    sec.top_margin = Cm(4.2 if hdr_img else 2.2)
    sec.bottom_margin = Cm(3 if ftr_img else 2)
    width = sec.page_width - Cm(1.2)
    bleed = int((sec.left_margin - Cm(0.6)) / 360000 * 567)  # extend paragraph into margins so image stays centred

    def widen(p):
        ind = OxmlElement('w:ind'); ind.set(qn('w:start'), str(-bleed)); ind.set(qn('w:end'), str(-bleed))
        ppr(p).insert(len(ppr(p)) - 1, ind)
    if hdr_img:
        p = sec.header.paragraphs[0]; set_par(p, CENTER); widen(p)
        p.add_run().add_picture(hdr_img, width=width)
        sec.header_distance = Cm(0.3)
    if ftr_img:
        p = sec.footer.paragraphs[0]; set_par(p, CENTER); widen(p)
        p.add_run().add_picture(ftr_img, width=width)
        sec.footer_distance = Cm(0.3)
    return doc, bool(hdr_img)


# ---------------- blocks ----------------
class Builder:
    def __init__(self, doc, cfg):
        self.doc = doc
        self.font = cfg.get('font', 'Sakkal Majalla')
        self.size = float(cfg.get('font_size', 15))
        self.small = max(self.size - 2, 10)
        self.accent = cfg.get('accent_color', '1F3A5F')
        self.head_fill = cfg.get('table_header_fill', 'DCE3EC')
        sec = doc.sections[-1]
        self.text_w = (sec.page_width - sec.left_margin - sec.right_margin) / 360000

    def para(self, text, align=JUSTIFY, bold=False, size=None, after=4, italic=False, color=None, keep=False,
             first=0.0):
        p = set_par(self.doc.add_paragraph(), align, after=after, line=1.05, keep=keep, ind_first=first)
        run(p, text, self.font, size or self.size, bold=bold, italic=italic, color=color)
        return p

    def title(self, text, subtitle=None):
        self.para(text, CENTER, bold=True, size=self.size + 3, after=2 if subtitle else 8, color=self.accent)
        if subtitle:
            self.para(subtitle, CENTER, size=self.size, after=8)

    def heading(self, text):
        self.para(text, START, bold=True, size=self.size + 1, after=3, color=self.accent, keep=True).paragraph_format
        # bottom rule under headings would clutter; spacing only

    def bullets(self, items, numbered=False):
        for i, it in enumerate(items, 1):
            mark = f'{i}- ' if numbered else '- '
            p = set_par(self.doc.add_paragraph(), START, after=2, line=1.05)
            ind = OxmlElement('w:ind')
            ind.set(qn('w:start'), str(int(0.5 * 567)))
            ind.set(qn('w:hanging'), str(int(0.5 * 567)))
            ppr(p).insert(len(ppr(p)) - 1, ind)
            run(p, mark + it, self.font, self.size)
        set_par(self.doc.add_paragraph(), START, after=2)

    def table(self, headers, rows, widths=None, small=True, status_col=None, borders=True, bold_first=False):
        if not headers and not rows:
            sys.exit('table block needs headers or rows')
        n = len(headers) if headers else len(rows[0])
        widths = widths or [1] * n
        tot = float(sum(widths))
        cw = [self.text_w * w / tot for w in widths]
        t = self.doc.add_table(rows=(1 if headers else 0) + len(rows), cols=n)
        table_props(t, self.text_w, borders=borders)
        for ci, col in enumerate(t.columns):
            col.width = Cm(cw[ci])
        size = self.small if small else self.size
        r0 = 0
        if headers:
            repeat_header(t.rows[0])
            for ci, h in enumerate(headers):
                c = t.cell(0, ci); c.width = Cm(cw[ci]); shade(c, self.head_fill)
                run(set_par(c.paragraphs[0], CENTER, before=1, after=1), h, self.font, size, bold=True)
            r0 = 1
        for ri, row in enumerate(rows):
            for ci in range(n):
                val = row[ci] if ci < len(row) else ''
                if ci == 0:
                    no_split(t.rows[r0 + ri])
                c = t.cell(r0 + ri, ci); c.width = Cm(cw[ci])
                short = len(str(val)) <= 14
                p = set_par(c.paragraphs[0], CENTER if short else START, before=1, after=1)
                lines = str(val).split('\n')
                for li, ln in enumerate(lines):
                    if li:
                        p = set_par(c.add_paragraph(), START, before=0, after=1)
                    run(p, ln, self.font, size, bold=(bold_first and ci == 0))
                if status_col is not None and ci == status_col:
                    for k, fill in STATUS_FILL.items():
                        if str(val).strip().startswith(k):
                            shade(c, fill)
                            break
        set_par(self.doc.add_paragraph(), START, after=4)

    def meta(self, rows):
        n = len(rows)
        t = self.doc.add_table(rows=n, cols=2)
        table_props(t, self.text_w, borders=True)
        cw = [self.text_w * 0.3, self.text_w * 0.7]
        for ci, col in enumerate(t.columns):
            col.width = Cm(cw[ci])
        for i, (k, v) in enumerate(rows):
            a, b = t.cell(i, 0), t.cell(i, 1)
            a.width, b.width = Cm(cw[0]), Cm(cw[1])
            shade(a, self.head_fill)
            run(set_par(a.paragraphs[0], START, before=1, after=1), k, self.font, self.small, bold=True)
            run(set_par(b.paragraphs[0], START, before=1, after=1), v, self.font, self.small)
        set_par(self.doc.add_paragraph(), START, after=4)

    def signatures(self, people, per_row=3, label='التوقيع'):
        per_row = max(1, min(per_row, len(people)))
        rows = (len(people) + per_row - 1) // per_row
        t = self.doc.add_table(rows=rows, cols=per_row)
        table_props(t, self.text_w, borders=False)
        cw = self.text_w / per_row
        for col in t.columns:
            col.width = Cm(cw)
        for i, person in enumerate(people):
            c = t.cell(i // per_row, i % per_row); c.width = Cm(cw)
            p = set_par(c.paragraphs[0], CENTER, before=8, after=1, keep=True)
            run(p, person.get('role', ''), self.font, self.size, bold=True)
            p = set_par(c.add_paragraph(), CENTER, after=1, keep=True)
            run(p, person.get('name', ''), self.font, self.size)
            if person.get('tag'):
                p = set_par(c.add_paragraph(), CENTER, after=1, keep=True)
                run(p, f'({person["tag"]})', self.font, self.small - 2)
            p = set_par(c.add_paragraph(), CENTER, before=6, after=6)
            run(p, f'{label}: ....................', self.font, self.small, color='777777')

    def note(self, text):
        self.para(text, START, size=self.small - 1, italic=True, color='555555', after=4)

    def page_break(self):
        p = self.doc.add_paragraph()
        r = p.add_run()
        br = OxmlElement('w:br'); br.set(qn('w:type'), 'page'); r._r.append(br)


PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr',
             'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
             'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
             'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc',
             'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr',
             'sectPr', 'pPrChange']
TBL_ORDER = ['tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual', 'tblStyleRowBandSize', 'tblStyleColBandSize',
             'tblW', 'jc', 'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout', 'tblCellMar', 'tblLook']
TC_ORDER = ['cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd', 'noWrap', 'tcMar',
            'textDirection', 'tcFitText', 'vAlign', 'hideMark']
RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline',
             'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing',
             'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText',
             'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath']


def _sort(el, order):
    kids = list(el)
    name = lambda c: c.tag.split('}')[1]
    key = lambda c: order.index(name(c)) if name(c) in order else len(order)
    for c in kids:
        el.remove(c)
    seen = set()
    for c in sorted(kids, key=key):
        if name(c) in seen and name(c) not in ('tab',):
            continue
        seen.add(name(c))
        el.append(c)


def tidy(doc):
    roots = [doc.element.body]
    for sec in doc.sections:
        roots += [hf._element for hf in (sec.header, sec.footer) if not hf.is_linked_to_previous]
    for root in roots:
        for tag, order in (('w:pPr', PPR_ORDER), ('w:tblPr', TBL_ORDER), ('w:tcPr', TC_ORDER), ('w:rPr', RPR_ORDER)):
            for el in root.iter(qn(tag)):
                _sort(el, order)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('spec')
    ap.add_argument('--config', default=os.path.join(ROOT, 'config.json'))
    a = ap.parse_args()
    cfg = json.load(open(a.config, encoding='utf8')) if os.path.exists(a.config) else {}
    cfg_dir = os.path.dirname(os.path.abspath(a.config))
    spec = json.load(open(a.spec, encoding='utf8'))
    if 'output' not in spec:
        sys.exit('missing field: output')

    doc, _ = base_document(cfg, cfg_dir)
    b = Builder(doc, cfg)
    if spec.get('title'):
        b.title(spec['title'], spec.get('subtitle'))
    known = {'meta', 'heading', 'paragraph', 'bullets', 'table', 'note', 'signatures', 'page_break', 'spacer'}
    bad = [blk.get('type') for blk in spec.get('blocks', []) if blk.get('type') not in known]
    if bad:
        sys.exit(f'unknown block type(s): {bad}; known: {sorted(known)}')
    for blk in spec.get('blocks', []):
        t = blk.get('type')
        if t == 'meta':
            b.meta(blk['rows'])
        elif t == 'heading':
            b.heading(blk['text'])
        elif t == 'paragraph':
            b.para(blk['text'], ALIGN.get(blk.get('align', 'justify'), JUSTIFY), bold=blk.get('bold', False),
                   first=0.0)
        elif t == 'bullets':
            b.bullets(blk['items'], blk.get('numbered', False))
        elif t == 'table':
            b.table(blk.get('headers'), blk['rows'], blk.get('widths'), blk.get('small', True),
                    blk.get('status_col'), blk.get('borders', True), blk.get('bold_first', False))
        elif t == 'note':
            b.note(blk['text'])
        elif t == 'signatures':
            b.signatures(blk['people'], blk.get('per_row', 3), blk.get('label', 'التوقيع'))
        elif t == 'page_break':
            b.page_break()
        elif t == 'spacer':
            set_par(doc.add_paragraph(), START, after=8)
        else:
            sys.exit(f'unknown block type: {t}')

    tidy(doc)
    os.makedirs(os.path.dirname(os.path.abspath(spec['output'])), exist_ok=True)
    doc.save(spec['output'])
    print('written', spec['output'])


if __name__ == '__main__':
    main()
