"""
patent_helpers.py
Reusable infrastructure for generating Chinese patent specifications (.docx).

Provides:
- OMML equation builders (display + inline math)
- PatentDoc class with helper methods (P, MP, H, EQ, FIG, TABLE)
- FangSong (Chinese) + Times New Roman (English) font setup
- Black-headed Heading 1/2 styles (overrides Word's blue default)
- Equation-aware tables that accept inline OMML in cells

Usage:
    from patent_helpers import (
        PatentDoc,
        mr, m_sub, m_sup, m_subsup, m_frac, m_delim,
        m_nary, m_norm, m_abs, m_bar,
        imath, wrap,
    )

    doc = PatentDoc()
    doc.title('一种基于...的方法')
    doc.H('技术领域')
    doc.P('本发明属于...')

    # Define an equation
    eq1 = wrap(m_sub(mr("v"), mr("k")) + mr("=") + m_sub(mr("x"), mr("k")))
    doc.EQ(eq1, '（1）')

    # Define inline symbols once, reuse everywhere
    S_xt = imath(m_sub(mr("x"), mr("t")))
    doc.MP('其中，', S_xt, '为自车特征。')

    doc.save('output.docx')
"""

from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from lxml import etree


# ==================================================================
# OMML namespaces
# ==================================================================
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
WNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'


# ==================================================================
# OMML primitive builders.
#
# Each builder returns a *string* of XML. Compose them freely.
# Wrap a finished expression with `wrap()` for a display equation block,
# or with `imath()` for an inline equation that goes inside a paragraph
# alongside text runs.
# ==================================================================

def mr(text):
    """Math run = literal text/symbol inside a math zone."""
    return ('<m:r xmlns:m="' + M + '">'
            '<m:t xml:space="preserve">' + text + '</m:t></m:r>')


def m_sub(base, sub):
    """Subscript: base_sub."""
    return ('<m:sSub xmlns:m="' + M + '">'
            '<m:e>' + base + '</m:e>'
            '<m:sub>' + sub + '</m:sub>'
            '</m:sSub>')


def m_sup(base, sup):
    """Superscript: base^sup."""
    return ('<m:sSup xmlns:m="' + M + '">'
            '<m:e>' + base + '</m:e>'
            '<m:sup>' + sup + '</m:sup>'
            '</m:sSup>')


def m_subsup(base, sub, sup):
    """Combined subscript and superscript: base_sub^sup."""
    return ('<m:sSubSup xmlns:m="' + M + '">'
            '<m:e>' + base + '</m:e>'
            '<m:sub>' + sub + '</m:sub>'
            '<m:sup>' + sup + '</m:sup>'
            '</m:sSubSup>')


def m_frac(num, den):
    """Fraction: num / den."""
    return ('<m:f xmlns:m="' + M + '">'
            '<m:num>' + num + '</m:num>'
            '<m:den>' + den + '</m:den>'
            '</m:f>')


def m_delim(content, beg='(', end=')'):
    """Delimited expression: (content) by default. Use beg/end for [], {}, etc."""
    if beg == '(' and end == ')':
        dpr = ''
    else:
        dpr = ('<m:dPr><m:begChr m:val="' + beg + '"/>'
               '<m:endChr m:val="' + end + '"/></m:dPr>')
    return ('<m:d xmlns:m="' + M + '">' + dpr +
            '<m:e>' + content + '</m:e></m:d>')


def m_nary(char, sub_content, sup_content, body):
    """N-ary operator (sum, product, integral, etc.).
    char: the operator character, e.g. '\\u2211' for sum, '\\u220f' for product.
    """
    return ('<m:nary xmlns:m="' + M + '">'
            '<m:naryPr><m:chr m:val="' + char + '"/></m:naryPr>'
            '<m:sub>' + sub_content + '</m:sub>'
            '<m:sup>' + sup_content + '</m:sup>'
            '<m:e>' + body + '</m:e>'
            '</m:nary>')


def m_norm(content):
    """Norm: ||content||."""
    return m_delim(content, '\u2016', '\u2016')


def m_abs(content):
    """Absolute value: |content|."""
    return m_delim(content, '|', '|')


def m_bar(content):
    """Bar (overbar/macron) accent over content."""
    return ('<m:bar xmlns:m="' + M + '">'
            '<m:barPr><m:pos m:val="top"/></m:barPr>'
            '<m:e>' + content + '</m:e>'
            '</m:bar>')


def imath(content):
    """Wrap a math fragment as an inline <m:oMath> element. Use for symbols
    embedded inside a text paragraph (via PatentDoc.MP) or table cell."""
    return '<m:oMath xmlns:m="' + M + '">' + content + '</m:oMath>'


def wrap(inner):
    """Wrap a math fragment as a display equation block (<m:oMathPara>).
    Use for standalone equations inserted via PatentDoc.EQ."""
    return ('<m:oMathPara xmlns:m="' + M + '" xmlns:w="' + WNS + '">'
            '<m:oMath>' + inner + '</m:oMath></m:oMathPara>')


# ==================================================================
# PatentDoc - the main class for assembling a patent docx
# ==================================================================
class PatentDoc:
    """Encapsulates a Chinese patent .docx with FangSong/Times New Roman fonts,
    black headings, OMML equation support, and equation-aware tables/figures.
    """

    INDENT = Cm(0.74)

    def __init__(self):
        self.doc = Document()
        self._setup_styles()

    # ----- Style setup -----
    def _setup_styles(self):
        """Configure default Normal style and Heading 1/2/3 styles to use
        FangSong (Chinese) + Times New Roman (English), black color, and
        line spacing 1.15. Removes Word's blue heading theme color."""
        style = self.doc.styles['Normal']
        style.font.name = 'Times New Roman'
        style.font.size = Pt(12)
        rpr = style.element.get_or_add_rPr()
        rf = rpr.find(qn('w:rFonts'))
        if rf is None:
            rf = parse_xml('<w:rFonts ' + nsdecls('w') + '/>')
            rpr.append(rf)
        rf.set(qn('w:eastAsia'), 'FangSong')
        rf.set(qn('w:ascii'), 'Times New Roman')
        rf.set(qn('w:hAnsi'), 'Times New Roman')
        style.paragraph_format.line_spacing = 1.15

        for hname in ['Heading 1', 'Heading 2', 'Heading 3']:
            try:
                hs = self.doc.styles[hname]
                hs.font.name = 'Times New Roman'
                hs.font.size = Pt(14) if hname == 'Heading 1' else Pt(12)
                hs.font.bold = True
                hs.font.color.rgb = RGBColor(0, 0, 0)
                rpr2 = hs.element.get_or_add_rPr()
                rf2 = rpr2.find(qn('w:rFonts'))
                if rf2 is None:
                    rf2 = parse_xml('<w:rFonts ' + nsdecls('w') + '/>')
                    rpr2.append(rf2)
                rf2.set(qn('w:eastAsia'), 'FangSong')
                rf2.set(qn('w:ascii'), 'Times New Roman')
                rf2.set(qn('w:hAnsi'), 'Times New Roman')
                # Remove theme overrides that re-introduce blue color
                for attr in [qn('w:asciiTheme'), qn('w:eastAsiaTheme'),
                             qn('w:hAnsiTheme'), qn('w:cstheme')]:
                    if attr in rf2.attrib:
                        del rf2.attrib[attr]
                color_elem = rpr2.find(qn('w:color'))
                if color_elem is not None:
                    for attr in [qn('w:themeColor'), qn('w:themeShade'),
                                 qn('w:themeTint')]:
                        if attr in color_elem.attrib:
                            del color_elem.attrib[attr]
            except Exception as e:
                print(f'Warning setting heading style {hname}: {e}')

    def _set_font(self, run, size=12):
        """Apply FangSong/Times New Roman to a single run."""
        run.font.name = 'Times New Roman'
        run.font.size = Pt(size)
        r = run._element
        rpr = r.get_or_add_rPr()
        rf = rpr.find(qn('w:rFonts'))
        if rf is None:
            rf = parse_xml('<w:rFonts ' + nsdecls('w') + '/>')
            rpr.append(rf)
        rf.set(qn('w:eastAsia'), 'FangSong')
        rf.set(qn('w:ascii'), 'Times New Roman')
        rf.set(qn('w:hAnsi'), 'Times New Roman')

    # ----- Title -----
    def title(self, text, size=16):
        """Add a centered, bold title at the top of the document."""
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(text)
        self._set_font(run, size)
        run.bold = True
        return p

    # ----- Paragraphs -----
    def P(self, text, bold=False, indent=True, size=12, align=None):
        """Plain paragraph (text only, no math). Use for any body text that
        contains no math symbols."""
        p = self.doc.add_paragraph()
        if align:
            p.alignment = align
        if indent:
            p.paragraph_format.first_line_indent = self.INDENT
        run = p.add_run(text)
        self._set_font(run, size)
        if bold:
            run.bold = True
        return p

    def MP(self, *segments, indent=True, bold=False, size=12, align=None):
        """Mixed paragraph: each segment is either a plain text string or an
        inline OMML XML string (typically built with `imath(...)`). Math
        segments are detected by the leading '<m:oMath' marker and inserted
        as oMath elements alongside regular text runs.

        Example:
            S_xt = imath(m_sub(mr("x"), mr("t")))
            doc.MP('其中，', S_xt, '为自车特征。')
        """
        p = self.doc.add_paragraph()
        if align:
            p.alignment = align
        if indent:
            p.paragraph_format.first_line_indent = self.INDENT
        for seg in segments:
            if isinstance(seg, str) and seg.startswith('<m:oMath'):
                math_elem = etree.fromstring(seg)
                p._element.append(math_elem)
            else:
                run = p.add_run(seg)
                self._set_font(run, size)
                if bold:
                    run.bold = True
        return p

    # ----- Headings -----
    def H(self, text, level=1):
        """Heading at the given level (1, 2, or 3). Forces black color."""
        p = self.doc.add_heading(text, level=level)
        for run in p.runs:
            self._set_font(run, 14 if level == 1 else 12)
            run.bold = True
            run.font.color.rgb = RGBColor(0, 0, 0)
        return p

    # ----- Display equation -----
    def EQ(self, eq_xml, label=''):
        """Insert a centered display equation built with wrap(...). The label
        (e.g. '（1）') is placed at the right side via a right-aligned tab.

        IMPORTANT: this method extracts the inner <m:oMath> from the wrap()'s
        <m:oMathPara> so that the equation and label can coexist in one
        paragraph. Never embed an oMathPara directly inside a paragraph that
        contains a w:r — Word will report a corruption error."""
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pPr = p._element.find(qn('w:pPr'))
        if pPr is None:
            pPr = parse_xml('<w:pPr ' + nsdecls('w') + '/>')
            p._element.insert(0, pPr)
        if label:
            pPr.append(parse_xml('<w:tabs ' + nsdecls('w') +
                                  '><w:tab w:val="right" w:pos="8500"/></w:tabs>'))
        math_elem = etree.fromstring(eq_xml)
        omath = math_elem.find('{%s}oMath' % M)
        p._element.append(omath if omath is not None else math_elem)
        if label:
            run = p.add_run('\t' + label)
            self._set_font(run)
        return p

    # ----- Figure -----
    def FIG(self, image_path, caption='', width_inches=5.8):
        """Insert a centered figure with an automatic caption paragraph below."""
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(image_path, width=Inches(width_inches))
        if caption:
            cp = self.doc.add_paragraph()
            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = cp.add_run(caption)
            self._set_font(run, 11)
            run.bold = True

    # ----- Table (with inline OMML support) -----
    def _fill_cell(self, p, val, bold=False):
        """Internal: fill a table cell paragraph. val may be a plain string,
        an inline OMML XML string, or a list of mixed text/OMML segments."""
        segments = val if isinstance(val, list) else [val]
        for seg in segments:
            if isinstance(seg, str) and seg.startswith('<m:oMath'):
                math_elem = etree.fromstring(seg)
                p._element.append(math_elem)
            else:
                run = p.add_run(seg)
                self._set_font(run)
                if bold:
                    run.bold = True

    def TABLE(self, headers, rows):
        """Centered Table Grid table. Each header and cell may be:
        - a plain string ('文本')
        - an inline OMML string (from imath(...))
        - a list of mixed segments (e.g. [imath(m_sub(mr('x'), mr('t'))), ' (向量)']).
        """
        t = self.doc.add_table(rows=1 + len(rows), cols=len(headers))
        t.style = 'Table Grid'
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, h in enumerate(headers):
            cell = t.rows[0].cells[i]
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            self._fill_cell(p, h, bold=True)
        for ri, row in enumerate(rows):
            for ci, val in enumerate(row):
                cell = t.rows[ri + 1].cells[ci]
                cell.text = ''
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                self._fill_cell(p, val, bold=False)
        return t

    # ----- Misc -----
    def blank(self):
        """Add a blank paragraph (used for spacing after tables/figures)."""
        return self.doc.add_paragraph()

    def save(self, path):
        """Save the docx to disk."""
        self.doc.save(path)
        print(f'Document saved to: {path}')


# ==================================================================
# Common N-ary operator characters (Unicode)
# ==================================================================
SUM_OP = '\u2211'        # ∑
PROD_OP = '\u220f'       # ∏
INT_OP = '\u222b'        # ∫
COPROD_OP = '\u2210'     # ∐
