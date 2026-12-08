"""Helper library for drawing editable native-shape figures on a python-pptx slide.

All drawing coordinates are given in "layout inches" relative to an origin (ox, oy).
Draw the figure at a comfortable size, then call group_fit() to put everything into
one movable group of an exact size (it stretches x, scales uniformly, fixes font sizes).
"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.ns import qn, nsdecls
from pptx.oxml import parse_xml
from lxml import etree

RED = RGBColor(0xC7, 0x00, 0x0A)
DARK = RGBColor(0x1D, 0x1D, 0x1A)
GRAY = RGBColor(0x66, 0x66, 0x66)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x1A, 0x1A, 0x1A)
YELLOW = RGBColor(0xF9, 0xD2, 0x62)
GREEN = RGBColor(0x8F, 0xCB, 0x8F)
GREENL = RGBColor(0x3A, 0x9A, 0x5A)
SALMON = RGBColor(0xF5, 0xA9, 0xA9)
FONT = "Microsoft YaHei"


def open_body_slide(template, keep=2, subtitle=None):
    """Open the template, keep only slide `keep` (0-based; 2 = body page of the Huawei
    light template) and drop its subtitle / content placeholders. Returns the Presentation."""
    prs = Presentation(template)
    ids = prs.slides._sldIdLst
    keep_id = list(ids)[keep].get("id")
    for sldId in list(ids):
        if sldId.get("id") != keep_id:
            prs.part.drop_rel(sldId.rId)
            ids.remove(sldId)
    slide = prs.slides[0]
    for sh in list(slide.shapes):
        if sh.name == "Subtitle 1":
            if subtitle:
                sh.text_frame.text = subtitle
            else:
                sh._element.getparent().remove(sh._element)
        elif sh.name == "Content Placeholder 2":
            sh._element.getparent().remove(sh._element)
    return prs


class Fig:
    def __init__(self, slide, ox=0.9, oy=1.3, fs=7, font=FONT):
        self.slide, self.ox, self.oy, self.fs, self.font = slide, ox, oy, fs, font
        self.before = [sh._element for sh in slide.shapes]   # shapes that are not part of the figure
        self.big, self.reg = [], {}                          # captions: shape -> (left, right, bold) of its region

    # ---------- basics ----------
    def P(self, x, y):
        return self.ox + x, self.oy + y

    def style(self, run, size, bold=False, color=DARK):
        f = run.font
        f.size = Pt(size)
        f.bold = bold
        f.color.rgb = color
        f.name = self.font
        rPr = run._r.get_or_add_rPr()
        ea = rPr.find(qn("a:ea"))
        if ea is None:
            ea = etree.SubElement(rPr, qn("a:ea"))
        ea.set("typeface", self.font)

    def est(self, t, size=None):
        """estimated text width in inches (CJK = 1em, others = 0.56em)"""
        size = size or self.fs
        return sum(1.0 if ord(ch) > 255 else 0.56 for ch in t) * size / 72

    def textbox(self, x, y, w, h, lines, anchor=MSO_ANCHOR.TOP):
        tb = self.slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        for i, (t, s, b, c) in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = PP_ALIGN.LEFT
            r = p.add_run()
            r.text = t
            self.style(r, s, b, c)
        return tb

    def TB(self, x, y, w, lines, align=PP_ALIGN.LEFT, h=None):
        """label box; (x, y) = left edge / vertical centre"""
        x, y = self.P(x, y)
        h = h if h else sum(l[1] / 72 * 1.45 for l in lines)
        tb = self.textbox(x, y - h / 2, w, h, lines)
        tb.text_frame.word_wrap = False
        for para in tb.text_frame.paragraphs:
            para.alignment = align
        return tb

    def L(self, p, q, color, w):
        """straight connector"""
        (x0, y0), (x1, y1) = self.P(*p), self.P(*q)
        c = self.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x0), Inches(y0), Inches(x1), Inches(y1))
        c.line.color.rgb = color
        c.line.width = Pt(w)
        return c

    def O(self, p, r, fill=None, outline=BLACK, w=1.1):
        """circle node"""
        x, y = self.P(*p)
        sh = self.slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x - r), Inches(y - r), Inches(2 * r), Inches(2 * r))
        if fill is None:
            sh.fill.background()
        else:
            sh.fill.solid()
            sh.fill.fore_color.rgb = fill
        sh.line.color.rgb = outline
        sh.line.width = Pt(w)
        sh.shadow.inherit = False
        return sh

    def BOX(self, x0, y0, x1, y1):
        """dashed rounded frame (stage / region)"""
        x0, y0 = self.P(x0, y0)
        x1, y1 = self.P(x1, y1)
        sh = self.slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x0), Inches(y0), Inches(x1 - x0), Inches(y1 - y0))
        sh.adjustments[0] = 0.04
        sh.fill.background()
        sh.line.color.rgb = DARK
        sh.line.width = Pt(0.75)
        sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        sh.shadow.inherit = False
        return sh

    # ---------- tree pieces ----------
    def CURVE(self, p0, p3, color, w, xch=None):
        """S-shaped cubic curve from p0 to p3 with horizontal tangents at both ends.
        With xch: runs straight from p0 to x=xch (a free channel), then bends to p3.
        Use xch so that lines leaving text nodes never run over neighbouring nodes."""
        (x0, y0), (x1, y1) = self.P(*p0), self.P(*p3)
        xa = self.P(xch, y0)[0] if xch else x0
        dx = x1 - xa
        pts = [(x0, y0), (xa, y0), (xa + dx / 2, y0), (x1 - dx / 2, y1), (x1, y1)]
        bx, by = min(x0, x1), min(y0, y1)
        pts = [(int((x - bx) * 914400), int((y - by) * 914400)) for x, y in pts]
        # the bounding box MUST span the whole path (x0..x1), otherwise the path is squeezed and ends short
        sh = self.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(bx), Inches(by), Inches(abs(x1 - x0) or 0.01), Inches(abs(y1 - y0) or 0.01))
        sh.fill.background()
        sh.shadow.inherit = False
        xml = ('<a:custGeom %s><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
               '<a:pathLst><a:path w="%d" h="%d" fill="none"><a:moveTo><a:pt x="%d" y="%d"/></a:moveTo>'
               '<a:lnTo><a:pt x="%d" y="%d"/></a:lnTo><a:cubicBezTo>%s</a:cubicBezTo></a:path></a:pathLst></a:custGeom>') % (
            nsdecls("a"), int(abs(x1 - x0) * 914400) or 1, int(abs(y1 - y0) * 914400) or 1, pts[0][0], pts[0][1],
            pts[1][0], pts[1][1], "".join('<a:pt x="%d" y="%d"/>' % q for q in pts[2:]))
        spPr = sh._element.spPr
        spPr.remove(spPr.find(qn("a:prstGeom")))
        spPr.insert(1, parse_xml(xml))
        sh.line.color.rgb = color
        sh.line.width = Pt(w)
        return sh

    def PILL(self, x, y, t, color=DARK, outline=BLACK, ow=0.9, bold=False, h=0.15):
        """text node: pill with the text inside. Returns its width."""
        w = self.est(t) + 0.16
        lx, ly = self.P(x, y - h / 2)
        sh = self.slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(lx), Inches(ly), Inches(w), Inches(h))
        sh.adjustments[0] = 0.5
        sh.fill.solid()
        sh.fill.fore_color.rgb = WHITE if color == DARK else (SALMON if color == RED else GREEN)
        sh.line.color.rgb = outline
        sh.line.width = Pt(ow)
        sh.shadow.inherit = False
        tf = sh.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        r = tf.paragraphs[0].add_run()
        r.text = t
        self.style(r, self.fs, bold or color != DARK, color)
        tf.paragraphs[0].alignment = PP_ALIGN.CENTER
        return w

    def SOL(self, node, text, color, dash=False, r=0.07, x0=0.1, x1=1.76):
        """solution: anchor circle + white rounded text box to its right (x0..x1 are offsets from node x)"""
        x, y = node
        self.O((x, y), r, None if dash else (SALMON if color == RED else GREEN), color, 1.1)
        return self.card((x + x0, y - 0.115), (x + x1, y + 0.115), text, color, dash)

    def card(self, p0, p1, text, color, dash=False, size=None):
        """white rounded box with centred bold coloured text"""
        (bx0, by0), (bx1, by1) = self.P(*p0), self.P(*p1)
        sh = self.slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bx0), Inches(by0), Inches(bx1 - bx0), Inches(by1 - by0))
        sh.adjustments[0] = 0.25
        sh.fill.solid()
        sh.fill.fore_color.rgb = WHITE
        sh.line.color.rgb = color
        sh.line.width = Pt(0.9)
        if dash:
            sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        sh.shadow.inherit = False
        tf = sh.text_frame
        tf.margin_left = tf.margin_right = Inches(0.03)
        tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        r = tf.paragraphs[0].add_run()
        r.text = text
        self.style(r, size or self.fs, True, color)
        tf.paragraphs[0].alignment = PP_ALIGN.CENTER
        return sh

    def CAP(self, a, b, y, text, bold=True, color=DARK):
        """caption centred on the region a..b (layout x). After group_fit its box hugs the text."""
        sh = self.TB(a, y, b - a, [(text, self.fs + 0.5, True, color)], PP_ALIGN.CENTER)
        self.big.append(sh)
        self.reg[sh._element] = (a, b, bold)
        return sh

    # ---------- finish ----------
    def group_fit(self, width_cm, height_cm, fs_out, fs_big=7, left_in=0.9):
        """Put every shape drawn since __init__ into one group of exactly width_cm x height_cm.
        x is stretched so the aspect matches, then everything is scaled uniformly to the height.
        All fonts become fs_out pt (captions: fs_big pt), integer sizes, one typeface."""
        items = [sh for sh in self.slide.shapes if sh._element not in self.before]
        grp = self.slide.shapes.add_group_shape()
        for sh in items:
            grp.shapes._spTree.append(sh._element)
        grp.shapes._recalculate_extents()
        TW, TH = width_cm / 2.54 * 914400, height_cm / 2.54 * 914400
        L0, T0 = grp.left, grp.top
        k = TH / grp.height
        sx = (TW / k) / grp.width
        for sh in grp.shapes:   # stretch x
            sh.left = L0 + int((sh.left - L0) * sx)
            sh.width = int(sh.width * sx)
        grp.shapes._recalculate_extents()
        for sh in grp.shapes:   # uniform scale
            sh.left = L0 + int((sh.left - L0) * k)
            sh.top = T0 + int((sh.top - T0) * k)
            sh.width = int(sh.width * k)
            sh.height = int(sh.height * k)
            if sh._element.spPr.find(qn("a:ln")) is not None:
                sh.line.width = max(6350, int(sh.line.width * k))
            if sh.has_text_frame:
                for para in sh.text_frame.paragraphs:
                    for r in para.runs:
                        r.font.size = Pt(fs_big if sh in self.big else fs_out)
                        r.font.name = self.font
        for sh in self.big:   # caption boxes hug their text and stay centred on their region
            a, b, bold = self.reg[sh._element]
            for para in sh.text_frame.paragraphs:
                for r in para.runs:
                    r.font.bold = bold
            w = self.est(sh.text_frame.text, fs_big) + 0.08
            cx = L0 + (Inches(self.ox + (a + b) / 2) - L0) * sx * k
            sh.left = int(cx - Inches(w) / 2)
            sh.width = int(Inches(w))
        grp.shapes._recalculate_extents()
        grp.left = Inches(left_in)
        grp.width, grp.height = int(TW), int(TH)
        print("scale %.3f stretch %.3f cm %s" % (k, sx, [round(v / 360000, 2) for v in (grp.width, grp.height)]))
        return grp
