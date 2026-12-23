"""BUAA academic-deck helper (python-pptx).

Design tokens measured from 北航模板.pptx / 第四次汇报 deck:
16:9 13.333x7.5in; title #103775 33pt bold (28pt when the line is long);
body >=18pt; Chinese 微软雅黑, Latin/digits Arial; page number 24pt #103775
bottom-right (page 2 -> "02"), never on the cover.
No footers, no standalone section pages.

Typical use:
    from deck import Deck
    d = Deck()
    d.cover("标题", "English Title", "郭永阔", "材料工程", "2026 年 11 月 12 日")
    s = d.page("01 研究背景", "这一页的结论写在标题里")
    d.bullets(s, ["要点一", "要点二"])
    d.takeaway(s, "所以：……")
    d.save("out.pptx")
"""
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

ASSETS = Path(__file__).resolve().parent.parent / "assets"
COVER_PPTX = ASSETS / "cover.pptx"
EMBLEM_PNG = ASSETS / "emblem.png"
LAB_LOGO = ASSETS / "lab_logo.png"
BUAA_LOCKUP = ASSETS / "buaa_lockup.png"

# palette
BLUE = RGBColor(0x10, 0x37, 0x75)      # title / primary
BRAND = RGBColor(0x00, 0x51, 0x99)     # emblem blue, small accents
DEEP = RGBColor(0x0A, 0x3A, 0x6B)      # secondary text
INK = RGBColor(0x16, 0x20, 0x2E)       # body text
GRAY = RGBColor(0x5C, 0x68, 0x78)      # lines only -- never text
LIGHT = RGBColor(0xF1, 0xF4, 0xF9)     # card / band fill
RULE = RGBColor(0xD5, 0xDC, 0xE6)      # hairlines
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
ACCENT = RGBColor(0xC2, 0x5A, 0x20)    # only for a single key number

CN = "微软雅黑"
EN = "Arial"

SLIDE_W, SLIDE_H = 13.333, 7.5

# vertical rhythm (inches) -- header/body per the user's edited page 2 (2026-11-12)
Y_HEADER, Y_BODY = 0.23, 1.52
Y_TAKEAWAY, H_TAKEAWAY, Y_NOTE = 6.02, 0.52, 6.62
Y_PAGENUM, X_PAGENUM = 6.94, 12.66


def _set_ea(run, face=CN):
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        rPr.append(ea)
    ea.set("typeface", face)


def style(run, size=19, bold=False, color=INK, latin=EN, ea=CN):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = latin
    run.font.color.rgb = color
    _set_ea(run, ea)


def _frame(tf, wrap=True, margins=(0.0, 0.0, 0.0, 0.0)):
    tf.word_wrap = wrap
    l, r, t, b = margins
    tf.margin_left = Inches(l)
    tf.margin_right = Inches(r)
    tf.margin_top = Inches(t)
    tf.margin_bottom = Inches(b)


def _bullet(paragraph, char="\u2022", indent=0.26):
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set("marL", str(int(Inches(indent))))
    pPr.set("indent", str(int(-Inches(indent))))
    font = pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"})
    glyph = pPr.makeelement(qn("a:buChar"), {"char": char})
    pPr.append(font)
    pPr.append(glyph)


def textbox(slide, x, y, w, h, paragraphs, size=19, bold=False, color=INK,
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.15,
            space_after=6, bullet=False):
    """paragraphs: str | list[str | dict(text=, size=, bold=, color=)]"""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    _frame(tf)
    tf.vertical_anchor = anchor
    if isinstance(paragraphs, str):
        paragraphs = [paragraphs]
    first = True
    for item in paragraphs:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        spec = item if isinstance(item, dict) else {"text": item}
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after)
        run = p.add_run()
        run.text = spec["text"]
        style(run, spec.get("size", size), spec.get("bold", bold),
              spec.get("color", color))
        if bullet:
            _bullet(p)
    return box


def walk(shapes):
    for shape in shapes:
        yield shape
        if shape.shape_type == 6:  # GROUP
            yield from walk(shape.shapes)


def _remove(shape):
    el = shape._element
    el.getparent().remove(el)


class Deck:
    def __init__(self, cover=None):
        self.prs = Presentation(str(cover or COVER_PPTX))
        self.slides = self.prs.slides

    # ---------- cover ----------
    def cover(self, title, subtitle=None, author=None, major=None, date=None):
        slide = self.slides[0]
        if BUAA_LOCKUP.exists():
            for shape in list(slide.shapes):
                w = (shape.width or 0) / 914400
                t = (shape.top or 0) / 914400
                l = (shape.left or 0) / 914400
                if shape.shape_type == 6 and abs(w - 4.85) < 0.2 and abs(t - 0.70) < 0.2:
                    _remove(shape)          # old emblem + wordmark group
                elif shape.shape_type == 13 and abs(l - 3.88) < 0.2 and abs(t - 1.07) < 0.2:
                    _remove(shape)          # old emblem picture
            lock_w = 4.78
            lock_h = lock_w / 4.642
            slide.shapes.add_picture(str(BUAA_LOCKUP), Inches(3.88),
                                     Inches(1.54 - lock_h / 2), width=Inches(lock_w))
        for shape in list(walk(slide.shapes)):
            if not getattr(shape, "has_text_frame", False):
                continue
            for p in shape.text_frame.paragraphs:
                joined = "".join(r.text for r in p.runs).strip()
                if not joined:
                    continue
                if "你好" in joined:
                    size = 48 if len(title) <= 14 else 40
                    self._set_para(p, title, size, True, WHITE, PP_ALIGN.CENTER)
                elif joined == "Hello":
                    if subtitle:
                        self._set_para(p, subtitle, 30, False, WHITE, PP_ALIGN.CENTER)
                    else:
                        self._set_para(p, "", 30, False, WHITE)
                elif "汇报人" in joined:
                    self._set_para(p, f"汇报人：{author or ''}", 24, True, INK)
                elif "专业" in joined:
                    if major:
                        self._set_para(p, f"专业：{major}", 24, True, INK)
                    else:
                        _remove(shape)
                elif "日期" in joined:
                    self._set_para(p, f"日期：{date or ''}", 24, True, INK)
                    shape.width = Inches(7.0)

    @staticmethod
    def _set_para(p, text, size, bold=False, color=INK, align=None):
        runs = list(p.runs)
        if not runs:
            return
        keep = runs[0]
        for extra in runs[1:]:
            extra._r.getparent().remove(extra._r)
        keep.text = text
        style(keep, size, bold, color)
        if align is not None:
            p.alignment = align

    # ---------- content page ----------
    def _blank_layout(self):
        for layout in self.prs.slide_layouts:
            if layout.name.strip() in ("空白", "Blank"):
                return layout
        return self.prs.slide_layouts[6]

    @staticmethod
    def _text_width(text, size):
        em = size / 72.0
        total = 0.0
        for ch in text:
            if ch == " ":
                total += 0.28 * em
            elif ord(ch) < 0x2E80:
                total += 0.55 * em
            else:
                total += 1.0 * em
        return total * 1.08

    def _header_size(self, text, width):
        for size in (33, 28, 26, 24, 22):
            if self._text_width(text, size) <= width:
                return size
        return 22

    def page(self, section=None, title=None, emblem=True, rule=False, number=True):
        """Content page chrome: one-line header (label + title), optional rule, emblem, page number."""
        slide = self.slides.add_slide(self._blank_layout())
        logo_h = 0.555
        logo_w = 3.043
        logo_x = 8.807
        head_right = (logo_x - 0.20) if LAB_LOGO.exists() else 11.83
        head_w = head_right - 0.23
        box = slide.shapes.add_textbox(Inches(0.23), Inches(0.20), Inches(head_w),
                                       Inches(1.00))
        tf = box.text_frame
        _frame(tf)
        label = f"{section}    " if section else ""
        title = title or ""
        full = label + title
        avail = head_w - 0.05
        size = self._header_size(full, avail)
        segments = None
        if size == 22 and self._text_width(full, 22) > avail and title:
            for sep in ("，", "；", "：", "。"):
                cut = title.rfind(sep)
                if cut >= 4:
                    first, second = label + title[:cut + 1], title[cut + 1:]
                    if second.strip():
                        size = min(26, self._header_size(first, avail),
                                   self._header_size(second, avail))
                        segments = [first, second]
                        break
        if segments:
            for i, seg in enumerate(segments):
                para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                para.line_spacing = 1.0
                para.space_after = Pt(0)
                run = para.add_run()
                run.text = seg
                style(run, size, True, BLUE)
        else:
            p = tf.paragraphs[0]
            p.line_spacing = 1.0
            if label:
                run = p.add_run()
                run.text = label
                style(run, size, True, BLUE)
            if title:
                run = p.add_run()
                run.text = title
                style(run, size, True, BLUE)
        if rule:
            self.hairline(slide, 0.23, 1.08, 12.4)
        if LAB_LOGO.exists():
            slide.shapes.add_picture(str(LAB_LOGO), Inches(logo_x),
                                     Inches(0.27), width=Inches(logo_w),
                                     height=Inches(logo_h))
        if emblem and EMBLEM_PNG.exists():
            slide.shapes.add_picture(str(EMBLEM_PNG), Inches(11.97), Inches(0.14),
                                     width=Inches(1.05), height=Inches(1.05))
        if number:
            textbox(slide, X_PAGENUM, Y_PAGENUM, 0.55, 0.40,
                    f"{len(self.prs.slides):02d}", size=24, bold=True, color=BLUE,
                    line_spacing=1.0, space_after=0)
        return slide

    def hairline(self, slide, x, y, w, color=RULE, weight=0.75):
        line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y),
                                          Inches(x + w), Inches(y))
        line.line.color.rgb = color
        line.line.width = Pt(weight)
        return line

    # ---------- content blocks ----------
    def bullets(self, slide, items, x=0.72, y=Y_BODY, w=11.9, h=4.2, size=20, gap=10):
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = box.text_frame
        _frame(tf)
        first = True
        for item in items:
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            p.line_spacing = 1.2
            p.space_after = Pt(gap)
            run = p.add_run()
            run.text = item
            style(run, size, False, INK)
            _bullet(p)
        return box

    def card(self, slide, x, y, w, h, heading, body, size=19, bar=True, dark=False):
        """Light card by default; dark=True draws a deep-blue card with white text."""
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
                                       Inches(w), Inches(h))
        shape.fill.solid()
        shape.fill.fore_color.rgb = BLUE if dark else LIGHT
        shape.line.fill.background()
        shape.shadow.inherit = False
        if bar and not dark:
            mark = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
                                          Inches(0.06), Inches(h))
            mark.fill.solid()
            mark.fill.fore_color.rgb = BLUE
            mark.line.fill.background()
            mark.shadow.inherit = False
        head_color = WHITE if dark else BLUE
        body_color = WHITE if dark else INK
        textbox(slide, x + 0.22, y + 0.12, w - 0.40, 0.36, heading, size=size + 0.5,
                bold=True, color=head_color, line_spacing=1.0)
        textbox(slide, x + 0.22, y + 0.50, w - 0.40, h - 0.62, body, size=size,
                color=body_color, line_spacing=1.18)

    def kpi(self, slide, x, y, value, label, size=40, color=BLUE):
        textbox(slide, x, y, 3.4, 0.72, value, size=size, bold=True, color=color,
                line_spacing=1.0)
        textbox(slide, x, y + 0.66, 3.4, 0.34, label, size=18, color=INK,
                line_spacing=1.0)

    def takeaway(self, slide, text, y=Y_TAKEAWAY, h=H_TAKEAWAY, size=18):
        band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.60), Inches(y),
                                      Inches(12.13), Inches(h))
        band.fill.solid()
        band.fill.fore_color.rgb = LIGHT
        band.line.fill.background()
        band.shadow.inherit = False
        textbox(slide, 0.80, y + 0.09, 11.7, h - 0.14, text, size=size, color=INK,
                line_spacing=1.0)

    def note(self, slide, text, y=Y_NOTE, size=16, color=INK):
        """Caption / source line: black text, never gray."""
        textbox(slide, 0.62, y, 12.0, 0.30, text, size=size, color=color,
                line_spacing=1.0)

    def table(self, slide, data, x=0.62, y=Y_BODY, w=12.1, h=None, size=18,
              col_widths=None, header_rule=True):
        rows, cols = len(data), len(data[0])
        h = h or (0.42 * rows)
        shape = slide.shapes.add_table(rows, cols, Inches(x), Inches(y), Inches(w),
                                       Inches(h))
        table = shape.table
        if col_widths:
            for i, cw in enumerate(col_widths):
                table.columns[i].width = Inches(cw)
        for r, row in enumerate(data):
            for c, value in enumerate(row):
                cell = table.cell(r, c)
                cell.fill.background()
                cell.margin_left = Inches(0.08)
                cell.margin_right = Inches(0.08)
                cell.margin_top = Inches(0.04)
                cell.margin_bottom = Inches(0.04)
                tf = cell.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT
                run = p.add_run()
                run.text = str(value)
                header = r == 0
                style(run, size, header, BLUE if header else INK)
        if header_rule:
            self.hairline(slide, x, y + 0.42, w, color=BLUE, weight=1.0)
        return table

    def chart(self, slide, categories, series, x=0.62, y=Y_BODY, w=7.2, h=4.2,
              kind="column", legend=None):
        from pptx.chart.data import CategoryChartData
        from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION

        data = CategoryChartData()
        data.categories = categories
        for name, values in series:
            data.add_series(name, values)
        chart_type = (XL_CHART_TYPE.COLUMN_CLUSTERED if kind == "column"
                      else XL_CHART_TYPE.LINE_MARKERS)
        frame = slide.shapes.add_chart(chart_type, Inches(x), Inches(y), Inches(w),
                                       Inches(h), data)
        chart = frame.chart
        chart.font.size = Pt(14)
        chart.font.name = EN
        chart.font.color.rgb = INK
        chart.has_legend = len(series) > 1 if legend is None else legend
        if chart.has_legend:
            chart.legend.position = XL_LEGEND_POSITION.TOP
            chart.legend.include_in_layout = False
        colors = [RGBColor(0x6E, 0x9B, 0xC8), BLUE, BRAND, RGBColor(0xA9, 0xBF, 0xD8)]
        for i, plot_series in enumerate(chart.plots[0].series):
            plot_series.format.fill.solid()
            plot_series.format.fill.fore_color.rgb = colors[i % len(colors)]
        return chart

    # ---------- large-block layouts ----------
    def panel(self, slide, x, y, w, h, title=None, body=None, fill="light",
              border=False, size=19, title_size=20, number=None):
        """One big block. fill: light | white | dark. dark = deep blue with white text."""
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
                                       Inches(w), Inches(h))
        shape.shadow.inherit = False
        if fill == "dark":
            shape.fill.solid()
            shape.fill.fore_color.rgb = BLUE
            shape.line.fill.background()
            tcolor = bcolor = WHITE
        elif fill == "white":
            shape.fill.solid()
            shape.fill.fore_color.rgb = WHITE
            tcolor, bcolor = BLUE, INK
            if border:
                shape.line.color.rgb = RULE
                shape.line.width = Pt(1.0)
            else:
                shape.line.fill.background()
        else:
            shape.fill.solid()
            shape.fill.fore_color.rgb = LIGHT
            shape.line.fill.background()
            tcolor, bcolor = BLUE, INK
        tx = x + 0.28
        ty = y + 0.20
        if number is not None:
            textbox(slide, tx, y + 0.14, 0.95, 0.62, f"{number:02d}", size=34,
                    bold=True, color=tcolor, line_spacing=1.0)
            ty = y + 0.76
        if title:
            textbox(slide, tx, ty, w - 0.56, 0.42, title,
                    size=title_size, bold=True, color=tcolor, line_spacing=1.0)
        if body:
            body_y = ty + 0.50 if number is not None else y + 0.78
            textbox(slide, tx, body_y, w - 0.56, y + h - body_y - 0.16, body,
                    size=size, color=bcolor, line_spacing=1.22)
        return shape

    def band(self, slide, text, y=1.45, h=0.62, fill=BLUE, color=WHITE, size=20):
        """Full-bleed separator band with one line of text."""
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(y),
                                       Inches(SLIDE_W), Inches(h))
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
        shape.line.fill.background()
        shape.shadow.inherit = False
        textbox(slide, 0.6, y + 0.12, 12.13, h - 0.18, text, size=size, bold=True,
                color=color, line_spacing=1.0)
        return shape

    def columns(self, slide, items, y=1.55, h=3.95, gap=0.24,
                fills=("light", "white", "light")):
        """2-3 tall comparison panels: items = [(heading, body), ...]."""
        n = len(items)
        w = (12.13 - gap * (n - 1)) / n
        for i, (heading, body) in enumerate(items):
            x = 0.60 + i * (w + gap)
            self.panel(slide, x, y, w, h, title=heading, body=body,
                       fill=fills[i % len(fills)], border=True, size=18)

    def steps(self, slide, items, y=1.55, h=3.80, gap=0.22):
        """3-4 numbered process blocks: items = [(heading, body), ...]."""
        n = len(items)
        w = (12.13 - gap * (n - 1)) / n
        for i, (heading, body) in enumerate(items):
            x = 0.60 + i * (w + gap)
            self.panel(slide, x, y, w, h, title=heading, body=body,
                       fill="light" if i % 2 == 0 else "white", border=True,
                       number=i + 1, size=18)

    def quad(self, slide, items, y=1.55, gap=0.20, h=1.85):
        """2x2 grid of big panels: items = [(heading, body) x4]."""
        w = (12.13 - gap) / 2
        spots = [(0.60, y), (0.60 + w + gap, y),
                 (0.60, y + h + gap), (0.60 + w + gap, y + h + gap)]
        for (x, yy), (heading, body) in zip(spots, items):
            self.panel(slide, x, yy, w, h, title=heading, body=body,
                       fill="white", border=True, size=17.5, title_size=19)

    def focus(self, slide, caption, notes, y=1.55, h=3.95, split=0.62, gap=0.24):
        """Large figure area (white, bordered) + narrow notes panel + black caption."""
        lw = (12.13 - gap) * split
        rw = 12.13 - gap - lw
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.60), Inches(y),
                                       Inches(lw), Inches(h))
        shape.fill.solid()
        shape.fill.fore_color.rgb = WHITE
        shape.line.color.rgb = RULE
        shape.line.width = Pt(1.0)
        shape.shadow.inherit = False
        self.panel(slide, 0.60 + lw + gap, y, rw, h, title="要点", body=notes,
                   fill="light", size=18)
        if caption:
            textbox(slide, 0.60, y + h + 0.06, lw, 0.30, caption, size=16,
                    color=INK, line_spacing=1.0)
        return shape

    def kpi_row(self, slide, items, y=1.70, gap=0.35, size=44):
        """Three big numbers with black labels: items = [(value, label), ...]."""
        n = len(items)
        w = (12.13 - gap * (n - 1)) / n
        for i, (value, label) in enumerate(items):
            x = 0.60 + i * (w + gap)
            textbox(slide, x, y, w, 0.80, value, size=size, bold=True, color=BLUE,
                    line_spacing=1.0)
            self.hairline(slide, x, y + 0.84, w - 0.25, color=BLUE, weight=1.2)
            textbox(slide, x, y + 0.94, w, 0.90, label, size=18, color=INK,
                    line_spacing=1.15)

    # ---------- save ----------
    def save(self, path):
        self.prs.save(str(path))
        return path

