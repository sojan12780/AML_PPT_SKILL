"""Version 2 of the deck helper: everything stays editable in PowerPoint.
Deck2 = Deck (deck.py) + real equations, real charts, drawings from shapes, _{sub} and ^{sup} in every text.
Points on a 960 x 540 slide. See references/native.md."""
import copy, re, shutil, subprocess, tempfile, zipfile
from pathlib import Path
from lxml import etree
from deck import *
from pptx.chart.data import XyChartData, CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE as CT, XL_LEGEND_POSITION as LP, XL_MARKER_STYLE as MK, XL_LABEL_POSITION as DL, XL_TICK_LABEL_POSITION as TL, XL_AXIS_CROSSES as AX
from pptx.enum.dml import MSO_LINE

M_ = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
W_ = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
A_ = 'http://schemas.openxmlformats.org/drawingml/2006/main'
A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'
MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
CNS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
# one colour per group in the whole deck (blue, orange, green, red, purple, grey)
B, OR, GR, RD, PU, GY = '1F77B4', 'E8770C', '2CA02C', 'D62728', '7B4FA6', '7F7F7F'
# pale box colours (fill, edge) for headings and process steps
BLUE, PURPLE, GREEN, YELLOW, RED, GREY = ('DEEBF7', '2E75B6'), ('E2D5EE', '7030A0'), ('E2EFDA', '548235'), ('FFF2CC', 'BF9000'), ('F4CCCC', 'C00000'), ('E7E9F0', '7F7F7F')
PALE = [YELLOW, GREEN, BLUE, PURPLE, RED, GREY]


def latex_to_omml(eqs):
    """LaTeX -> Office equation XML; one pandoc run for all equations of the deck"""
    if not shutil.which('pandoc'):
        raise RuntimeError('pandoc is needed for equations (https://pandoc.org)')
    with tempfile.TemporaryDirectory() as t:
        Path(t, 'e.md').write_text('\n\n'.join(f'$${e}$$' for e in eqs), encoding='utf8')
        subprocess.run(['pandoc', f'{t}/e.md', '-o', f'{t}/e.docx'], check=True)
        with zipfile.ZipFile(f'{t}/e.docx') as z:
            r = etree.fromstring(z.read('word/document.xml')).findall(f'.//{{{M_}}}oMathPara')
    if len(r) != len(eqs):
        raise ValueError(f'{len(eqs)} equations given, {len(r)} converted: check the LaTeX')
    return r


def math_xml(e, size, col, al):
    """Word equation XML -> PowerPoint equation XML with size, colour and Cambria Math"""
    e = copy.deepcopy(e)
    for q in list(e.iter()):
        if isinstance(q.tag, str) and q.tag.startswith('{' + W_ + '}'):
            q.getparent().remove(q)
    rp = lambda i: etree.fromstring(f'<a:rPr xmlns:a="{A_}" lang="en-US" sz="{int(size * 100)}" i="{i}"><a:solidFill><a:srgbClr val="{HEX.get(col, col)}"/></a:solidFill><a:latin typeface="Cambria Math"/><a:ea typeface="Cambria Math"/></a:rPr>')
    for r in e.iter(f'{{{M_}}}r'):
        m = r.find(f'{{{M_}}}rPr')
        sty = m.find(f'{{{M_}}}sty') if m is not None else None
        upright = m is not None and (m.find(f'{{{M_}}}nor') is not None or (sty is not None and sty.get(f'{{{M_}}}val') == 'p'))
        r.insert(0 if m is None else 1, rp(0 if upright else 1))
    for c in e.iter(f'{{{M_}}}ctrlPr'):
        c.append(rp(1))
    jc = e.find(f'{{{M_}}}oMathParaPr')
    if jc is None:
        jc = etree.Element(f'{{{M_}}}oMathParaPr')
        e.insert(0, jc)
    for q in list(jc):
        jc.remove(q)
    etree.SubElement(jc, f'{{{M_}}}jc').set(f'{{{M_}}}val', {'c': 'center', 'l': 'left', 'r': 'right'}[al])
    return e


class Deck2(Deck):
    def __init__(d, title, school=None, lab=None):
        """school, lab: own logo files (default: TUK and AML)"""
        Deck.__init__(d, title, school, lab)
        d._eq = []

    # ---------------------------------------------------------------- slides
    def note(d, title, en, ko, short):
        Deck.note(d, title, en, ko, short)
        t = d.s.notes_slide.notes_text_frame
        t.text = t.text + '\n\n[English] ' + en

    def _drop(d, alt):
        for s in list(d.s.shapes):
            if s._element.find('.//' + qn('p:cNvPr')).get('descr') == alt:
                s._element.getparent().remove(s._element)

    def cover2(d, title, subtitle, info, en, ko):
        """white cover without a photo; draw the main object on it with Map around x 540-890, y 110-290"""
        with tempfile.TemporaryDirectory() as t:
            Image.new('RGB', (16, 9), 'white').save(f'{t}/w.png')
            d.cover(title, subtitle, info, en, ko, photo=f'{t}/w.png')
        d._drop('표지 사진')
        return d

    def contents2(d, items, en, ko):
        """contents ring with an empty middle; draw a small icon with Map around (625, 285), about 170 wide"""
        d.contents(items, en, ko)
        d._drop('아이콘')
        return d

    # ---------------------------------------------------------------- blocks
    def ln(d, *a, **k):
        s = Deck.ln(d, *a, **k)
        for q in s._element.iter(qn('a:effectRef')):
            q.set('idx', '0')  # no soft shadow under lines
        return s

    def head(d, t, x, y, w, col=BLUE, h=28, size=15):
        """pale heading box over a column"""
        return d.box(x, y, w, h, col[0], col[1], t, size, b=True)

    def nums(d, items, x, y, w, step=48, size=14, col=GREY):
        """numbered lines: square with the number + text of 1-2 lines"""
        for i, t in enumerate(items):
            d.box(x, y + i * step, 36, 36, col[0], col[1], str(i + 1), 16, b=True)
            if t:
                d.text(t, x + 48, y + i * step, w - 48, 36, size, an='m')

    def key(d, t, x, y, w, h=44, size=16):
        """the one sentence or rule of the slide, white box with a red edge"""
        return d.box(x, y, w, h, 'wh', 'rd', t, size, lw=2)

    # ---------------------------------------------------------------- equations
    def eq(d, latex, x, y, w, h, size=18, c='bk', al='c', no=None, frame=False, box=None):
        """real equation from LaTeX. frame=True: pale yellow box for the main formula; box=(fill, edge); no = equation number"""
        f = ('FFF9E5', 'BF9000') if frame else box
        s = d.box(x, y, w, h, *f) if f else d.s.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
        tf = s.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = AN.MIDDLE
        tf.margin_left = tf.margin_right = Pt(4)
        tf.margin_top = tf.margin_bottom = 0
        s.name = f'Equation {len(d._eq) + 1}'
        d._eq.append((s._element, latex, size, c, al))
        if no:
            d.text(f'({no})', x + w + 3, y, 34, h, 12, 'gy', an='m')
        return s

    def derive(d, steps, y=102, step=72, size=17):
        """derivation in 2-5 rows: (heading, explanation of 1-2 lines, latex, number or None)"""
        for i, (h, t, tex, no) in enumerate(steps):
            v, (f, l) = y + i * step, PALE[i % 6]
            d.box(45, v, 170, step - 12, f, l, h, 15, b=True, shape=S.ROUNDED_RECTANGLE)
            d.text(t.split('\n'), 232, v, 235, step - 12, 13, an='m')
            d.eq(tex, 470, v, 410, step - 12, size, no=no)

    def formulas(d, items, y=102, step=63, size=16):
        """formula sheet in two columns: (name, latex) or (name, latex, size); 12 fit with step 63"""
        for i, q in enumerate(items):
            x, v = 33 + (i % 2) * 454, y + (i // 2) * step
            d.box(x, v, 165, step - 9, *BLUE, q[0], 13.5, b=True)
            d.eq(q[1], x + 165, v, 275, step - 9, q[2] if len(q) > 2 else size, box=('wh', '2E75B6'))

    def _equations(d):
        if not d._eq:
            return
        for (el, _, size, c, al), src in zip(d._eq, latex_to_omml([q[1] for q in d._eq])):
            e, par = math_xml(src, size, c, al), el.getparent()
            i, fb, p = par.index(el), copy.deepcopy(el), el.find(f'.//{{{A_}}}p')
            fp = fb.find(f'.//{{{A_}}}p')
            for q in list(fp):
                fp.remove(q)
            r = etree.SubElement(fp, f'{{{A_}}}r')
            etree.SubElement(r, f'{{{A_}}}rPr').set('sz', str(int(size * 100)))
            etree.SubElement(r, f'{{{A_}}}t').text = ''.join(e.itertext())  # plain text for other programs
            for q in list(p):
                p.remove(q)
            etree.SubElement(p, f'{{{A14}}}m', nsmap={'a14': A14}).append(e)
            ac = etree.Element(f'{{{MC}}}AlternateContent', nsmap={'mc': MC})
            ch = etree.SubElement(ac, f'{{{MC}}}Choice', nsmap={'a14': A14})
            ch.set('Requires', 'a14')
            par.remove(el)
            ch.append(el)
            etree.SubElement(ac, f'{{{MC}}}Fallback').append(fb)
            par.insert(i, ac)
        d._eq = []

    # ---------------------------------------------------------------- charts
    def _frame(d, g, title, size, alt):
        c = g.chart
        g._element.nvGraphicFramePr.cNvPr.set('descr', alt or re.sub(r'[_^{}]', '', title))
        c.font.size, c.font.name, c.has_title = Pt(size), TNR, bool(title)
        if title:
            put(c.chart_title.text_frame, title, size + 1.5, b=True, al='c', font=TNR)
            c.chart_title.include_in_layout = False
        return c

    def _axis(d, a, t, lim, step, size, fmt, grid):
        a.has_title = bool(t)
        if t:
            put(a.axis_title.text_frame, t, size, al='c', font=TNR)
        if lim:
            a.minimum_scale, a.maximum_scale = lim
        if step:
            a.major_unit = step
        a.format.line.color.rgb = rgb('404040')
        a.tick_labels.font.size = Pt(size)
        if fmt:
            a.tick_labels.number_format, a.tick_labels.number_format_is_linked = fmt, False
        a.has_major_gridlines = grid
        if grid:
            a.major_gridlines.format.line.color.rgb = rgb('E3E3E3')
            a.major_gridlines.format.line.width = Pt(.5)

    def _legend(d, c, legend, size):
        c.has_legend = bool(legend)
        if legend:
            c.legend.position = {'b': LP.BOTTOM, 'r': LP.RIGHT, 't': LP.TOP}[legend]
            c.legend.include_in_layout = False
            c.legend.font.size, c.legend.font.name = Pt(size - .5), TNR

    def xy(d, x, y, w, h, series, xt='', yt='', title='', xl=None, yl=None, xs=None, ys=None, size=10.5, legend='b', xf='General', yf='General', log=False, alt=''):
        """scatter / line chart. series: (name, xs, ys, colour, style)
        style: '-' '--' ':' lines, 'o' 's' points, 'o-' 's--' both; a number after a space = line width or marker size.
        A name that starts with # is not shown in the legend. xl, yl = (min, max); xs, ys = tick step."""
        cd = XyChartData()
        for s in series:
            q = cd.add_series(s[0].lstrip('#'))
            for a, b in zip(s[1], s[2]):
                if a is not None and b is not None and a == a and b == b:
                    q.add_data_point(float(f'{float(a):.6g}'), float(f'{float(b):.6g}'))
        c = d._frame(d.s.shapes.add_chart(CT.XY_SCATTER_LINES_NO_MARKERS, Pt(x), Pt(y), Pt(w), Pt(h), cd), title, size, alt)
        d._axis(c.category_axis, xt, xl, xs, size, xf, False)
        d._axis(c.value_axis, yt, yl, ys, size, yf, True)
        c.category_axis.tick_label_position = c.value_axis.tick_label_position = TL.LOW
        c.category_axis.crosses = AX.MINIMUM  # y axis at the left edge, not in the middle
        d._legend(c, legend, size)
        for p, s in zip(c.plots[0].series, series):
            st, _, n = s[4].partition(' ')
            mark, dash, n = st.strip('-:'), st.lstrip('os'), float(n or 0)
            p.smooth = False
            if dash:
                p.format.line.color.rgb = rgb(s[3])
                p.format.line.width = Pt(n if n and not mark else 2)
                p.format.line.dash_style = {'-': MSO_LINE.SOLID, '--': MSO_LINE.DASH, ':': MSO_LINE.ROUND_DOT}[dash]
            else:
                p.format.line.fill.background()
            p.marker.style = {'o': MK.CIRCLE, 's': MK.SQUARE, '': MK.NONE}[mark]
            if mark:
                p.marker.size = int(n or 6)
                p.marker.format.fill.solid()
                p.marker.format.fill.fore_color.rgb = p.marker.format.line.color.rgb = rgb(s[3])
        if legend:
            for i in reversed([i for i, s in enumerate(series) if s[0].startswith('#')]):
                c.legend._element.insert(1, parse_xml(f'<c:legendEntry {CNS}><c:idx val="{i}"/><c:delete val="1"/></c:legendEntry>'))
        if log:
            c.category_axis._element.find(qn('c:scaling')).insert(0, parse_xml(f'<c:logBase {CNS} val="10"/>'))
        return c

    @staticmethod
    def limit(lo, hi, x0, x1, name='limit', col=GR):
        """dashed limit lines as chart series: xy(..., series + d.limit(-10, 10, 0, 1000))"""
        r = [(name, [x0, x1], [hi, hi], col, '-- 1.75')]
        return r if lo is None else r + [('#' + name, [x0, x1], [lo, lo], col, '-- 1.75')]

    def bar(d, x, y, w, h, cats, series, yt='', title='', yl=None, ys=None, size=10.5, legend='b', kind='c', fmt='0', labels=True, gap=60, overlap=None, xt='', alt=''):
        """bar chart. series: (name, values, colour); None = no bar. kind: c = side by side, s = stacked, h = horizontal"""
        cd = CategoryChartData()
        cd.categories = cats
        for n, v, _ in series:
            cd.add_series(n, [None if q is None else float(f'{float(q):.6g}') for q in v])
        c = d._frame(d.s.shapes.add_chart({'c': CT.COLUMN_CLUSTERED, 's': CT.COLUMN_STACKED, 'h': CT.BAR_CLUSTERED}[kind], Pt(x), Pt(y), Pt(w), Pt(h), cd), title, size, alt)
        d._axis(c.category_axis, xt, None, None, size, None, False)
        d._axis(c.value_axis, yt, yl, ys, size, 'General', True)
        c.category_axis.tick_label_position = TL.LOW
        if kind == 'h':  # first row at the top, numbers at the bottom; put the unit in the title, not in yt
            c.category_axis.reverse_order, c.value_axis.tick_label_position = True, TL.HIGH
        pl = c.plots[0]
        pl.gap_width, pl.overlap = gap, 100 if kind == 's' else overlap or 0
        d._legend(c, legend, size)
        for p, s in zip(pl.series, series):
            p.format.fill.solid()
            p.format.fill.fore_color.rgb = rgb(s[2])
            p.invert_if_negative = False
        if labels:
            pl.has_data_labels = True
            q = pl.data_labels
            q.show_value, q.number_format, q.number_format_is_linked = True, fmt, False
            q.font.size, q.font.name = Pt(size - .5), TNR
            q.position = DL.CENTER if kind == 's' else DL.OUTSIDE_END
            if kind == 's':
                q.font.color.rgb, q.font.bold = rgb('wh'), True
        return c

    # ---------------------------------------------------------------- finish
    def finish(d):
        """equations, then a_{b} and a^{2} -> real subscript / superscript in text, tables and charts"""
        d._equations()

        def fix(root):
            for r in list(root.iter(f'{{{A_}}}r')):
                t = r.find(f'{{{A_}}}t')
                if t is None or not re.search(r'[_^]\{', t.text or ''):
                    continue
                par = r.getparent()
                i = par.index(r)
                par.remove(r)
                for s in reversed([s for s in re.split(r'([_^]\{[^}]*\})', t.text) if s]):
                    n, m = copy.deepcopy(r), s[:2] in ('_{', '^{')
                    n.find(f'{{{A_}}}t').text = s[2:-1] if m else s
                    if m:
                        q = n.find(f'{{{A_}}}rPr')
                        if q is None:
                            q = etree.Element(f'{{{A_}}}rPr')
                            n.insert(0, q)
                        q.set('baseline', '-25000' if s[0] == '_' else '30000')
                    par.insert(i, n)
        for s in d.p.slides:
            fix(s._element)
            for r in s.part.rels.values():
                if r.reltype.endswith('/chart'):
                    fix(r.target_part._element)

    def save(d, pptx, **k):
        d.finish()
        Deck.save(d, pptx, **k)


class Map:
    """Drawing with own units (y up). m = Map(d, x0, y0, k): origin at x0, y0 on the slide, k points per unit."""

    def __init__(m, d, x0, y0, k):
        m.d, m.x0, m.y0, m.k, m.made = d, x0, y0, k, []

    def p(m, x, y):
        return m.x0 + x * m.k, m.y0 - y * m.k

    def _add(m, s):
        m.made.append(s)
        return s

    def poly(m, pts, fill='DCE6F5', edge='404040', w=.75):
        return m._add(m.d.poly([m.p(*q) for q in pts], fill, edge, w))

    def rect(m, x, y, w, h, fill='BFBFBF', edge='404040', t=None, size=12):
        """x, y = lower left corner"""
        a = m.p(x, y + h)
        return m._add(m.d.box(a[0], a[1], w * m.k, h * m.k, fill, edge, t, size, lw=.75))

    def oval(m, x, y, r, fill='wh', edge='bk', w=1.5):
        a = m.p(x - r, y + r)
        return m._add(m.d.box(a[0], a[1], 2 * r * m.k, 2 * r * m.k, fill, edge, lw=w, shape=S.OVAL))

    def line(m, a, b, c='bk', w=1.5, **k):
        return m._add(m.d.ln(*m.p(*a), *m.p(*b), c, w, head=False, **k))

    def arrow(m, a, b, c='rd', w=2.5, **k):
        return m._add(m.d.ln(*m.p(*a), *m.p(*b), c, w, **k))

    def text(m, t, x, y, w=120, size=12, c='bk', al='c', b=False, h=16):
        """x, y = middle of the text (al='l' / 'r': left / right end); w in points"""
        a = m.p(x, y)
        return m._add(m.d.text(t, a[0] - {'c': w / 2, 'l': 0, 'r': w}[al], a[1] - h / 2, w, h, size, c, b, al, 'm'))

    def group(m, name):
        """one object that can be moved as a whole; its parts stay editable"""
        g = m.d.s.shapes.add_group_shape(m.made)
        g.name = name
        return g
