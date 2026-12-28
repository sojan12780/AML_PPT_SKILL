"""Checks a finished deck: python check.py <deck.pptx> [source.md source.csv source.json ...]
Counts the editable parts, finds left-over markup, objects outside the page and missing notes.
With source files: lists numbers on the slides that are not in any source (look at each one)."""
import re, sys
from pathlib import Path
from pptx import Presentation
from pptx.util import Pt
from pptx.oxml.ns import qn
from lxml import etree
p = Presentation(sys.argv[1])
n = dict(chart=0, table=0, picture=0, equation=0, shape=0)
bad, text = [], ''


def walk(shapes):
    for s in shapes:
        if s.shape_type == 6:
            yield from walk(s.shapes)
        else:
            yield s


for i, s in enumerate(p.slides, 1):
    n['equation'] += sum(1 for _ in s._element.iter('{http://schemas.openxmlformats.org/officeDocument/2006/math}oMathPara'))
    for q in walk(s.shapes):
        n['chart'] += q.has_chart
        n['table'] += q.has_table
        n['picture'] += q.shape_type == 13
        n['shape'] += q.shape_type in (1, 5)
        if q.left < -Pt(2) or q.top < -Pt(2) or q.left + q.width > Pt(962) or q.top + q.height > Pt(542):
            bad.append(f'slide {i}: {q.name} is outside the page')
        if q.has_text_frame:
            text += q.text_frame.text + '\n'
        if q.has_table:
            text += '\n'.join(' | '.join(c.text_frame.text for c in r.cells) for r in q.table.rows) + '\n'
    t = '\n'.join(e.text or '' for e in s._element.iter(qn('a:t')))
    m = re.search(r'[_^]\{|\*\*\S|!!\S|\[\[|\bnan\b', t)
    if m:
        bad.append(f'slide {i}: left-over markup or empty value near "{t[max(0, m.start() - 15):m.end() + 15]!r}"')
    if not s.has_notes_slide or len(s.notes_slide.notes_text_frame.text) < 30:
        bad.append(f'slide {i}: no speaker notes')
print(len(p.slides), 'slides:', ', '.join(f'{v} {k}s' for k, v in n.items()))
if len(sys.argv) > 2:
    num = lambda t: {v.replace(',', '') for v in re.findall(r'(?<![\w.])\d[\d,]*(?:\.\d+)?', t.replace('{,}', ''))}
    src = set().union(*(num(Path(f).read_text(encoding='utf8')) for f in sys.argv[2:]))
    print('numbers that are not in the sources:', sorted(num(text) - src, key=lambda v: float(v or 0)))
print('\n'.join(bad) or 'no problems found')
sys.exit(bool(bad))
