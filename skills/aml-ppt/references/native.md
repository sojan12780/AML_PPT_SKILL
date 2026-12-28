# native.py reference: editable charts, equations, drawings

```python
import sys; sys.path.insert(0, r'<this skill>/scripts'); from native import *
d = Deck2('File title')          # other logos: Deck2('Title', school='a.png', lab='b.png')
# has everything of deck.py (layouts.md) plus the calls below
d.save('out.pptx', ...)          # converts equations and sub/superscripts, then saves
```
Contents: slides, text, equations, charts, drawings, sizes, common problems.

## Slides
| Call | Use |
|---|---|
| `d.cover2([line1,line2], subtitle, [lab,name,date], en, ko)` | white cover without the robot picture; then draw the main object at about x 540-890, y 110-290. Use for topics that are not about the robot |
| `d.contents2([...], en, ko)` | ring with an empty middle; draw a small icon around (625, 285), about 170 wide |

`cover`, `contents`, `new`, `end` are as in layouts.md. The notes get the Korean text and the English line.

## Text
`x_{0}`, `mm^{2}` work in text, tables, chart titles and axis titles (not in legends or category names: PowerPoint shows these as plain text, so write "F0" or words there). In an f-string write `x_{{0}}`. Close bold before or after the whole symbol: `**x_{0} = 5 mm**`.

| Call | Use |
|---|---|
| `d.head(text, x,y,w, BLUE)` | pale heading over a column. Colours: `BLUE PURPLE GREEN YELLOW RED GREY` |
| `d.nums([..], x,y,w, step=48)` | numbered lines with grey squares, 1-2 lines each |
| `d.key(text, x,y,w, h=44)` | the one rule of the slide, red edge |

## Equations
| Call | Use |
|---|---|
| `d.eq(latex, x,y,w,h, size=18, no='3', frame=False, box=None)` | one equation; `frame=True` = pale yellow box; the number stands 3 pt right of the box and needs 37 pt |
| `d.derive([(head, explanation, latex, no),..], y=102, step=72)` | derivation in 2-5 rows |
| `d.formulas([(name, latex) or (name, latex, size),..])` | formula sheet, 12 fit |

Use raw strings: `r'\frac{a}{b}'`. Plain LaTeX that pandoc knows; no `\begin{align}`: use one `eq` per line. Equations do not shrink by themselves. Guide for the height: one line 34, fraction 46-50 at size 16-17, sum or root over a fraction 56 at size 12.5. The size of an equation inside a 54 high box: 16, with a root over a sum 10.5.

## Charts
```python
d.xy(33, 98, 440, 290,
     [('calculated', x, y, B, '- 2.25'), ('measured', xm, ym, OR, 'o 6'), ('#peak', [3], [9], '000000', 's 7')]
     + d.limit(-10, 10, 0, 100, 'limits'),            # dashed green lines; lo=None for one line
     'Distance x_{0} (mm)', 'Force (N)', '(a) Title', (0, 100), (-20, 20), 20, 5)
d.bar(520, 98, 400, 245, ['A', 'B'], [('first', [1, 2], B), ('second', [3, None], OR)], 'Load (N)', 'Title', (0, 4), 1)
```
- Style: `'-'`, `'--'`, `':'` lines; `'o'`, `'s'` points; `'o-'`, `'s--'` both. The number is the line width, or the marker size when there is a marker.
- A name that starts with `#` stays out of the legend. `None` and NaN points are left out.
- Give limits and steps yourself; the automatic ones differ between charts that should be compared. `log=True` = logarithmic x axis (limits as powers of ten, step None).
- `bar` kinds: `'c'` side by side, `'s'` stacked, `'h'` horizontal (first row at the top; put the unit into the title, leave `yt` empty). Labels: `fmt='0.0'`, with sign `'+0.0;−0.0;0.0'`, `labels=False` = none. For horizontal bars take limits a bit wider than the longest bar, or its label runs into the row names.
- Pass enough points: every point for curves with a bend (60-160 are fine). Too few give visible corners.
- `alt='...'` describes the chart for screen readers; without it the title is used.

## Drawings
```python
m = Map(d, 480, 275, 1.6)                    # origin at (480,275) on the slide, 1.6 pt per unit, y up
m.poly([(0,0),(10,0),(5,8)], 'DCE6F5'); m.rect(-5,-2,20,2,'BFBFBF',t='base'); m.oval(0,0,3)
m.line((0,0),(5,5), B); m.arrow((0,-10),(0,0)); m.text('F_{b}', 0,-13, 60, 13, RD)
m.group('Machine')                            # optional: moves as one object
```
Colours of drawings: moving part `DCE6F5`, fixed part `BFBFBF` or `D9D9D9`, air or fluid `6FA8D6`, forces red up and purple down, edge `404040` 0.75 pt. Text position is the middle of the text; `w` is in points. Write "not to scale" in the caption when it is not.

## Sizes that work
- Two charts: `xy(33,98,440,290)` and `xy(487,98,440,290)`, caption y 390, lines from y 418.
- Two charts + table: height 205-215, table y 308-315, lines from y 440.
- Three charts: width 290, step 302, height 250-265.
- Chart + equations: chart `(33,98,440,265)` twice, caption 365, equations y 384 (h 42), lines y 432.
- Drawing left + chart right: `Map` origin near (240-262, 250), chart `(520,98,400,245)`, lines from y 385 at size 15.
- Three columns with headings: x 33, 335, 637, width 290, heading y 104, lines from y 146.
- Lines end above y 495 on the left (logo) and x 790 on the right (slash).

## Common problems in the first render
- A caption wraps to two lines: about 75 letters fit in 460 pt, 145 in 894 pt.
- An axis title touches the numbers of a low chart: shorten it to the unit ("Pressure (bar)").
- A label covers a curve or a force arrow: move it to an empty corner and add a thin arrow.
- An equation is higher than its box: smaller size or more height; `render.ps1` cannot detect this, so look at each one.
- "2-4 bar" breaks at the dash: write "2 to 4 bar".
- The last ✓ line wraps into the table below: shorten the text rather than the font (body text 13 pt or more).
- Text only on a page with much empty space: add a drawing or put two slides together.
