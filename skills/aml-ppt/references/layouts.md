# deck.py reference (points, slide 960 x 540)

These calls work the same in `Deck2` (version 2). For editable charts, equations and drawings see `native.md`.

Content area: x 33-927, y 98-495. Bottom-left logo starts at y 506, bottom-right slash covers x 796-847 from y 508.

```python
import sys; sys.path.insert(0, r'<this skill>/scripts'); from deck import *
d = Deck('File title')                      # TUK and AML logos
d = Deck('File title', school='a.png', lab='b.png')   # other logos
```

## Slides
| Call | Use |
|---|---|
| `d.cover([line1,line2], english_subtitle, [lab,name,date], en, ko, photo=None)` | cover; own photo should be 16:9 with the object on the right |
| `d.contents(['Background\n& Objectives',...], en, ko)` | ring, 4-8 items |
| `d.new('01','Background','Subtitle', en, ko, short=False)` | every content slide |
| `d.end('한국공학대학교 AML 연구실  이름', en, ko)` | 감사합니다 |
| `d.save('out.pptx', readings=[...], qa=[...], title=..., who=...)` | writes the pptx and `out_script.json`, prints the talk time |

`en` = one English line, `ko` = the full spoken text (goes to the notes and the Word file).

## Blocks
| Call | Notes |
|---|---|
| `d.ul([..], x,y,w,h, size=13, after=6)` | ✓ lines. `**bold**`, `!!red!!`, `[[blue]]` |
| `d.fig(path, caption, x=33,y=98,w=894,h=345)` | fits the picture, adds the caption, returns its rectangle (x,y,w,h) for red boxes |
| `d.img(path,x,y,w=,h=,alt='',border=None)`, `d.cap(text,x,y,w)` | photo and `< caption >` |
| `d.lab(text,x,y,w,h=20,f='pu')`, `d.out(x,y,w,h,c='rd')`, `d.ln(x1,y1,x2,y2,c='pu')` | label box, outline, arrow (`head=False`, `tail=True`, `dash='dash'`) |
| `d.tab(x,y,w,[(head,width),..], rows, rh=26, hh=26, size=12, best=None, left=(), merge=())` | table; `best` = blue row index, `left` = left-aligned columns, `merge` = (r1,c1,r2,c2) with header = row 0 |
| `d.box(x,y,w,h,fill,line,text,size,...)` | any box; `shape=S.ROUNDED_RECTANGLE`; list of `(text, dict(size=,b=,c=))` for mixed lines |
| `d.text(text,x,y,w,h,size,c,b,al,an)` | plain text |
| `d.chain(['데이터 수집\n(3일)',..], y)` | coloured process boxes, up to 6 |
| `d.goals([(head,detail),..])` | numbered objectives, up to 4, ends near y 350 |
| `d.stairs([(problem,solution),..])` | limitations, up to 5, ends near y 420 |
| `d.timeline([(head,[l1,l2]),..], y=372)` | road map, 3-5 points |

Colours: `bk wh bl(0066FF) tb(0070C0) rd dr gy pu(7030A0) lg hd tx` or any hex. Diagram boxes: `7A1F6E` (normal), `C00000` (main object), white text.

## Sizes that work
- Wide figure (12.4 x 5.5 in) + 2 ✓ lines: `fig(h=338)`, lines at y 460, size 13, after 3.
- Wide figure + 3 ✓ lines: `fig(h=310)`, lines at y 436, size 13.5, after 4.
- Figure left + table and lines right: `fig(x=33,y=100,w=560,h=345)`, table at x 615 w 312, lines under it.
- Table only: y 106, row height 30-37, size 12.5-13, then the caption, then 2-3 lines at size 14.
- Portrait photo left: `img(x=33,y=100,h=372)`, text from x 350.
- Three sketches or panels: width 270, step 300, from x 45.
- Test schedule: one `box` per half day, orange = action, grey = rest, blue = other test, red outline around the main part.

A red box on a plot: `x,y,w,h=d.fig(...)`, then `d.out(x+w*.1, y+h*.2, w*.3, h*.4)` and check it in the rendered picture.

## Render and script
```
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/render.ps1 "<deck.pptx, full Windows path>" "<empty folder>"
python scripts/script_doc.py <deck>_script.json <folder with pictures> <out.docx> [folder of python-docx]
```
render.ps1 needs Windows with PowerPoint, exports 1280x720 PNGs and closes only its own file. Use a new empty folder each time, or old pictures of removed slides stay. Paths must be plain Windows paths, not `/c/...`. On Mac or Linux use LibreOffice: `soffice --headless --convert-to pdf deck.pptx`, then `pdftoppm -png -r 100 deck.pdf slide`.

script_doc.py needs python-docx. If it is not installed, `pip install --target <temporary folder> python-docx` and give that folder as the last argument; this leaves the user's Python unchanged.

## Pictures in assets/
`tuk.jpg`, `aml.png` logos; `cover.jpg` drawn robot cover (give your own photo with `photo=`); `end.jpg` last page; `robot_icon.png` ring icon (own one: `icon=`). There are no equipment photos: use your own. For a conference logo use only a file the user gives.
