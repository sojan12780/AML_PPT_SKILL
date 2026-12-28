---
name: aml-ppt
description: Make PowerPoint presentations in the AML lab style (한국공학대학교 AI Mechatronics Laboratory) - blue corner slashes, TUK and AML logos, ✓ lines, purple photo labels, red boxes, Times New Roman tables and charts - where everything stays EDITABLE in PowerPoint (real charts, real equations, tables, drawings made of shapes), together with a full Korean or English speaking script in the notes and in Word. Use this for any PPT, slides, deck, 발표자료, 발표 대본, lab seminar, conference talk, progress report or "make this report into a ppt", also when the user only says "make a ppt" or "add the script", or says that a deck "looks like AI".
---

# AML lab PowerPoint style + speaking script (version 2)

The goal is a deck that looks like a careful researcher made it by hand: plain white pages, real photos, dense real-data plots, tables, and short ✓ lines that explain each figure.

Version 2 makes every part editable, so a comment such as "change this axis" or "fix this symbol" can be done in PowerPoint without running Python again.

## Editable or picture?
| Content | Make it as |
|---|---|
| Curves, points, bars up to a few hundred points per series | real chart: `d.xy`, `d.bar` |
| Formulas | real equation from LaTeX: `d.eq`, `d.derive`, `d.formulas` |
| Machine sections, force sketches, flow of a process | shapes: `Map`, `d.poly`, `d.chain` |
| Numbers | table: `d.tab` |
| Photos, colour maps, raw signals with thousands of points, histograms with overlapping colours | picture with `figstyle.py`; say in the caption or the reply that it is a picture |

Do not mix both looks for the same kind of plot in one deck.

## What gives an "AI look" - leave these out
Coloured banner across the page, rows of equal cards, giant number tiles, slogans as titles, icon circles, soft shadows, pastel gradients, one tiny chart on an empty page. Readers notice these as machine-made at once.

## Workflow
1. **Ask for or find the basics**: presenter name, lab, event, date, talk length, language. Do not guess names. For another lab or school, use their logo files: `Deck(title, school='logo1.png', lab='logo2.png')`.
2. **Collect the material.** Results files, photos and earlier decks of the user. Copy pictures out of their decks from a temporary copy; do not change their originals. Take every number from a file, not from memory. If something is unknown (a unit, a sensor position, a supervisor's name), say so on the slide or ask.
3. **Plan the deck as a list of questions**, one per slide, and choose for each the chart, drawing, equation or table that answers it. Keep one colour per group in the whole deck (`B OR GR RD PU` in `native.py`). Draw the main object of the talk once as a function and use it again on the cover, in the contents ring and in the explanations; this ties the deck together.
4. **Write the deck** as a Python script with `Deck2` from `scripts/native.py` (needs python-pptx and pandoc). Read `references/native.md` for the editable parts and `references/layouts.md` for the frame, tables and ready-made slides. `scripts/example_native.py` is a small working deck to copy from; `scripts/example.py` shows a deck with matplotlib pictures. Read numbers from the result files inside the script. Write the speech of each slide in the same call, so slide and speech agree.
5. **Save under a new name** when a version exists already (`..._v2.pptx`).
6. **Render and look at every slide**: `scripts/render.ps1` (Windows with PowerPoint; also lists text that is too high for its box; for Mac and Linux see `layouts.md`), then `scripts/contact.py` for sheets with six slides. Fix, render again into a new folder. Usual overlaps are listed at the end of `references/native.md`. LibreOffice may show equations as plain text; PowerPoint shows the real ones.
7. **Check with code**: `python scripts/check.py deck.pptx <source files>` counts the editable parts, finds left-over markup and missing notes, and lists numbers that are not in the source files.
8. **Give the user the pptx**, and the Word script (`scripts/script_doc.py`, uses the rendered pictures) when they want to practise the talk or ask for the script.

## Slide rules
- 16:9. Title = blue number + English section name (`01 Background`); the grey subtitle says what this slide shows. The frame comes from `deck.py`; do not move the logos.
- One figure or table (or a pair) fills most of the page, with a centred `< English caption >`. Below or beside it 2-3 ✓ lines in Korean ending in ~함 / ~됨 / ~임, 13-16 pt. For an English deck use short English phrases.
- Mark the important words: `**bold**`, `!!red bold!!`. One or two per line is enough. Put a red outline around the row or plot that matters.
- Photos get purple labels with white text and arrows; the main object gets a red one. Use the user's own photos.
- Explanations with mathematics: first a drawing, then the equation in a pale yellow box (`frame=True`) with its number, then a worked example with real numbers. Define each symbol once in a table. Write x_{0} and mm^{2} in any text; they become real subscripts.
- Put the one rule or finding of a slide in a white box with a red edge (`d.key`), at most one per slide.
- Early in a long deck, give "The Answer in One Page": a drawing, one chart and 3-5 ✓ lines with the main numbers.
- System diagrams: dark purple boxes with thin arrows, dashed grey groups. Process: coloured rounded boxes with grey arrows.
- Tables: grey header, light first column, black lines, Times New Roman, 12-13 pt.
- Change the layout from slide to slide: figure on top, figure left + table right, table only, photo + ✓ lines.
- State limits honestly on their own slide (`stairs`), and write "simulated" in the figure and "모의" in the text when data is not measured.

## Usual order
Cover → CONTENTS ring → 01 Background, Motivation → 02 Objectives, Related Studies → 03 Experimental Method, Data Acquisition → 04-08 Results, one question per section → Recommended Method → Limitations → 09 Future Plan (schedule, expected result, pass rules) → 10 Conclusion, road map → 감사합니다 → Appendix (all numbers, references). Lab seminar 15-20 slides, conference 12-20; more only when the user asks for detail.

## Speaking script
The text is read aloud, sometimes by a non-native speaker, so keep it easy to say.
- Formal spoken Korean (~습니다), short sentences, 4-8 per slide. Start with "안녕하십니까. 저는 (소속)의 (이름)입니다." and end with "이상으로 발표를 마치겠습니다. 감사합니다."
- Explain the figure in order: what it is, what the axes and colours mean, where to look, what it means, then a bridge to the next slide. Do not only read the ✓ lines.
- Write units the way they are spoken (밀리초, 퍼센트).
- `en` = one simple English line with the main idea. `short=True` marks slides for a short talk (about 40-50 % of them).
- Add `readings` (how to say signs and numbers) and `qa` (5-8 likely questions with honest answers).
- Times are calculated from 270 letters a minute. Say that they are calculated.

## Reply
Short and simple: what was made, what is editable and how (chart: right-click > Edit Data; equation: click it), what is only a picture, the talk time, and what the user must check (unknown values, simulated data, names, example pictures).
