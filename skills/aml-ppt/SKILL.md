---
name: aml-ppt
description: Make PowerPoint presentations in the AML lab style (한국공학대학교 AI Mechatronics Laboratory) - blue corner slashes, TUK and AML logos, ✓ lines, purple photo labels, red boxes, Times New Roman tables and plots - together with a full Korean or English speaking script in the notes and in Word. Use this for any PPT, slides, deck, 발표자료, 발표 대본, lab seminar, conference talk or progress report, also when the user only says "make a ppt" or "add the script", or says that a deck "looks like AI".
---

# AML lab PowerPoint style + speaking script

The goal is a deck that looks like a careful researcher made it by hand: plain white pages, real photos, dense real-data plots, tables, and short ✓ lines that explain each figure.

## What gives an "AI look" - leave these out
Coloured banner across the page, rows of equal cards, giant number tiles, slogans as titles, icon circles, soft shadows, pastel gradients, one tiny chart on an empty page. Readers notice these as machine-made at once.

## Workflow
1. **Ask for or find the basics**: presenter name, lab, event, date, talk length, language. Do not guess names. For another lab or school, use their logo files: `Deck(title, school='logo1.png', lab='logo2.png')`.
2. **Collect the material.** Results files, photos and earlier decks of the user. Copy pictures out of their decks from a temporary copy; do not change their originals. Take every number from a file, not from memory. If something is unknown (a unit, a sensor position, a supervisor's name), say so on the slide or ask.
3. **Draw the figures first**, in English, with `scripts/figstyle.py`. Prefer several subplots per figure, (a) (b) (c) titles, all data points visible, one fixed colour per group in the whole deck. Look at every PNG for overlapping labels.
4. **Write the deck** as a Python script that uses `scripts/deck.py`. `references/layouts.md` lists all functions, sizes and page recipes; `scripts/example.py` is a small working deck to copy from. Write the speech of each slide in the same call, so slide and speech agree.
5. **Save under a new name** when a version exists already (`..._v2.pptx`).
6. **Render and look at every slide**, fix, render again. Then make the Word script with `scripts/script_doc.py`, which uses the rendered pictures.
7. **Check** the numbers on slides and in the script against the result files with code, and give the user both files.

## Slide rules
- 16:9. Title = blue number + English section name (`01 Background`); the grey subtitle says what this slide shows. The frame comes from `deck.py`; do not move the logos.
- One figure or table (or a pair) fills most of the page, with a centred `< English caption >`. Below or beside it 2-3 ✓ lines in Korean ending in ~함 / ~됨 / ~임, 13-16 pt. For an English deck use short English phrases.
- Mark the important words: `**bold**`, `!!red bold!!`. One or two per line is enough. Put a red outline around the row or plot that matters.
- Photos get purple labels with white text and arrows; the main object gets a red one. Use the user's own photos.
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
Short and simple: what was made, the talk time, and what the user must check (unknown values, simulated data, names, example pictures).
