# IPHC Slide Generator

Turns a church's weekly **order-of-service PDF** into ready-to-project **PowerPoint slides** for EasyWorship, in one drag-and-drop step.

Built for the projection team at International Prayer House Chapel (IPHC), Ghana. Before this tool, the team copied sections of the PDF into slides by hand every week. Now they drop the PDF onto the program and get the slides in seconds, always in the same style.

## What it does

Drop the PDF in and you get **two** decks next to it:

| File | Slides |
|---|---|
| `<name>_Prayer_Points.pptx` | Title slide (from "Sermon of the Week"), a "Prayer Points for the Week" heading, and one slide per prayer point with its Bible verse |
| `<name>_Confessions.pptx` | A "Confessions for the Week" heading and the confession slides |

**Prayer points deck**

![Prayer points preview](docs/preview-prayer-points.png)

**Confessions deck**

![Confessions preview](docs/preview-confessions.png)

*(Previews are made from the demo files in `samples/` and drawn with a substitute font; real output uses Tahoma, as set by the template.)*

## How it works

1. **Reads the PDF** with `pypdf` and splits it into sections (sermon of the week, prayer points, confessions).
2. **Cleans the text.** Order-of-service PDFs have quirks: words split in two ("ch urch"), odd spacing, stray characters. A word list built from the Bible text repairs them, and a `corrections.txt` file lets the team add their own fixes without touching code.
3. **Finds each Bible reference** ("Ps.91:11-12", "I Cor. 15:58", "Jn 3:16" and similar), works out the book from the abbreviation, and fills in the verse from an offline KJV file (downloaded once on first run).
4. **Builds the slides by cloning the template deck.** Every output slide is a copy of the matching template slide (background, fonts, colours, red box), with only the words replaced, so the look cannot drift.
5. **Fits the text.** Font sizes are chosen from measured Tahoma character widths so long prayers and verses shrink to fit, and long confessions are split into several balanced slides.
6. **Warns about anything suspicious** (stray underscores, split words, unrecognised verse references, missing verses) so it can be fixed before Sunday.

## Quick start (Python)

Requires Python 3.9+.

```bash
pip install -r requirements.txt
python src/iphc_slide_generator.py samples/demo_order_of_service.pdf samples/Demo_Template.pptx
```

The two `.pptx` files appear next to the PDF. The second argument is optional; without it the program looks for a `.pptx` with "template" in its name next to the script.

## Using it every week (Windows)

- **Without installing the program:** drag the PDF onto `scripts/Make_Slides.bat`.
- **As a single `.exe`:** run `scripts/build_exe.bat` once. Put your template `.pptx` in the `dist` folder next to `IPHC_Slide_Generator.exe`, then drag each Sunday's PDF onto the `.exe`.

In EasyWorship, import the `.pptx` files (EasyWorship needs Microsoft PowerPoint installed to import them).

## Using your own template

The template deck decides the look. It needs these slide styles (the program finds them by their content, in any order):

- a title slide (with a small rule shape and two text boxes)
- a "PRAYER POINTS / FOR THE WEEK" heading
- a prayer-point slide (a body box and a scripture box)
- a "CONFESSIONS / FOR THE WEEK" heading
- a confession slide (one text box)

`samples/Demo_Template.pptx` is a working example.

## Fixing text from the PDF

Add lines to `corrections.txt` (next to the program) in the form `wrong text => right text`. They are applied every time.

## Project layout

```
src/        the program and corrections.txt
scripts/    Windows helpers (run without installing, build the .exe)
samples/    a made-up demo PDF and a plain template to try it with
docs/       preview images
```

## Challenges and what I learned

- **Keeping the look identical.** My first approach drew slides from scratch and the style drifted (lost backgrounds, wrong colours). Cloning the template's own slides and swapping only the words fixed that for good.
- **Messy PDF text.** PDF extraction splits words ("ch urch"), leaves stray characters and loses indentation. I added a Bible-derived word list to rejoin split words, a user-editable corrections file, and warnings for anything that still looks wrong.
- **Bible references in every spelling.** The bulletin writes "Ps.91", "I Cor.", "Jn." and so on. A fixed lookup table kept missing cases, so the reader now parses the number, the abbreviation and the chapter and verse separately and falls back to matching a unique book-name prefix.
- **Fitting text without the font.** The program can run on a PC without Tahoma, so font sizes are computed from measured character widths and a safety margin instead of rendering the text.
- **Design for non-technical users.** One drag-and-drop action, two decks out, clear plain-language warnings, and nothing to configure week to week.

## Notes

- Built around one church's order-of-service layout; a different bulletin format would need the parsing rules in `parse_bulletin` adjusted.
- Bible text is the King James Version, from the open-source [thiagobodruk/bible](https://github.com/thiagobodruk/bible) data.
- Built with `pypdf` and `python-pptx`.

## License

MIT, for the code. The church's real template and order-of-service PDFs are not included.
