<img src="icon.png" width="96" alt="PDF Notes Maker icon">

# PDF Notes Maker

**Turns lecture slides into pages with space for your own notes.**

Give it a PDF of slides, or a whole folder of them. You get a new document where every slide has an empty "Notes / Observations" area next to it or below it.

![A slide on the left and an empty notes area on the right](example.png)

## Two kinds of output

| | PDF | Word / Pages |
| --- | --- | --- |
| **Good for** | Printing, or writing by hand on a tablet | Typing notes on the computer |
| **Layout** | A4 landscape: slide left, notes right | A4 portrait: slide on top, notes below |
| **Slide quality** | Original vector content, sharp at any zoom | High-resolution image |
| **Result** | `lecture_notes.pdf` | `lecture_notes.docx` |

The new file is saved next to the original, and the original is never changed. Running it again replaces the earlier `_notes` file, so **rename a `.docx` you have typed in before converting the same PDF again**.

## Using the app

1. Open **PDF Notes Maker**.
2. Choose the output: PDF or Word / Pages.
3. Choose one PDF or a folder.
4. A summary appears and Finder shows the result.

## Requirements

- macOS on Apple Silicon
- Python 3.11 from [python.org](https://www.python.org/downloads/) (the app looks for it in `/Library/Frameworks/Python.framework/Versions/3.11`)

```bash
/Library/Frameworks/Python.framework/Versions/3.11/bin/python3 -m pip install -r requirements.txt
./build.sh
open "dist/PDF Notes Maker.app"
```

## Command line

The two scripts also work without the app:

```bash
python3 pdf_notes_maker.py "lecture 1.pdf"       # PDF output
python3 pdf_notes_to_pages.py "folder of slides" # Word / Pages output
```

Layout options such as margins, the slide/notes split and an optional squared-paper background (`NOTES_STYLE = "grid"`) are constants at the top of each script.

## Files

| File | Purpose |
| --- | --- |
| `pdf_notes_maker.py` | Makes the PDF version (PyMuPDF) |
| `pdf_notes_to_pages.py` | Makes the Word / Pages version (PyMuPDF + python-docx) |
| `app/launcher` | The dialogs you see when opening the app |
| `build.sh` | Puts everything together into a macOS app |
