#!/usr/bin/env python3
"""
pdf_notes_maker.py

Turns presentation-style PDFs into note-taking PDFs.

For every page of an input PDF, this script creates a new A4-landscape page
that contains the original slide on the left (kept as real vector/PDF
content, not a rasterized image, so text stays sharp) and a blank
"Notes / Observations" area with ruled lines on the right.

------------------------------------------------------------------------
INSTALLATION
------------------------------------------------------------------------
This script requires PyMuPDF:

    pip install pymupdf

------------------------------------------------------------------------
USAGE
------------------------------------------------------------------------
Process a single PDF file:

    python pdf_notes_maker.py "lecture 1.pdf"

Process every PDF in a folder (non-recursive):

    python pdf_notes_maker.py "/path/to/my slides"

The output file is written next to the original, e.g.:

    lecture 1.pdf  ->  lecture 1_notes.pdf

The original file is never modified or overwritten. Files that already
end in "_notes.pdf" are skipped so re-running the script is safe.
"""

import sys
import os
import glob

import fitz  # PyMuPDF


# ==========================================================================
# LAYOUT SETTINGS -- feel free to tweak these to change the look/behavior.
# ==========================================================================

# Output page size (in points; 1 inch = 72 points). A4 landscape ~ 842x595.
PAGE_WIDTH, PAGE_HEIGHT = fitz.paper_rect("a4-l").width, fitz.paper_rect("a4-l").height

# Outer margin around the whole page.
PAGE_MARGIN = 24

# Fraction of the *usable* width (page width minus outer margins) given to
# the slide area vs. the notes area. Must sum to 1.0.
SLIDE_WIDTH_RATIO = 0.55
NOTES_WIDTH_RATIO = 0.45

# Extra gap between the slide area and the notes area (beyond the
# separator line itself), and padding inside each area.
GAP_BETWEEN_AREAS = 14
SLIDE_INNER_PADDING = 6
NOTES_INNER_PADDING = 14

# How to position the scaled slide inside its area when its aspect ratio
# doesn't exactly match the area's: "top-left" (default -- any leftover
# space collects at the bottom/right) or "center" (leftover space is
# split evenly on all sides).
SLIDE_ALIGN = "top-left"

# Separator line between slide and notes.
SEPARATOR_LINE_WIDTH = 1.0
SEPARATOR_COLOR = (0.6, 0.6, 0.6)

# Notes heading text.
NOTES_HEADING_TEXT = "Notes / Observations"
NOTES_HEADING_FONT = "helv"       # built-in PyMuPDF font (Helvetica)
NOTES_HEADING_FONTSIZE = 14
NOTES_HEADING_COLOR = (0, 0, 0)
NOTES_HEADING_GAP_BELOW = 22       # space between heading baseline and first rule line

# Notes area background style: "blank" (empty, default) or "grid" (light
# small squares, like math/graph paper) -- horizontal ruled lines are
# intentionally not supported.
NOTES_STYLE = "blank"
GRID_SQUARE_SIZE = 14              # side length of each small grid square
GRID_LINE_WIDTH = 0.4
GRID_LINE_COLOR = (0.85, 0.85, 0.85)

# Suffix used for output filenames and for detecting already-processed files.
OUTPUT_SUFFIX = "_notes"


def create_notes_page(output_doc, source_doc, page_index):
    """
    Build one A4-landscape "notes" page from a single page of the source
    presentation PDF and append it to output_doc.

    Args:
        output_doc: the fitz.Document being assembled (destination).
        source_doc: the fitz.Document holding the original slides.
        page_index: zero-based index of the page to convert.
    """
    src_page = source_doc[page_index]

    # Create a fresh blank page in the output document with our fixed size.
    new_page = output_doc.new_page(width=PAGE_WIDTH, height=PAGE_HEIGHT)

    # --- Compute the usable area (page minus outer margins) -------------
    usable_x0 = PAGE_MARGIN
    usable_y0 = PAGE_MARGIN
    usable_x1 = PAGE_WIDTH - PAGE_MARGIN
    usable_y1 = PAGE_HEIGHT - PAGE_MARGIN
    usable_width = usable_x1 - usable_x0

    # --- Split usable area into a slide column and a notes column -------
    slide_area_width = usable_width * SLIDE_WIDTH_RATIO
    notes_area_width = usable_width * NOTES_WIDTH_RATIO - GAP_BETWEEN_AREAS

    slide_area = fitz.Rect(
        usable_x0,
        usable_y0,
        usable_x0 + slide_area_width,
        usable_y1,
    )
    separator_x = slide_area.x1 + GAP_BETWEEN_AREAS / 2
    notes_area = fitz.Rect(
        slide_area.x1 + GAP_BETWEEN_AREAS,
        usable_y0,
        slide_area.x1 + GAP_BETWEEN_AREAS + notes_area_width,
        usable_y1,
    )

    # --- Place the original slide, scaled to fit, preserved as vectors --
    # Shrink the slide area slightly for inner padding/breathing room.
    slide_target = fitz.Rect(
        slide_area.x0 + SLIDE_INNER_PADDING,
        slide_area.y0 + SLIDE_INNER_PADDING,
        slide_area.x1 - SLIDE_INNER_PADDING,
        slide_area.y1 - SLIDE_INNER_PADDING,
    )

    src_rect = src_page.rect
    src_w, src_h = src_rect.width, src_rect.height

    # Compute a uniform scale factor so the slide fits fully inside the
    # target box without distortion or cropping (letterboxed if needed).
    scale = min(slide_target.width / src_w, slide_target.height / src_h)
    fitted_w = src_w * scale
    fitted_h = src_h * scale

    # Anchor the fitted slide to the top-left of the slide target area.
    # Any leftover space (when the slide's aspect ratio doesn't match the
    # target box) collects at the bottom/right instead of as padding on
    # all sides -- a slide only fills the whole box when its aspect ratio
    # matches the box's (e.g. a true A4-shaped slide).
    if SLIDE_ALIGN == "center":
        origin_x = slide_target.x0 + (slide_target.width - fitted_w) / 2
        origin_y = slide_target.y0 + (slide_target.height - fitted_h) / 2
    else:  # "top-left"
        origin_x = slide_target.x0
        origin_y = slide_target.y0
    dest_rect = fitz.Rect(
        origin_x,
        origin_y,
        origin_x + fitted_w,
        origin_y + fitted_h,
    )

    # show_pdf_page embeds the source page as a vector XObject (not a
    # rasterized image), so text and line art stay crisp at any zoom.
    new_page.show_pdf_page(dest_rect, source_doc, page_index)

    # --- Draw the vertical separator line between slide and notes -------
    new_page.draw_line(
        (separator_x, usable_y0),
        (separator_x, usable_y1),
        color=SEPARATOR_COLOR,
        width=SEPARATOR_LINE_WIDTH,
    )

    # --- Notes heading ----------------------------------------------------
    heading_x = notes_area.x0 + NOTES_INNER_PADDING
    heading_baseline_y = notes_area.y0 + NOTES_INNER_PADDING + NOTES_HEADING_FONTSIZE
    new_page.insert_text(
        (heading_x, heading_baseline_y),
        NOTES_HEADING_TEXT,
        fontname=NOTES_HEADING_FONT,
        fontsize=NOTES_HEADING_FONTSIZE,
        color=NOTES_HEADING_COLOR,
    )

    # --- Notes area content: blank (default) or a light square grid -----
    if NOTES_STYLE == "grid":
        area_x0 = notes_area.x0 + NOTES_INNER_PADDING
        area_x1 = notes_area.x1 - NOTES_INNER_PADDING
        area_y0 = heading_baseline_y + NOTES_HEADING_GAP_BELOW
        area_y1 = notes_area.y1 - NOTES_INNER_PADDING

        # Vertical grid lines.
        x = area_x0
        while x <= area_x1:
            new_page.draw_line(
                (x, area_y0),
                (x, area_y1),
                color=GRID_LINE_COLOR,
                width=GRID_LINE_WIDTH,
            )
            x += GRID_SQUARE_SIZE

        # Horizontal grid lines (these form squares together with the
        # vertical ones above -- not standalone writing lines).
        y = area_y0
        while y <= area_y1:
            new_page.draw_line(
                (area_x0, y),
                (area_x1, y),
                color=GRID_LINE_COLOR,
                width=GRID_LINE_WIDTH,
            )
            y += GRID_SQUARE_SIZE
    # else: NOTES_STYLE == "blank" -> leave the notes area empty.


def process_pdf(input_path):
    """
    Convert a single presentation PDF into a "_notes" PDF saved alongside
    the original. Returns the output path on success, or None if the file
    was skipped.
    """
    filename = os.path.basename(input_path)

    # Never re-process files we already generated.
    if filename.lower().endswith(f"{OUTPUT_SUFFIX}.pdf"):
        print(f"Skipping (already a notes file): {filename}")
        return None

    root = os.path.splitext(input_path)[0]
    output_path = f"{root}{OUTPUT_SUFFIX}.pdf"

    source_doc = fitz.open(input_path)
    output_doc = fitz.open()  # new, empty PDF

    try:
        for page_index in range(len(source_doc)):
            create_notes_page(output_doc, source_doc, page_index)

        # Save to a new file; the original is opened read-only above and
        # is never written to, so it can never be overwritten.
        output_doc.save(output_path)
    finally:
        output_doc.close()
        source_doc.close()

    return output_path


def process_folder(folder_path):
    """
    Find every .pdf file directly inside folder_path (skipping files that
    already look like generated notes files) and run process_pdf() on
    each, printing progress and a final summary.
    """
    # glob handles filenames with spaces fine as long as we don't split
    # the resulting paths on whitespace ourselves.
    all_pdfs = sorted(glob.glob(os.path.join(folder_path, "*.pdf")))

    candidates = [
        p for p in all_pdfs
        if not os.path.basename(p).lower().endswith(f"{OUTPUT_SUFFIX}.pdf")
    ]

    if not candidates:
        print(f"No PDF files to process in: {folder_path}")
        return

    total = len(candidates)
    succeeded = 0
    failed = []

    for i, pdf_path in enumerate(candidates, start=1):
        name = os.path.basename(pdf_path)
        print(f"Processing {i}/{total}: {name}")
        try:
            output_path = process_pdf(pdf_path)
            if output_path:
                print(f"  -> Saved: {os.path.basename(output_path)}")
                succeeded += 1
        except Exception as exc:
            print(f"  !! Failed to process '{name}': {exc}")
            failed.append(name)

    # --- Final summary -----------------------------------------------------
    print("\n----- Summary -----")
    print(f"Total PDFs found:   {total}")
    print(f"Successfully made:  {succeeded}")
    print(f"Failed:             {len(failed)}")
    if failed:
        print("Failed files:")
        for name in failed:
            print(f"  - {name}")


def main():
    if len(sys.argv) != 2:
        print("Usage:")
        print(f"  python {os.path.basename(sys.argv[0])} <path_to_pdf_or_folder>")
        sys.exit(1)

    target_path = sys.argv[1]

    if not os.path.exists(target_path):
        print(f"Error: path does not exist: {target_path}")
        sys.exit(1)

    if os.path.isdir(target_path):
        process_folder(target_path)
    elif os.path.isfile(target_path):
        if target_path.lower().endswith(".pdf"):
            print(f"Processing 1/1: {os.path.basename(target_path)}")
            output_path = process_pdf(target_path)
            if output_path:
                print(f"  -> Saved: {os.path.basename(output_path)}")
                print("\n----- Summary -----")
                print("Total PDFs found:   1")
                print("Successfully made:  1")
                print("Failed:             0")
        else:
            print(f"Error: not a PDF file: {target_path}")
            sys.exit(1)
    else:
        print(f"Error: unsupported path type: {target_path}")
        sys.exit(1)


if __name__ == "__main__":
    main()
