#!/usr/bin/env python3
"""
pdf_notes_to_pages.py

Turns presentation-style PDFs into editable note-taking documents that
open directly in Apple Pages (and Microsoft Word) -- unlike the
PDF-based version, you can type your notes straight into the document
instead of writing on paper.

Output format is .docx: Pages opens .docx files natively and lets you
edit and save them right away (there is no way to author a real,
native .pages bundle from a plain script -- that format is only
written by the Pages app itself -- so .docx is the practical bridge
format between the two).

For every page of an input PDF, this script creates one page in the
output document with:
  - the original slide rendered as an image at the TOP of the page,
    scaled to fit the width (and a max height) without distortion.
  - a "Notes / Observations" heading right below it.
  - blank space (empty paragraphs) filling the rest of the page, ready
    for you to click into and type.

Note on quality: Word/Pages documents cannot embed a PDF page as
sharp vector content the way the PDF-output version of this tool can
-- the slide is rasterized (rendered to a PNG) at a high resolution
(see RENDER_ZOOM below) so it still looks crisp on screen and in
print.

------------------------------------------------------------------------
INSTALLATION
------------------------------------------------------------------------
This script requires PyMuPDF and python-docx:

    pip install pymupdf python-docx

------------------------------------------------------------------------
USAGE
------------------------------------------------------------------------
Process a single PDF file:

    python pdf_notes_to_pages.py "lecture 1.pdf"

Process every PDF in a folder (non-recursive):

    python pdf_notes_to_pages.py "/path/to/my slides"

The output file is written next to the original, e.g.:

    lecture 1.pdf  ->  lecture 1_notes.docx

Open the .docx in Apple Pages (double-click, or File > Open in Pages)
and start typing -- Pages will convert/save it in place. The original
PDF is never modified or overwritten.
"""

import sys
import os
import glob
import io

import fitz               # PyMuPDF
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH


# ==========================================================================
# LAYOUT SETTINGS -- feel free to tweak these to change the look/behavior.
# ==========================================================================

# Output page size (portrait A4).
PAGE_WIDTH_CM = 21.0
PAGE_HEIGHT_CM = 29.7

# Page margins.
MARGIN_TOP_CM = 1.5
MARGIN_BOTTOM_CM = 1.5
MARGIN_LEFT_CM = 1.8
MARGIN_RIGHT_CM = 1.8

# The slide image is scaled to fit the usable width, but never taller
# than this fraction of the usable page height -- this keeps the slide
# pinned near the top and leaves the rest of the page for notes.
IMAGE_MAX_HEIGHT_FRACTION = 0.45

# Resolution used when rasterizing each PDF page to an image (2.0-3.0
# gives a crisp result on screen and when printed; higher = larger file).
RENDER_ZOOM = 3.0

# Notes heading.
NOTES_HEADING_TEXT = "Notes / Observations"
NOTES_HEADING_FONT_SIZE = 14
NOTES_HEADING_SPACE_BEFORE_PT = 10
NOTES_HEADING_SPACE_AFTER_CM = 0.4

# Body/typing font used for the blank notes area. Blank paragraphs use
# single line spacing and zero extra spacing (set explicitly below) so
# their height is predictable: font size * this factor.
NOTES_FONT_NAME = "Helvetica"
NOTES_FONT_SIZE = 12
LINE_HEIGHT_FACTOR = 1.25     # slightly generous, so we underfill rather
                               # than overflow onto an unwanted extra page
MIN_BLANK_PARAGRAPHS = 8      # always leave at least this many blank lines

# Subtracted from the leftover space before computing how many blank
# lines fit, as a safety cushion against page-overflow -- we deliberately
# leave a little unused space rather than risk pushing onto a 2nd page
# (the user can always add more lines themselves in Pages/Word).
SAFETY_MARGIN_CM = 1.0

# Suffix used for output filenames and for detecting already-processed
# PDF inputs (kept consistent with the PDF-output version of this tool).
OUTPUT_SUFFIX = "_notes"


def add_slide_page(document, src_page, is_first_page):
    """
    Render one PDF page to an image and add it (plus a notes area) as a
    page in the output Word/Pages document.

    Args:
        document: the docx.Document being assembled.
        src_page: the fitz page object for the slide to render.
        is_first_page: True for the very first slide (no leading page
            break is needed in that case).
    """
    if not is_first_page:
        document.add_page_break()

    section = document.sections[0]
    usable_width_cm = (
        PAGE_WIDTH_CM - section.left_margin.cm - section.right_margin.cm
    )
    usable_height_cm = (
        PAGE_HEIGHT_CM - section.top_margin.cm - section.bottom_margin.cm
    )
    max_image_height_cm = usable_height_cm * IMAGE_MAX_HEIGHT_FRACTION

    # --- Rasterize the slide at high resolution -------------------------
    matrix = fitz.Matrix(RENDER_ZOOM, RENDER_ZOOM)
    pix = src_page.get_pixmap(matrix=matrix)
    image_stream = io.BytesIO(pix.tobytes("png"))

    src_w_pt, src_h_pt = src_page.rect.width, src_page.rect.height
    aspect = src_w_pt / src_h_pt

    # Fit the image inside (usable_width x max_image_height) without
    # distortion, preferring full width unless that would be too tall.
    height_if_full_width = usable_width_cm / aspect
    if height_if_full_width <= max_image_height_cm:
        image_width_cm = usable_width_cm
        image_height_cm = height_if_full_width
    else:
        image_height_cm = max_image_height_cm
        image_width_cm = max_image_height_cm * aspect

    # --- Insert the image, centered, at the top of the page -------------
    image_paragraph = document.add_paragraph()
    image_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = image_paragraph.add_run()
    run.add_picture(image_stream, width=Cm(image_width_cm))

    # --- Notes heading ----------------------------------------------------
    heading = document.add_paragraph()
    heading_run = heading.add_run(NOTES_HEADING_TEXT)
    heading_run.bold = True
    heading_run.font.size = Pt(NOTES_HEADING_FONT_SIZE)
    heading_run.font.name = NOTES_FONT_NAME
    heading.paragraph_format.space_before = Pt(NOTES_HEADING_SPACE_BEFORE_PT)
    heading_space_after_pt = Cm(NOTES_HEADING_SPACE_AFTER_CM).pt
    heading.paragraph_format.space_after = Pt(heading_space_after_pt)

    # Exact height consumed by the heading line, for the space budget
    # below (kept in points internally, since Pt()/Cm() interconvert).
    heading_height_cm = Pt(
        NOTES_HEADING_SPACE_BEFORE_PT
        + NOTES_HEADING_FONT_SIZE * LINE_HEIGHT_FACTOR
        + heading_space_after_pt
    ).cm

    # --- Blank, typable notes area filling most of the rest of the page -
    # Each blank paragraph gets single line spacing and zero extra
    # spacing (set explicitly here) so its height is predictable and we
    # can compute a count that reliably fits within THIS page.
    line_height_cm = Pt(NOTES_FONT_SIZE * LINE_HEIGHT_FACTOR).cm
    remaining_height_cm = (
        usable_height_cm - image_height_cm - heading_height_cm - SAFETY_MARGIN_CM
    )
    num_blank_paragraphs = max(
        MIN_BLANK_PARAGRAPHS,
        int(remaining_height_cm / line_height_cm),
    )
    for _ in range(num_blank_paragraphs):
        blank = document.add_paragraph()
        blank.paragraph_format.space_before = Pt(0)
        blank.paragraph_format.space_after = Pt(0)
        blank.paragraph_format.line_spacing = 1.0
        blank_run = blank.add_run("")
        blank_run.font.name = NOTES_FONT_NAME
        blank_run.font.size = Pt(NOTES_FONT_SIZE)


def process_pdf(input_path):
    """
    Convert a single presentation PDF into an editable "_notes.docx"
    document saved alongside the original. Returns the output path on
    success, or None if the file was skipped.
    """
    filename = os.path.basename(input_path)

    # Never re-process PDFs generated by the PDF-output version of this
    # tool (keeps behavior consistent/safe if run over the same folder).
    if filename.lower().endswith(f"{OUTPUT_SUFFIX}.pdf"):
        print(f"Skipping (already a notes file): {filename}")
        return None

    root = os.path.splitext(input_path)[0]
    output_path = f"{root}{OUTPUT_SUFFIX}.docx"

    source_doc = fitz.open(input_path)
    document = Document()

    # Configure page size and margins for every section (there's just
    # one, since we never explicitly insert section breaks).
    section = document.sections[0]
    section.page_width = Cm(PAGE_WIDTH_CM)
    section.page_height = Cm(PAGE_HEIGHT_CM)
    section.top_margin = Cm(MARGIN_TOP_CM)
    section.bottom_margin = Cm(MARGIN_BOTTOM_CM)
    section.left_margin = Cm(MARGIN_LEFT_CM)
    section.right_margin = Cm(MARGIN_RIGHT_CM)

    try:
        for page_index in range(len(source_doc)):
            add_slide_page(
                document,
                source_doc[page_index],
                is_first_page=(page_index == 0),
            )

        # Save to a new file; the original PDF is opened read-only above
        # and is never written to, so it can never be overwritten.
        document.save(output_path)
    finally:
        source_doc.close()

    return output_path


def process_folder(folder_path):
    """
    Find every .pdf file directly inside folder_path (skipping files
    that already look like generated notes PDFs) and run process_pdf()
    on each, printing progress and a final summary.
    """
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
