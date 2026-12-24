"""
pdf_engine.py
Core PDF logic for the Kankotri (invitation) generator.
Kept separate from the GUI so it can be tested/reused independently.
"""

import os
import fitz  # PyMuPDF


def get_page_count(pdf_path):
    """Return number of pages in a PDF."""
    doc = fitz.open(pdf_path)
    try:
        return doc.page_count
    finally:
        doc.close()


def render_page_preview(pdf_path, page_number, zoom=1.3):
    """
    Render a page (1-indexed page_number) to PPM image bytes for display
    in a Tkinter canvas (tkinter.PhotoImage natively understands PPM,
    so no extra image library is required).

    Returns (ppm_bytes, pixel_width, pixel_height, zoom_used)
    """
    doc = fitz.open(pdf_path)
    try:
        if page_number < 1 or page_number > doc.page_count:
            raise ValueError(
                f"Page {page_number} does not exist in '{os.path.basename(pdf_path)}' "
                f"(it has {doc.page_count} pages)."
            )
        page = doc[page_number - 1]
        mat = fitz.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=mat)
        return pix.tobytes("ppm"), pix.width, pix.height, zoom
    finally:
        doc.close()


def canvas_point_to_pdf_point(canvas_x, canvas_y, zoom):
    """Convert a click on the rendered preview back to real PDF coordinates."""
    return canvas_x / zoom, canvas_y / zoom


def sanitize_filename(name):
    """Strip characters that are illegal in Windows filenames."""
    bad_chars = '<>:"/\\|?*'
    cleaned = "".join(c for c in str(name) if c not in bad_chars)
    cleaned = cleaned.strip().strip(".")
    return cleaned if cleaned else "unnamed"


def unique_target_path(folder, filename):
    """
    If filename.pdf already exists in folder, append ' (2)', ' (3)', etc.
    so a run never silently overwrites an earlier output.
    """
    base, ext = os.path.splitext(filename)
    candidate = filename
    counter = 2
    while os.path.exists(os.path.join(folder, candidate)):
        candidate = f"{base} ({counter}){ext}"
        counter += 1
    return os.path.join(folder, candidate)


def generate_invite(template_path, page_number, text, x, y, fontsize,
                     align, output_path, fontfile=None, color=(0, 0, 0)):
    """
    Open a fresh copy of the template, stamp `text` onto the given page
    at (x, y) in PDF point space, and save as a new file at output_path.
    The source template is never modified (opened read-only, saved elsewhere).

    align: "left" | "center" | "right" — shifts x so the text visually
           lands centered/right-aligned on the point the user clicked.
    fontfile: optional path to a .ttf that supports the script being used
              (e.g. a Gujarati-capable font). If None, uses the built-in
              Helvetica base font (fine for English/Latin text).
    """
    doc = fitz.open(template_path)
    try:
        if page_number < 1 or page_number > doc.page_count:
            raise ValueError(
                f"Page {page_number} does not exist in template "
                f"'{os.path.basename(template_path)}' ({doc.page_count} pages)."
            )
        page = doc[page_number - 1]

        fontname = "customfont" if fontfile else "helv"

        # Measure text width to support center/right alignment.
        if fontfile:
            width = fitz.get_text_length(text, fontfile=fontfile, fontsize=fontsize)
        else:
            width = fitz.get_text_length(text, fontname="helv", fontsize=fontsize)

        draw_x = x
        if align == "center":
            draw_x = x - width / 2
        elif align == "right":
            draw_x = x - width

        kwargs = dict(fontsize=fontsize, color=color)
        if fontfile:
            kwargs["fontfile"] = fontfile
            kwargs["fontname"] = fontname
        else:
            kwargs["fontname"] = "helv"

        page.insert_text((draw_x, y), text, **kwargs)
        doc.save(output_path)
    finally:
        doc.close()
