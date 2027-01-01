"""
pdf_engine.py
Core PDF logic for the Kankotri (invitation) generator.
Kept separate from the GUI so it can be tested/reused independently.
"""

import os
import re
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


def _measure_text_width(text, fontsize, fontfile=None):
    """
    Width of `text` at `fontsize`, for alignment math. Falls back to a
    rough estimate (rather than raising) if the font can't be measured,
    so one awkward font/glyph never aborts an otherwise-good batch —
    worst case the alignment is slightly off, which verify_invite's
    text-match check will still catch as a content problem if it matters.
    """
    try:
        if fontfile:
            return fitz.get_text_length(text, fontfile=fontfile, fontsize=fontsize)
        return fitz.get_text_length(text, fontname="helv", fontsize=fontsize)
    except Exception:
        # rough average-glyph-width fallback
        return 0.55 * fontsize * len(text)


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

    NOTE on complex scripts (e.g. Gujarati): this performs simple glyph
    placement, not full OpenType shaping (conjunct consonants / matra
    reordering). The correct Unicode text is embedded and will extract
    back out correctly (verify_invite below checks exactly that), but
    visual shaping correctness still needs a human to look at a sample
    output at least once before a full run.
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
        width = _measure_text_width(text, fontsize, fontfile)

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


def _normalize_for_match(s):
    """Collapse whitespace and lowercase, so extraction-vs-expected text
    comparison isn't tripped up by line-wrap spacing or case quirks."""
    return re.sub(r"\s+", " ", s or "").strip().lower()


def verify_invite(output_path, expected_template_path, expected_page_number, expected_name):
    """
    Re-open a just-generated invitation and confirm it actually contains
    what it's supposed to. Returns a dict:
        {"ok": bool, "reason": str or None, "extracted_text": str}

    Checks performed:
      1. The file opens at all (catches a truncated/corrupted save).
      2. Its page count matches the template's page count (catches a
         save that silently dropped pages).
      3. The expected name's text appears on the stamped page (catches
         wrong template, wrong page, off-page position, or a blank stamp).

    This does NOT verify visual glyph shaping for complex scripts like
    Gujarati — see the note on generate_invite. It verifies that the
    correct underlying text was embedded and is extractable.
    """
    if not os.path.isfile(output_path):
        return {"ok": False, "reason": "Output file does not exist.", "extracted_text": ""}

    try:
        expected_pages = get_page_count(expected_template_path)
    except Exception as e:
        return {"ok": False, "reason": f"Could not read template for comparison: {e}",
                "extracted_text": ""}

    try:
        doc = fitz.open(output_path)
    except Exception as e:
        return {"ok": False, "reason": f"Generated file failed to open (possibly corrupt): {e}",
                "extracted_text": ""}

    try:
        if doc.page_count != expected_pages:
            return {"ok": False,
                    "reason": f"Page count mismatch: expected {expected_pages}, got {doc.page_count}.",
                    "extracted_text": ""}

        if expected_page_number < 1 or expected_page_number > doc.page_count:
            return {"ok": False, "reason": "Configured page number is out of range.",
                    "extracted_text": ""}

        page_text = doc[expected_page_number - 1].get_text()
        if _normalize_for_match(expected_name) in _normalize_for_match(page_text):
            return {"ok": True, "reason": None, "extracted_text": page_text}
        else:
            return {"ok": False,
                    "reason": "Guest name not found in the extracted text of the stamped page.",
                    "extracted_text": page_text}
    finally:
        doc.close()
