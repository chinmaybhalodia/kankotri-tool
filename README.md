# Kankotri Invitation Generator

## Files

- `kankotri_app.py` — run this one (`python kankotri_app.py`)
- `excel_engine.py`, `pdf_engine.py`, `theme.py` — supporting modules, keep
  them in the same folder as `kankotri_app.py`

## 1. One-time setup

```
pip install pymupdf
```

(`openpyxl` is already on your machine via Anaconda. `tkinter` ships with
your Python install.)

## 2. Run it

```
python kankotri_app.py
```

## 3. Guest List tab

- Browse to your Excel file, pick the sheet.
- Set **Header row** to where your column titles live, and **Data starts
  at row** to the first real guest row (skip any sub-header row in between).
- **Load column headers**, then pick the Name column and Invitation Type
  column from the dropdowns.
- **Preview parsed rows** — this now also flags:
  - rows with a type but no name (can't generate these),
  - rows with a name but no invitation type (can't generate these either),
  - names that appear more than once (not an error — just a heads-up that
    they'll get `(2)`, `(3)` filename suffixes).
- Invitation-type values are normalized automatically, so `1`, `"1"`, `1.0`
  and `" 1 "` in different rows are all treated as the same type — a common
  way hand-filled Excel sheets drift without anyone noticing.

## 4. Template Mapping tab

- Browse to your source template folder (read-only — never written to).
- **Scan invitation types from Guest List tab**, then for each type:
  select its row → **Configure selected type** → choose the template PDF,
  page number, font size, alignment, and click on the rendered page to set
  the name position. A warning appears if the chosen template file lives
  outside your configured source folder (easy mistake to make with similarly
  named draft files lying around).

## 5. Generate tab

- Choose the target output folder, optional filename prefix/suffix, and an
  optional custom `.ttf` font file (needed for Gujarati or any non-Latin
  script — the default font only covers English/Latin text).
- **Validate** checks everything before anything is written: missing
  mappings, missing/blank names or types, template files that no longer
  exist, and warns if the target folder already has PDFs in it from an
  earlier run (see "Clear target folder" below).
- **Generate All**:
  1. Stamps and saves one PDF per guest.
  2. **Re-opens every generated PDF and verifies it** — confirms the page
     count matches the template and that the guest's name is actually
     present in the extracted text of the stamped page. This catches the
     wrong template being picked, the position landing off-page, or a
     blank/corrupted stamp.
  3. Writes a `kankotri_report_<timestamp>.csv` into the target folder —
     one row per guest with their row number, name, type, template, output
     filename, and both the generation and verification status. Keep this
     as your audit trail.
  4. Flags any PDF sitting in the target folder that wasn't produced by
     this run (likely left over from an earlier attempt) so you don't
     accidentally send out a stale file alongside the corrected ones.
- **Clear target folder...** deletes only the PDFs and report CSVs this
  tool previously generated into that folder (nothing else) — use this
  before a clean re-run so old and new output never sit side by side.

### A real limitation worth knowing about (Gujarati / non-Latin names)

The verification pass confirms the _correct Unicode text_ was embedded in
each PDF — but it can't see whether the glyphs are visually shaped
correctly. Gujarati (like other Indic scripts) needs conjunct-consonant
and matra reordering that simple text-stamping doesn't perform. A name
could pass the automated check while still looking subtly wrong on the
page. **Before running your full Gujarati batch, generate a small pilot
(5–10 names) and open those PDFs yourself to visually confirm the
rendering looks right.** This mirrors the same pilot-testing instinct you
started this whole project with — just pointed at this one specific risk.

## 6. Reusing your setup

**File → Save configuration...** / **Load configuration...** persist the
whole setup (Excel path, sheet, columns, folders, and every invitation-type
→ template mapping) to a `.json` file — handy for re-runs, or as a starting
point for a separate Gujarati run (load it, then re-point the Excel file,
sheet, source folder and mappings to the Gujarati versions).

## Notes

- The source template folder is never written to; all output goes only to
  the target folder you pick.
- Filenames are sanitized for Windows (illegal characters stripped), and a
  genuine duplicate filename gets a `(2)`, `(3)` suffix rather than
  overwriting an earlier file.
- One bad row (missing font glyph, odd character, whatever) is caught and
  logged without aborting the rest of the batch.
