# Kankotri Invitation Generator

## 1. One-time setup

```
pip install pymupdf
```

(`openpyxl` is already on your machine via Anaconda, so nothing else is needed.
`tkinter` ships with your Python install.)

## 2. Run it

```
python kankotri_app.py
```

## 3. Using it — Guest List tab

- Browse to your Excel file.
- Pick the sheet (for your current test file: `Invite List`).
- Set **Header row** to the row your column titles are on (your test file: row 2).
- Set **Data starts at row** to the first actual guest row — skip any sub-header
  row in between (your test file: row 4, since row 3 holds the Single/Couple/Family
  sub-headers).
- Click **Load column headers**, then pick the Name column and the Invitation
  Type column from the dropdowns (for your test file: `B : Name` and
  `Q : Invitation Type`).
- Click **Preview parsed rows** to sanity-check before moving on.

## 4. Template Mapping tab

- Browse to your source template folder (this folder is only ever read from —
  the tool never writes or modifies anything inside it).
- Click **Scan invitation types from Guest List tab** — this lists every
  distinct Invitation Type value found in your sheet (e.g. 1, 2, 3).
- For each one, select its row and click **Configure selected type**:
  - choose its template PDF,
  - set the page number the main invite page is on,
  - click **Preview page / click to set position** — the page renders and you
    click exactly where the name should start. Left/center/right alignment
    then controls which side of that click point the name grows from.
  - set font size.
- Repeat for every invitation type value.

## 5. Generate tab

- Choose the target output folder (must be different from the source folder).
- Optional filename **prefix**/**suffix** — applied to every output file,
  e.g. prefix `Kankotri - ` + name `Ramesh Patel` + suffix ` - Final` →
  `Kankotri - Ramesh Patel - Final.pdf`.
- Optional **custom font file (.ttf)** — leave blank for English/Latin names.
  For Gujarati names, point this at a Gujarati-capable font
  (e.g. Noto Sans Gujarati — free, search "Noto Sans Gujarati download").
  Since you said English and Gujarati will be separate runs (separate sheet +
  separate templates), just set this field before each run as needed.
- Click **Validate** first — it flags missing mappings, missing template
  files, rows with a type but no name, source/target folder problems, etc.
  without writing anything.
- Click **Generate All** — creates one PDF per guest in the target folder,
  named `<prefix><Guest Name><suffix>.pdf`. If two guests sanitize to the
  same filename, the second is saved as `Name (2).pdf` rather than
  overwriting the first.

## 6. Reusing your setup

**File → Save configuration...** saves everything (Excel path, sheet, header
row, columns, source/target folders, and all your invitation-type → template
mappings) to a `.json` file. **File → Load configuration...** brings it all
back — useful for re-running after fixing something in the sheet, or as a
starting point for the Gujarati run (load it, then just re-point the Excel
file, sheet, source folder and template mappings to the Gujarati versions).

## Notes

- The source template folder is never written to; all output goes only to
  the target folder you pick.
- A row with an Invitation Type but a blank name is kept and flagged rather
  than silently dropped, so you can catch sheet mistakes.
- Validation runs automatically before Generate, so a bad mapping can't
  half-run a batch — it tells you what's missing first.
