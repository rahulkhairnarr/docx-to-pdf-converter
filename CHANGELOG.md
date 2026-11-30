# Changelog

All notable changes to this project are listed here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow
[Semantic Versioning](https://semver.org/).

## [0.2.0] - 2026-11-30

- **Floating pictures** are placed by their wrap type. Text wraps beside square-,
  tight- and through-wrapped pictures. Top-and-bottom pictures are aligned.
  Pictures behind or in front of the text sit at their anchored position and take
  no room.
- **Footnotes** are drawn at the foot of the page that cites them, under a
  separator rule.
- **Equations** are drawn in Word's linear form: scripts, fractions, radicals,
  sums and integrals, and brackets, where before they were plain text.
- **Right-to-left and complex scripts:** Arabic, Hebrew, Devanagari, Bengali,
  Tamil and Thai are drawn shaped (HarfBuzz) instead of as `?`. A warning says
  their PDF text may not extract exactly. Right-to-left paragraphs read `jc`
  left/right as end/start, as Word does.
- **Dependencies:** `reportlab[shaping]` (adds `uharfbuzz`). Noto Sans fonts for
  five scripts are bundled (OFL, 1.3 MB).

## [0.1.1] - 2026-11-27

- **Packaging:** project links point at the GitHub repository; more PyPI keywords
  and classifiers. No code changes.

## [0.1.0] - 2026-11-27

First release.

- **Conversion:** `.docx` to PDF in pure Python, with python-docx and reportlab.
  No Word or LibreOffice is needed.
- **Interfaces:** the `docx-to-pdf convert` command, and a Python API
  (`convert_file`, `render_docx`, and `service` for batches).
- **Layout:** sections and columns; headers and footers with page-number fields;
  paragraph formatting, borders and shading; tab stops and leaders; lists;
  tables; inline and floating pictures; text boxes; footnotes and endnotes.
- **Fonts:** bundled metric-compatible substitutes for Calibri, Arial, Times New
  Roman, Courier New and Cambria, with a DejaVu Sans fallback.
- **Warnings:** every piece of text that could not be drawn is reported, never
  dropped silently.
