PDF Bookmark to Word Table of Contents Extractor
================================================

Convert a PDF's existing bookmarks (outline) into an editable, nicely formatted two–column Word (`.docx`) document that acts like a manually tunable Table of Contents (TOC). Useful when you receive a long, bookmarked PDF and need a Word TOC you can further edit, style, or integrate into another document.

## Features

* Robust bookmark extraction across multiple `pypdf` / `PyPDF2` versions
* Handles nested bookmark hierarchies (arbitrary depth, mapped to 5 style levels)
* Creates a clean two–column TOC layout with dotted leaders and page numbers
* Auto‑generates and reuses paragraph styles ("TOC Level 0..4") with indentation
* Graceful handling of encrypted PDFs (attempts empty‑password decrypt)
* Optional console visualization of the outline (`--show-structure`)
* Verbose diagnostics to understand parsing issues (`--verbose`)

## Requirements

* Python 3.8+
* Packages: `pypdf`, `python-docx`
* (Optional) Conda for isolated environment

## Quick Start

```bash
# 1. Create environment (conda)
conda create -n pdf_toc -c conda-forge pypdf python-docx
conda activate pdf_toc

# 2. Run on a PDF
python pdf_to_toc.py example.pdf --show-structure
```

This will produce `example_toc.docx` next to the PDF (unless you pass `-o`).

## Installation (Alternatives)

Conda (recommended):
```bash
conda create -n pdf_toc -c conda-forge pypdf python-docx
conda activate pdf_toc
```

Pip + venv:
```bash
python -m venv .venv
source .venv/bin/activate  # Windows: .venv\Scripts\activate
pip install pypdf python-docx
```

## Usage

```bash
python pdf_to_toc.py <input.pdf> [options]
```

Options:

| Option | Description | Default |
| ------ | ----------- | ------- |
| `-o, --output FILE` | Output Word document path | `<input>_toc.docx` |
| `-t, --title TEXT` | Title shown at top of TOC | `Table of Contents` |
| `--show-structure` | Print hierarchical outline to console | Off |
| `--verbose` | Show parsing warnings / diagnostics | Off |

### Example

```bash
python pdf_to_toc.py example.pdf --show-structure --title "Manual TOC"
```

Console (truncated) might show:
```
Reading PDF file: example.pdf
Found 42 bookmarks

Bookmark Structure:
--------------------------------------------------
Intro ........................................ 1
	Getting Started ............................ 3
		Installation ............................. 4
		Usage .................................... 6
--------------------------------------------------
Table of contents successfully saved to: example_toc.docx
```

## Output Document

* First line: centered heading (your `--title`)
* Two columns: automatically applied after the title section
* Styles: `TOC Level 0` .. `TOC Level 4` (indent + font size + optional bold)
* Dotted leader: tab stop at ~3.25" right aligned
* Page numbers: derived from bookmark destinations (`1`-based); `0` if undetectable

You can adjust margins, columns, or styles later directly in Word. The script intentionally uses standard paragraph styles (not Word's built‑in automatic TOC field) so manual editing is simple and stable.

## Customizing Styles

To tweak formatting permanently, modify `level_specs` in `pdf_to_toc.py`:

```python
level_specs = {
		0: {'indent': 0, 'font_size': 12, 'bold': True},
		1: {'indent': 0.25, 'font_size': 11, 'bold': False},
		# ...
}
```

## Handling Encrypted PDFs

If the PDF is encrypted but allows decryption with an empty password, the script attempts `reader.decrypt("")`. If that fails yet bookmarks are still accessible, extraction may still work. Otherwise supply a decrypted copy of the PDF.

## Limitations

* Relies on existing PDF bookmarks; it does not infer structure from text
* Page numbers come from outline destinations (may be missing or 0 for broken bookmarks)
* Only styles levels 0–4 explicitly (deeper levels are capped at 4)
* Does not insert clickable hyperlinks inside the Word document (easily added later manually)

## Troubleshooting

| Symptom | Cause | Fix |
| ------- | ----- | --- |
| `No bookmarks found` | PDF has no outline or it's unsupported | Confirm PDF has bookmarks (open in a viewer) |
| Page number `0` entries | Destination lookup failed | Manually fill in page, or fix bookmark in source PDF |
| `Error reading PDF file` with encryption mention | Encrypted / permissions | Provide password‑free copy |
| Styles duplicated / odd formatting | Manual edits saved style differently | Delete conflicting styles in Word and re-run |

Run with `--verbose` for additional parsing warnings.

## Development

Suggested workflow:
```bash
conda activate pdf_toc  # or your venv
python pdf_to_toc.py example.pdf --show-structure --verbose
```

Potential future enhancements:
* Optional hyperlink insertion to original page numbers
* Export to Markdown or plain text
* Auto-detect headings from content if no bookmarks present (OCR / text parse)
* Configurable column width and tab stop via CLI flags

## Contributing

Open an issue / PR with clear description. Keep dependencies minimal.

## License

Add a license (e.g., MIT, Apache-2.0) to clarify permitted use.

## Authorship

Initial implementation authored collaboratively by AI systems Claude (Opus 4.1) and ChatGPT-5, with conceptual guidance and review by Richard West.

## Disclaimer

Test generated TOCs for accuracy before downstream distribution; bookmark data quality varies between PDFs.

---

Created to streamline moving structured PDF outlines into editable Word documents.
