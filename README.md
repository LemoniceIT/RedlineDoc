# RedlineDoc 1.3.1

RedlineDoc compares the text of two local documents in DOC, DOCX or PDF format. Either input can use any supported format, including DOCX versus PDF. The desktop interface offers a side-by-side review and exports the comparison to HTML, PDF or JSON.

## What's new in 1.3

- Compare any pair of supported formats with word-level highlights, a change summary and detection of unambiguous paragraph moves.
- Review changes in the desktop app with synchronized scrolling, search, filters and drag and drop.
- Preview the rows to share and export them to HTML, PDF or JSON. PDF source page references and extraction warnings accompany the report.

## Installation

On Windows 10 or 11, download `RedlineDoc.exe` from [Releases](https://github.com/LemoniceIT/RedlineDoc/releases) and launch it. Microsoft Word is required for legacy DOC files. DOCX and PDF extraction run independently of Word.

To run from source with Python 3.11 or later, open PowerShell in the project directory and run:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe gui.py
```

## Usage

1. Pick the reference and revised documents using **Original Document** and **Modified Document**, or drop one file onto each corresponding path field.
2. Use **Configuration** to exclude headers or footers when needed.
3. Select **Compare** to open the review. Use the arrows to jump between differences, the dropdown to filter by change type, and **Find** to search across both visible panes. Vertical scrolling is synchronized.
4. Choose **All blocks**, **Changes only** or a specific change type to preview the rows to share. **Export visible rows** saves all rows matching that filter, their summary and any extraction warnings. JSON also includes structured rows and highlighted spans.

## Local data and privacy

Document comparison runs locally. The desktop activity panel displays the paths of selected files. The app saves the interface language and header/footer options in `%LOCALAPPDATA%\RedlineDoc\preferences.json`.

Reports include both source filenames. Each exported row contains its full text, so even **Changes only** can include deleted material and unchanged words within edited paragraphs. Developers using the legacy `DocumentProcessor.compare_documents()` helper should supply an output path or remove the generated HTML file from the system temporary directory after use.

## How comparison works

- DOCX extraction walks paragraphs and tables in document order. Legacy DOC uses a dedicated Word COM instance and opens the source read-only with macros disabled.
- PDF extraction reconstructs paragraphs using line spacing and detects tables with visible rules. The page number accompanies extracted blocks. Headers and footers are identified by repeated text within the outer 10% of pages. Unique or varying margin text remains in the comparison.
- The comparison normalizes whitespace, Unicode composition and common typographic ligatures. It aligns blocks, highlights word-level edits and identifies unambiguous moved blocks. Formatting and images are excluded.
- PDFs need a text layer. If an entire PDF lacks comparable text, comparison stops. If individual pages yield no text, the review and every export list those pages for manual inspection or OCR. Images on pages that also contain selectable text are still excluded. Reading order for multi-column pages and extraction for borderless tables depend on the layout.
- RedlineDoc stops when it detects pending Word revisions in the DOCX body, headers or footers. Accept or reject the changes in a copy, then compare again. The review panes show normalized text. Zero changes in the full comparison means the extracted text matched under the comparison rules.

## Development

| Module | Responsibility |
|---|---|
| `document_processor.py` | DOC, DOCX and PDF extraction |
| `comparison.py` | Block alignment, word differences and change counts |
| `gui.py` and `review_window.py` | CustomTkinter interface, worker queue and review controls |
| `reports.py` | HTML, PDF and JSON exports |
| `preferences.py` | Local settings |
| `config.py`, `i18n.py` and `version.py` | Application settings, translations and version |

Run the automated tests from the project directory:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

Runtime dependencies are listed in `requirements.txt`. RedlineDoc uses CustomTkinter and tkinterdnd2 for the desktop interface, python-docx, pdfplumber and pywin32 for extraction, and ReportLab for PDF export.

Set `$env:REDLINEDOC_TEST_WORD = '1'` before running the suite to include the optional Word COM integration test.

## License

RedlineDoc is released under the [MIT license](LICENSE). Copyright © 2026 Stefano D'Angelo.
