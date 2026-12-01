# RedlineDoc

RedlineDoc is a Windows desktop application for comparing the text of two documents. Compare a Word draft with its published PDF, or review two versions in the same format. The side-by-side view highlights word-level edits and identifies paragraphs that have moved when their matches are unambiguous.

**[Download RedlineDoc for Windows](https://github.com/LemoniceIT/RedlineDoc/releases/latest/download/RedlineDoc.exe)** · [Release notes and SHA-256 checksum](https://github.com/LemoniceIT/RedlineDoc/releases/latest)

## Getting started

On Windows 10 or 11, download and open `RedlineDoc.exe`. The executable includes the Python runtime. Microsoft Word is required only when opening legacy `.doc` files.

1. Select the **Original Document** and the **Modified Document**, or drag a file onto each field. Either file can be a DOCX, DOC or PDF.
2. Select **Compare**. Text wraps to fit each pane, and matching passages stay aligned as you resize the window. Use the arrows to move between changes or **Find** to search the visible text. Use **Configuration** before comparing if you want to exclude headers or footers.
3. Choose **Changes only**, **All blocks** or a specific change type. Select **Export visible rows** to save the rows matching that filter as HTML, PDF or JSON. Reports include a summary, available PDF page references and any extraction warnings.

## Interpreting a comparison

RedlineDoc compares extracted text and normalizes whitespace and common typographic ligatures. A full comparison showing zero changes means the extracted text matched under those rules. Changes to images, fonts and other visual formatting fall outside the comparison.

- **PDFs and scans.** Pages need a text layer. If an entire PDF lacks comparable text, the comparison stops. If only some pages yield no text, the review and exported report list them for manual inspection or optical character recognition (OCR). On a page containing both selectable text and a scanned image, only the selectable text is compared. Multi-column layouts and tables without visible borders can affect reading order.
- **Word revisions.** If RedlineDoc detects pending tracked changes in a DOCX body, header or footer, it asks you to resolve them. Accept or reject the changes in a copy of the document, then compare that copy.

## Privacy and sharing

Document comparison runs on your computer. The activity panel displays the selected file paths. RedlineDoc saves the interface language and header and footer preferences in `%LOCALAPPDATA%\RedlineDoc\preferences.json`.

Each exported report includes both source filenames and the full text of every selected row. Before sharing a **Changes only** report, review the deleted passages and the surrounding text in edited paragraphs.

## Credits and license

Stefano D'Angelo developed RedlineDoc with AI-assisted coding using GPT 6.2 Astra. RedlineDoc is distributed under the [MIT License](LICENSE).
