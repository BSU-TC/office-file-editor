# Office File Editor

Open a Word (.docx), Excel (.xlsx), PowerPoint (.pptx) or PDF file in the browser, edit it, and save it back in the same format.

The page edits the file's own XML directly, so fonts, colours, images, charts and styles that you do not touch stay exactly as they were. Files are processed only in the browser and are never uploaded. Live site (after GitHub Pages is turned on): https://bsu-tc.github.io/office-file-editor/

## Editing

- **Word:** body text, tables, headers and footers; bold, italic, underline and text colour; comments; save as tracked changes (accept or reject in Word); move paragraphs up or down; add or delete table rows; click an image to replace it.
- **Excel:** values, dates and formulas that calculate live (SUM, AVERAGE, IF, COUNTIF, SUMIFS, VLOOKUP, XLOOKUP, INDEX/MATCH, ROUND and more); bold, colours, fill and alignment; insert or delete rows and columns (formulas are adjusted); drag or Shift+click to select ranges; paste tables from Excel.
- **PowerPoint:** titles, text boxes, tables and speaker notes; slide thumbnails; reorder, duplicate or delete slides; click an image to replace it.
- **PDF:** click existing text to change it; add text, white-out, highlight, freehand drawing, images and signatures (drag to move, resize images); fill in form fields (text, checkboxes, dropdowns, radio buttons); rotate, reorder, duplicate or delete pages; add pages from another PDF; find and replace across pages.
- **All formats:** undo and redo (Ctrl+Z, Ctrl+Y), a list of every change with one-click revert, find and replace, print or save as PDF, and automatic saving in the browser so you can pick up where you left off.

## Accessibility Checker

A separate screen for checking many files at once: https://bsu-tc.github.io/office-file-editor/checker.html (or `index.html#checker`). Drop Word, PowerPoint, Excel and PDF files to get a score and a list of automatic findings for each file, tick a hand-check list for the things software cannot judge, download a report (HTML or CSV), and open any file in the editor to fix it. It uses the same engine as the editor.

Automatic checks find common problems only. They do not judge whether alt text is meaningful beyond obvious cases, reading order in PDFs, tag correctness, captions, or colour used as the only signal, so a person still needs to review each file.

## Accessibility and feedback

- **Accessibility checker:** finds missing document titles, images without alt text (with an optional AI draft), missing or skipped headings, text that looks like a heading but is not one, typed lists, meaningless alt text (file names, "image"), charts without alt text, slide titles that are not read first, tables without header rows, low colour contrast, unclear link text, slides without titles, merged cells, and PDF title, language, tags and scanned pages. Many problems have a one-click fix. Word also gets a Paragraph style menu (Title, Heading 1 to 3).
- **Feedback mode:** a reusable comment bank (Word comments or PDF notes) and a rubric you can edit, score and insert into the document with the total.
- **Safe PDF redaction:** pages with Redact boxes are saved as images, so the hidden words are really gone. An option in the save dialog does the same for pages whose text you changed.

## Tools

- **Find and replace in many files:** change the same words in many files at once and download them as a zip.
- **Make documents from a list:** put fields like `{{Name}}` in a Word or PowerPoint template and fill it from each row of an Excel or CSV list.
- **AI (optional):** refine selected text (grammar, concise, polite, simple words, translate, or your own request) and translate a whole document while keeping its layout. Add your own Claude (Anthropic) or Gemini (Google) API key in AI settings; the key stays in your browser and requests go straight to that provider.

## Languages

English (default), Korean, Spanish, Chinese, Japanese, French, German and Vietnamese.

## Limits

- PDF text changes cover the old words with the background colour and write the new words on top; the old words remain inside the file unless you use Redact or the safe-save option. Redacted pages become images, so their text can no longer be selected and their links and form fields are flattened. Text in non-Latin scripts (for example Korean) is placed as a sharp image, so it looks right but cannot be selected. Password-protected PDFs can be viewed but not saved.

- The on-screen view is a preview; the saved file keeps the original layout.
- Moving paragraphs, deleting paragraphs and formatting changes are not recorded as tracked changes.
- Excel charts and pictures are not moved when rows or columns are inserted; sheets with Excel tables must have rows inserted in Excel.
- Old formats (.doc, .xls, .ppt) and password-protected files cannot be opened.

## Files

`index.html` (layout and styles), `i18n.js` (interface text), `js/` (core engine, Word, PowerPoint, Excel, PDF, accessibility, feedback, checker, tools, main), `checker.html` (link to the checker screen). PDF uses pdf.js and pdf-lib, loaded from cdnjs only when a PDF is opened, `img/` (guide character), favicons. It is a static site with no build step: open `index.html` locally or turn on GitHub Pages (Settings, Pages, deploy from the `main` branch).

Made by Hyeonho Henry Yu, Teachers College, Ball State University. [Buy me a coffee](https://buymeacoffee.com/henryyu)
