# Office File Editor

Open a Word (.docx), Excel (.xlsx) or PowerPoint (.pptx) file in the browser, edit it, and save it back in the same format.

The page edits the file's own XML directly, so fonts, colours, images, charts and styles that you do not touch stay exactly as they were. Files are processed only in the browser and are never uploaded. Live site (after GitHub Pages is turned on): https://bsu-tc.github.io/office-file-editor/

## Editing

- **Word:** body text, tables, headers and footers; bold, italic, underline and text colour; comments; save as tracked changes (accept or reject in Word); move paragraphs up or down; add or delete table rows; click an image to replace it.
- **Excel:** values, dates and formulas that calculate live (SUM, AVERAGE, IF, COUNTIF, SUMIFS, VLOOKUP, XLOOKUP, INDEX/MATCH, ROUND and more); bold, colours, fill and alignment; insert or delete rows and columns (formulas are adjusted); drag or Shift+click to select ranges; paste tables from Excel.
- **PowerPoint:** titles, text boxes, tables and speaker notes; slide thumbnails; reorder, duplicate or delete slides; click an image to replace it.
- **All formats:** undo and redo (Ctrl+Z, Ctrl+Y), a list of every change with one-click revert, find and replace, print or save as PDF, and automatic saving in the browser so you can pick up where you left off.

## Tools

- **Find and replace in many files:** change the same words in many files at once and download them as a zip.
- **Make documents from a list:** put fields like `{{Name}}` in a Word or PowerPoint template and fill it from each row of an Excel or CSV list.
- **AI (optional):** refine selected text (grammar, concise, polite, simple words, translate, or your own request) and translate a whole document while keeping its layout. Add your own Claude (Anthropic) or Gemini (Google) API key in AI settings; the key stays in your browser and requests go straight to that provider.

## Languages

English (default), Korean, Spanish, Chinese, Japanese, French, German and Vietnamese.

## Limits

- The on-screen view is a preview; the saved file keeps the original layout.
- Moving paragraphs, deleting paragraphs and formatting changes are not recorded as tracked changes.
- Excel charts and pictures are not moved when rows or columns are inserted; sheets with Excel tables must have rows inserted in Excel.
- Old formats (.doc, .xls, .ppt) and password-protected files cannot be opened.

## Files

`index.html` (layout and styles), `i18n.js` (interface text), `js/` (core engine, Word, PowerPoint, Excel, tools, main), `img/` (guide character), favicons. It is a static site with no build step: open `index.html` locally or turn on GitHub Pages (Settings, Pages, deploy from the `main` branch).

Made by Hyeonho Henry Yu, Teachers College, Ball State University. [Buy me a coffee](https://buymeacoffee.com/henryyu)
