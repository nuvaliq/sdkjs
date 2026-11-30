# Horizontal-rule image regression

`horizontalRule.html` contains the automated hit-testing checks and imports four
minimal DOCX fixtures converted to DOCY. The page is registered in `tests/runAll.js`
and the browser-test workflow.

## Document created through Microsoft Word UI

`fixtures/word-ui-default-line.docx` was saved by Microsoft Word for Mac 16.115.2
on 2026-11-30. Its XML has not been edited. The document embeds Word's bundled
`Default Line.gif` as a VML image with `o:hr="t"` and `o:hrpct="0"`. This is an
additional manual reproducer; it is not loaded by the four-fixture automated test.

To create the same object in the Russian Word UI:

1. Create a document and enter some text.
2. Choose **Формат → Границы и заливка…**.
3. Click **Горизонтальная линия…**.
4. Select **Default Line.gif** from the built-in `Lines` directory and insert it.
5. Save the document as DOCX and open it in the document editor.

In English the command is **Format → Borders and Shading → Horizontal Line**.
The exact Russian UI path above was exercised; the English names are translations.

The imported object is an inline `CImageShape` with horizontal-rule geometry.
Before this fix, the real browser reports `this.hitInRect is not a function`
already while opening this document. With the fix, the image can be selected
with the mouse and adjacent text can be edited. Saving, downloading the saved
file, and opening an independently uploaded copy also complete without that error.

## Separate size/round-trip limitation

For this Word document, the source width is 311.5 pt (109.8903 mm). The current
editor initially displays 159.2086 mm; a saved copy reopens at 109.8903 mm without
the HR flag. Thus the first import already differs from Word. This change only
repairs hit testing; it does not resolve the import/round-trip size difference or
preservation of the HR flag. The embedded image bytes remain unchanged.
