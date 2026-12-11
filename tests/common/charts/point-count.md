# Numeric chart point count tests

Build the SDK from its repository root:

```sh
python3 build/build.py --product word
python3 -m http.server 8000
```

Open `http://localhost:8000/tests/common/charts/point-count.html` in Chromium.
The page provides model and chart rendering checks through QUnit. The rendering
suite uses the real font engine, binary chart writer/reader, chart recalculation,
and a canvas graphics context. The shared document test host provides the editor
surroundings; chart geometry and data labels are not replaced.

Use `?suite=model` to run only the numeric-cache model checks. QUnit's `filter`
query parameter selects an individual test. The default page selects the rendering
module; model checks run separately with `suite=model`.

For editor-specific runs, first build `--product cell --product slide`.
Use the workbook setup in `tests/cell/spreadsheet-calculation/ChartsDrawTest.html`
for Cell. Open the empty workbook and load `point-count-fonts.js`,
`point-count.js` and `point-count-render.js` in that host before starting QUnit.
For Slide, use the presentation fixtures in `tests/slide/common/` with the Slide
SDK and insert a slide before loading the chart tests. The default HTML page
uses the Word host.

The bundled Abel font is an ordinary TrueType file, loaded through
`CFontFileLoader.LoadFontFromData` without font-stream obfuscation. Its source is
[Google Fonts](https://github.com/google/fonts/tree/main/ofl/abel); its SIL Open Font
License and copyright notice are included in `fonts/OFL.txt`. An alternative
ordinary TTF/OTF can be supplied with the `font` query parameter. The SDK's encoded
web-font resources should not be supplied as ordinary font data.

The page requires the existing QUnit CDN dependency. Chart snapshots may be
compared with `window.chartPointCountBaseline` supplied by a surrounding runner;
`window.chartPointCountSnapshots` exposes the explicit-count controls for that
purpose. Baselines must be captured independently for each editor host and font.
The real draw calls include path commands, pen widths, fills and brush colors;
legend positions come from the actual text and marker transforms.

The original sparse 3D-line draw loop skipped segments even when `ptCount` was
explicit. Those intentionally corrected draw calls are not compared with the
old incomplete drawing. Their geometry and layout are still compared, and
independent checks require the final segment and its logical point color.

Standard deviation and standard error bars divide by the range resolved from
the stored points instead of the raw `ptCount`. A sparse series without a
stored count must keep finite coordinates and match the explicit-count control
for both `numLit` and `numRef`. Horizontal scatter bars use the X range, or
the Y range for implicit X positions. Vertical bars use the Y range. Tests
compare the endpoints after binary reading when these ranges differ and after
editing a stacked line series. Each pass indexes the points and calculates the
mean and deviation once per series and direction. The complete sparse line
recalculation and draw must keep point-storage reads linear with standard,
fixed-value, percentage and custom error bars enabled. Custom error checks
also count reads of the stored plus and minus values and compare the drawn
endpoints for asymmetric ranges.

A range derived from the point indexes cannot exceed the worksheet row limit,
so a damaged or crafted cache cannot drive the drawing loops beyond a full
sheet. Model checks cover the bound and the direction of the range.

Line coordinates and pie sectors count point-storage reads at 256, 512, 1024 and
2048 positions with every second position filled. The geometry stages index the
stored points once per recalculation, so the number of reads grows linearly with the
range instead of scanning the storage for each position: doubling the range must
keep the read count below three times the previous one. A full recalculation and
draw are measured together, because both the coordinates and the drawn points and
sectors resolve points by their logical index.

Rendering checks also measure point-storage reads and full legend palette allocations for
ranges of 128, 256, 512 and 2048 points. Shifted 3D-line indices must take linear
storage reads during drawing. A sparse pie legend must preserve marker colors
without generating a full palette. These are operation-count assertions rather than
timing thresholds; they do not constrain the cost of other chart stages.
The point-style check covers duplicate-index precedence and replaces sparse point
storage between draws to detect stale lookup results.

Sparse pie legends also count numeric and category cache reads at 128, 256, 512
and 1024 positions, with half the positions empty. Empty legend slots, duplicate
point precedence, replacement between recalculations, deleted entries and an
explicit zero count retain their existing behavior. A sparse pie with two points
and 16,384 positions checks that the legend reuses a text measurement template
and creates display objects only for visible entries. The checks cover absent
categories, stored blank categories and stored names after binary reading.
Individually styled entries retain their own text measurements. The same
checks cover line charts with a point legend. A long label outside the visible
entries must still contribute to the width of the legend. For 2D lines spanning empty
cells, two endpoint values separated by a long gap must produce one segment with
linear point-array reads. These checks measure the legend lookup and line segment
construction stages, rather than the total cost of recalculating a chart.
