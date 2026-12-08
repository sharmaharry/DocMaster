# Design: filling the gaps in the feature table

Date: 2026-12-08. Status: awaiting review.

## Goal

Add the 11 practical features missing from the README table, without new dependencies,
and make the table describe what the library really does.

**Done means:** each feature has tests, CI passes on Ubuntu, and the README matches the code.

## Not included

- PDF find and replace, PDF table reading, DOCX page extraction: not reliable.
- Text-only format conversions.
- New batch operations.
- Decrypting Office files that need a password to open.

## Approach

Add methods to the existing handlers, following the current pattern: reached through
`engine.Excel`, `engine.Csv` and so on, returning `DocumentResult` for operations that
write a file, and never modifying the input file.

The alternative, new shared interfaces plus dispatch by file extension in
`DocMasterEngine`, adds code that nothing needs yet.

## Stages

Each stage is its own pull request and updates the README for what it adds.

### 1. Find and replace (XLSX, PPTX, CSV)

`FindAndReplace(inputPath, outputPath, find, replace)`, the same signature as Word.
Matching is case-sensitive, as in Word. An empty `find` is a failure. The result
message gives the number of replacements.

| Format | What is searched |
|---|---|
| XLSX/XLSM | Text cells. Not formulas, numbers or dates. |
| PPTX | Slide text and speaker notes, including matches split across formatting runs. |
| CSV/TSV | Every field, including the header. The delimiter is kept. |

When a match spans several runs, the replacement takes the first run's formatting.

This stage also:
- fixes the same split-run problem in Word's `FindAndReplace`;
- corrects "Remove passwords" for DOCX, XLSX and PPTX to say that only editing
  restrictions can be removed;
- corrects "Batch operations" to say it covers protection removal only, not CSV/TSV.

### 2. Extraction (XLSX, PPTX, CSV)

| Method | Behaviour |
|---|---|
| `Excel.ExtractSheets(input, output, sheetNames)` | Keeps the named sheets. An unknown name is a failure. Formulas that point to a removed sheet will break. |
| `PowerPoint.ExtractSlides(input, output, startSlide, endSlide)` | 1-based and inclusive, like PDF `ExtractPages`. |
| `Csv.ExtractRows(input, output, startRow, endRow, keepHeader = true)` | 1-based data rows, not counting the header. |

### 3. Table reading (DOCX, PPTX)

`ReadTables(path)` on both handlers returns a list of tables, each a list of rows of
cell text. A merged cell's text appears once, in its first position. A document with no
tables returns an empty list.

### 4. Merge (CSV, XLSX, PPTX)

`MergeDocuments(inputPaths, outputPath)`, the same signature as Word and PDF.

| Format | Behaviour |
|---|---|
| CSV/TSV | Appends rows under one header. Different headers are a failure. |
| XLSX/XLSM | Each input sheet becomes a sheet in the output. Repeated names get a suffix, such as `Sheet1 (2)`. Values and formulas are kept; **cell styling from the second file onwards is not**. Macros are kept from the first file only. |
| PPTX | Appends slides with their layouts, masters and images, so they keep their appearance. |

Order within the stage: CSV, XLSX, then PPTX.

## Errors

As elsewhere in the library: write operations return `DocumentResult.Fail` with a
message, including for encrypted inputs. Read operations throw.

## Testing

Write each test before its code. Cover the normal case, an invalid argument, and for
find and replace a match split across runs.

PowerPoint files made by `CreateWithSlides` have no slide master or layout, so slide
extraction and merge need a few small decks saved by PowerPoint (or another office
suite), committed under `tests/DocMaster.Tests/Fixtures/`. Output from those two
features should also be opened by hand once, since the tests cannot show that
PowerPoint accepts it.
