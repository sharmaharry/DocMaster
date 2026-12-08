# Extraction Implementation Plan (stage 2 of 4)

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Extract rows from CSV/TSV, sheets from Excel and slides from PowerPoint into new files.

**Architecture:** One method per handler. The Office methods copy the input and then delete what was not asked for, including every leftover trace of it. A small shared `PathGuard` replaces the path checks now inside `TextReplacer`.

**Tech Stack:** .NET 10, DocumentFormat.OpenXml 3.5.1, CsvHelper 31.0.2, xUnit 2.7.0.

**Spec:** `docs/superpowers/specs/2026-12-08-missing-document-features-design.md`

## Global Constraints

- No new dependencies.
- The input file is never modified. Failures return `DocumentResult.Fail`; nothing throws, and no output file is left behind.
- Removed rows, sheets and slides must not remain anywhere in the output file.
- Every public member has an XML doc comment. The build stays at 0 warnings.
- Work on branch `feature/extraction`.
- Commit as the owner with no AI attribution lines:
  `git -c user.name="Heera Sharma" -c user.email="35961880+sharmaharry@users.noreply.github.com" commit -m "..."`
- Only a `Passed!` or `Failed!` line counts as a test result. Windows Smart App Control can block a new test DLL while `dotnet test` still exits 0. Do not disable it.

## Review Focus

1. Excel text from a removed sheet left in the shared string table (Task 2).
2. A kept slide that links to a removed slide: the removed slide's file must not survive (Task 3).
3. Excel defined names tied to a sheet by position: renumbered, or the workbook is damaged (Task 2).
4. A pivot table cache holding a copy of removed data: refused (Task 2).
5. CSV quoted fields containing line breaks: counted as one row (Task 1).

---

### Task 1: Path guard and CSV rows

**Files:**
- Create: `src/DocMaster/Common/PathGuard.cs`
- Modify: `src/DocMaster/Common/TextReplacer.cs` (`Validate`), `src/DocMaster/Csv/CsvHandler.cs`
- Test: `tests/DocMaster.Tests/CsvHandlerTests.cs`

**Interfaces:**
- Produces: `internal static DocumentResult? PathGuard.Check(string inputPath, string outputPath)` in `DocMaster.Common`.
- Produces: `public DocumentResult CsvHandler.ExtractRows(string inputPath, string outputPath, int startRow, int endRow, bool keepHeader = true)`

- [ ] **Step 1: Create the branch and commit this plan**

```bash
git switch -c feature/extraction
git add docs/superpowers/plans
git -c user.name="Heera Sharma" -c user.email="35961880+sharmaharry@users.noreply.github.com" commit -m "Add plan for extraction"
```

- [ ] **Step 2: Write the failing tests**

Add inside `CsvHandlerTests`:

```csharp
    private string WriteCsv(string name, string content)
    {
        var path = Path.Combine(_testDir, name);
        File.WriteAllText(path, content);
        return path;
    }

    [Fact]
    public void ExtractRows_KeepsHeaderByDefault()
    {
        var input = WriteCsv("rows.csv", "id,note\n1,\"two\nlines\"\n2,b\n3,c\n");
        var output = Path.Combine(_testDir, "rows-out.csv");

        var result = _handler.ExtractRows(input, output, 1, 2);

        Assert.True(result.Success, result.Message);
        var grid = _handler.ReadAsGrid(output, ",");
        Assert.Equal(3, grid.Count);
        Assert.Equal(new[] { "id", "note" }, grid[0]);
        Assert.Equal(new[] { "1", "two\nlines" }, grid[1]);
        Assert.Equal(new[] { "2", "b" }, grid[2]);
    }

    [Fact]
    public void ExtractRows_CanLeaveOutHeader()
    {
        var input = WriteCsv("nohead.tsv", "id\tnote\n1\ta\n2\tb\n");
        var output = Path.Combine(_testDir, "nohead-out.tsv");

        _handler.ExtractRows(input, output, 2, 2, keepHeader: false);

        Assert.Equal("2\tb", File.ReadAllText(output).TrimEnd());
    }

    [Theory]
    [InlineData(0, 1)]
    [InlineData(2, 1)]
    [InlineData(1, 3)]
    public void ExtractRows_InvalidRange_Fails(int start, int end)
    {
        var input = WriteCsv("range.csv", "id\n1\n2\n");
        var output = Path.Combine(_testDir, "range-out.csv");

        var result = _handler.ExtractRows(input, output, start, end);

        Assert.False(result.Success);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void ExtractRows_NonUtf8Input_Fails()
    {
        var input = Path.Combine(_testDir, "ansi-rows.csv");
        File.WriteAllBytes(input, System.Text.Encoding.Latin1.GetBytes("city\nZürich\n"));

        var result = _handler.ExtractRows(input, Path.Combine(_testDir, "ansi-rows-out.csv"), 1, 1);

        Assert.False(result.Success);
        Assert.Contains("UTF-8", result.Message);
    }

    [Fact]
    public void ExtractRows_OutputSameAsInput_Fails()
    {
        var input = WriteCsv("same-rows.csv", "id\n1\n");

        var result = _handler.ExtractRows(input, input, 1, 1);

        Assert.False(result.Success);
        Assert.Equal("id\n1\n", File.ReadAllText(input));
    }
```

- [ ] **Step 3: Run and confirm failure**

Run: `dotnet test DocMaster.sln --filter "FullyQualifiedName~CsvHandlerTests.ExtractRows"`
Expected: build error `CS1061: 'CsvHandler' does not contain a definition for 'ExtractRows'`.

- [ ] **Step 4: Create `src/DocMaster/Common/PathGuard.cs`**

```csharp
namespace DocMaster.Common;

/// <summary>
/// Checks shared by operations that read one file and write another.
/// </summary>
internal static class PathGuard
{
    public static DocumentResult? Check(string inputPath, string outputPath)
    {
        if (string.IsNullOrWhiteSpace(inputPath) || string.IsNullOrWhiteSpace(outputPath))
            return DocumentResult.Fail("Both an input and an output path are required.");

        var comparison = OperatingSystem.IsWindows()
            ? StringComparison.OrdinalIgnoreCase
            : StringComparison.Ordinal;
        try
        {
            if (string.Equals(Path.GetFullPath(inputPath), Path.GetFullPath(outputPath), comparison))
                return DocumentResult.Fail("The output path must differ from the input path.");
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Invalid path: {ex.Message}");
        }

        return null;
    }
}
```

In `TextReplacer.cs`, replace the whole `Validate` method with:

```csharp
    public static DocumentResult? Validate(string inputPath, string outputPath, string find) =>
        string.IsNullOrEmpty(find)
            ? DocumentResult.Fail("The text to find cannot be empty.")
            : PathGuard.Check(inputPath, outputPath);
```

- [ ] **Step 5: Add the CSV method and share the file reading**

In `CsvHandler.cs`, inside `FindAndReplace`, replace the statements from `var delimiter = Path.GetExtension(inputPath)` down to the closing brace of the `using (var reader ...)` block with:

```csharp
            var delimiter = DelimiterFor(inputPath);
            var encoding = ReadEncoding(inputPath);
```

Then add after `FindAndReplace`:

```csharp
    /// <summary>
    /// Copy a range of data rows (1-based, not counting the header) into a new file
    /// </summary>
    public DocumentResult ExtractRows(string inputPath, string outputPath, int startRow, int endRow,
        bool keepHeader = true)
    {
        var invalid = PathGuard.Check(inputPath, outputPath);
        if (invalid != null) return invalid;

        try
        {
            var delimiter = DelimiterFor(inputPath);
            var encoding = ReadEncoding(inputPath);
            var grid = ReadAsGrid(inputPath, delimiter);
            var dataRows = Math.Max(0, grid.Count - 1);
            if (startRow < 1 || endRow < startRow || endRow > dataRows)
                return DocumentResult.Fail(
                    $"Invalid row range {startRow}-{endRow}. File has {dataRows} data rows.");

            // grid[0] is the header, so data row n is grid[n]
            var rows = grid.Skip(startRow).Take(endRow - startRow + 1);
            if (keepHeader) rows = rows.Prepend(grid[0]);

            var output = new StringBuilder();
            foreach (var row in rows)
                output.AppendLine(string.Join(delimiter, row.Select(f => EscapeField(f, delimiter))));

            File.WriteAllText(outputPath, output.ToString(), encoding);
            return DocumentResult.Ok($"Extracted rows {startRow}-{endRow}.", outputPath);
        }
        catch (DecoderFallbackException)
        {
            return DocumentResult.Fail("The file is not UTF-8 or UTF-16 text. Save it as UTF-8 and try again.");
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to extract rows: {ex.Message}");
        }
    }

    private string DelimiterFor(string path) =>
        Path.GetExtension(path).Equals(".tsv", StringComparison.OrdinalIgnoreCase) ? "\t" : DetectDelimiter(path);

    private static Encoding ReadEncoding(string path)
    {
        // Decode strictly: other encodings would silently turn accented characters into U+FFFD
        var strictUtf8 = new UTF8Encoding(false, throwOnInvalidBytes: true);
        using var reader = new StreamReader(path, strictUtf8, true);
        reader.ReadToEnd();
        return reader.CurrentEncoding;
    }
```

- [ ] **Step 6: Run all tests**

Run: `dotnet test DocMaster.sln`
Expected: `Passed!`, 154 tests.

- [ ] **Step 7: Commit**

```bash
git add src/DocMaster tests/DocMaster.Tests/CsvHandlerTests.cs
git -c user.name="Heera Sharma" -c user.email="35961880+sharmaharry@users.noreply.github.com" commit -m "Add CSV row extraction"
```

---

### Task 2: Excel sheets

**Files:**
- Modify: `src/DocMaster/Excel/ExcelHandler.cs` (add before `IsProtected`; add `using System.Text.RegularExpressions;`)
- Test: `tests/DocMaster.Tests/ExcelHandlerTests.cs`

**Interfaces:**
- Consumes: `PathGuard.Check` (Task 1), `Word.WordHandler.IsFileEncrypted(string)`.
- Produces: `public DocumentResult ExcelHandler.ExtractSheets(string inputPath, string outputPath, IEnumerable<string> sheetNames)`

- [ ] **Step 1: Write the failing tests**

Add inside `ExcelHandlerTests`:

```csharp
    // Three sheets. "Secret" comes first so that kept sheets change position.
    private string CreateThreeSheets(string name,
        Action<DocumentFormat.OpenXml.Packaging.WorkbookPart>? customize = null)
    {
        var path = Path.Combine(_testDir, name);
        _handler.CreateFromData(path, new() { new() { "x" } }, "Secret");
        using var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(path, true);
        var workbookPart = doc.WorkbookPart!;
        var strings = workbookPart.AddNewPart<DocumentFormat.OpenXml.Packaging.SharedStringTablePart>();
        strings.SharedStringTable = new DocumentFormat.OpenXml.Spreadsheet.SharedStringTable(
            new[] { "salary-data", "public-data", "other-data" }.Select(text =>
                new DocumentFormat.OpenXml.Spreadsheet.SharedStringItem(
                    new DocumentFormat.OpenXml.Spreadsheet.Text(text))));

        var sheets = workbookPart.Workbook!.Sheets!;
        var first = workbookPart.WorksheetParts.First();
        SetSharedCell(first, 0);
        foreach (var (sheetName, id) in new[] { ("Public", 2u), ("Other", 3u) })
        {
            var part = workbookPart.AddNewPart<DocumentFormat.OpenXml.Packaging.WorksheetPart>();
            part.Worksheet = new DocumentFormat.OpenXml.Spreadsheet.Worksheet(
                new DocumentFormat.OpenXml.Spreadsheet.SheetData(
                    new DocumentFormat.OpenXml.Spreadsheet.Row(
                        new DocumentFormat.OpenXml.Spreadsheet.Cell { CellReference = "A1" }) { RowIndex = 1 }));
            SetSharedCell(part, (int)id - 1);
            sheets.Append(new DocumentFormat.OpenXml.Spreadsheet.Sheet
            {
                Id = workbookPart.GetIdOfPart(part), SheetId = id, Name = sheetName
            });
        }

        customize?.Invoke(workbookPart);
        return path;
    }

    private static void SetSharedCell(DocumentFormat.OpenXml.Packaging.WorksheetPart part, int index)
    {
        var cell = part.Worksheet!.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().First();
        cell.DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.SharedString;
        cell.CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue(index.ToString());
    }

    private static void AssertValid(string path)
    {
        using var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(path, false);
        var errors = new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(doc);
        Assert.Equal(Array.Empty<string>(), errors.Select(e => e.Description).ToArray());
    }

    private static string AllXml(string path)
    {
        using var zip = System.IO.Compression.ZipFile.OpenRead(path);
        return string.Concat(zip.Entries.Select(e =>
        {
            using var reader = new StreamReader(e.Open());
            return reader.ReadToEnd();
        }));
    }

    [Fact]
    public void ExtractSheets_KeepsNamedSheetsInWorkbookOrder()
    {
        var input = CreateThreeSheets("three.xlsx");
        var output = Path.Combine(_testDir, "two.xlsx");

        var result = _handler.ExtractSheets(input, output, new[] { "Other", "Public" });

        Assert.True(result.Success, result.Message);
        Assert.Equal(new[] { "Public", "Other" }, _handler.GetSheetNames(output));
        Assert.Equal("public-data", _handler.GetCellValue(output, "Public", "A1"));
        Assert.Equal("other-data", _handler.GetCellValue(output, "Other", "A1"));
        Assert.Equal(3, _handler.GetSheetNames(input).Count);
        AssertValid(output);
    }

    [Fact]
    public void ExtractSheets_LeavesNoTraceOfRemovedData()
    {
        var input = CreateThreeSheets("trace.xlsx");
        var output = Path.Combine(_testDir, "trace-out.xlsx");

        _handler.ExtractSheets(input, output, new[] { "Public" });

        var xml = AllXml(output);
        Assert.Contains("public-data", xml);
        Assert.DoesNotContain("salary-data", xml);
        Assert.DoesNotContain("Secret", xml);
    }

    [Fact]
    public void ExtractSheets_RenumbersAndRemovesDefinedNames()
    {
        var input = CreateThreeSheets("names.xlsx", wb => wb.Workbook!.DefinedNames =
            new DocumentFormat.OpenXml.Spreadsheet.DefinedNames(
                new DocumentFormat.OpenXml.Spreadsheet.DefinedName("Public!$A$1") { Name = "Local", LocalSheetId = 1 },
                new DocumentFormat.OpenXml.Spreadsheet.DefinedName("Secret!$A$1") { Name = "Gone" }));
        var output = Path.Combine(_testDir, "names-out.xlsx");

        _handler.ExtractSheets(input, output, new[] { "Public" });

        using var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(output, false);
        var name = doc.WorkbookPart!.Workbook!.DefinedNames!
            .Elements<DocumentFormat.OpenXml.Spreadsheet.DefinedName>().Single();
        Assert.Equal("Local", name.Name!.Value);
        Assert.Equal(0u, name.LocalSheetId!.Value);
    }

    [Fact]
    public void ExtractSheets_ReportsFormulasThatPointToRemovedSheets()
    {
        var input = CreateThreeSheets("refs.xlsx", wb =>
        {
            var cell = wb.WorksheetParts.Last().Worksheet!
                .Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().First();
            cell.DataType = null;
            cell.CellValue = null;
            cell.CellFormula = new DocumentFormat.OpenXml.Spreadsheet.CellFormula("Secret!A1");
        });

        var result = _handler.ExtractSheets(input, Path.Combine(_testDir, "refs-out.xlsx"),
            new[] { "Public", "Other" });

        Assert.Equal("Extracted 2 sheet(s). 1 formula(s) refer to removed sheets and will break.", result.Message);
    }

    [Theory]
    [InlineData("Nope")]
    [InlineData(null)]
    public void ExtractSheets_UnknownOrNoSheet_Fails(string? name)
    {
        var input = CreateThreeSheets("bad.xlsx");
        var output = Path.Combine(_testDir, "bad-out.xlsx");

        var result = _handler.ExtractSheets(input, output,
            name == null ? Array.Empty<string>() : new[] { name });

        Assert.False(result.Success);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void ExtractSheets_PivotCacheOfRemovedSheet_Fails()
    {
        var input = CreateThreeSheets("pivot.xlsx", wb =>
        {
            var cache = wb.AddNewPart<DocumentFormat.OpenXml.Packaging.PivotTableCacheDefinitionPart>();
            cache.PivotCacheDefinition = new DocumentFormat.OpenXml.Spreadsheet.PivotCacheDefinition(
                new DocumentFormat.OpenXml.Spreadsheet.CacheSource(
                    new DocumentFormat.OpenXml.Spreadsheet.WorksheetSource { Sheet = "Secret", Reference = "A1" })
                { Type = DocumentFormat.OpenXml.Spreadsheet.SourceValues.Worksheet });
        });
        var output = Path.Combine(_testDir, "pivot-out.xlsx");

        var result = _handler.ExtractSheets(input, output, new[] { "Public" });

        Assert.False(result.Success);
        Assert.Contains("pivot", result.Message);
        Assert.False(File.Exists(output));
    }
```

- [ ] **Step 2: Run and confirm failure**

Run: `dotnet test DocMaster.sln --filter "FullyQualifiedName~ExcelHandlerTests.ExtractSheets"`
Expected: build error `CS1061: 'ExcelHandler' does not contain a definition for 'ExtractSheets'`.

- [ ] **Step 3: Add the method**

```csharp
    /// <summary>
    /// Copy the named sheets into a new workbook. Formulas that refer to a removed sheet will break.
    /// </summary>
    public DocumentResult ExtractSheets(string inputPath, string outputPath, IEnumerable<string> sheetNames)
    {
        var copied = false;
        var invalid = PathGuard.Check(inputPath, outputPath);
        if (invalid != null) return invalid;
        if (Word.WordHandler.IsFileEncrypted(inputPath)) return DocumentResult.Fail("File is encrypted.");

        var wanted = sheetNames?.ToHashSet() ?? new HashSet<string>();
        if (wanted.Count == 0) return DocumentResult.Fail("Name at least one sheet.");

        try
        {
            var existing = GetSheetNames(inputPath);
            var unknown = wanted.Except(existing).ToList();
            if (unknown.Count > 0)
                return DocumentResult.Fail($"Sheet not found: {string.Join(", ", unknown)}");

            var removedNames = existing.Except(wanted).ToList();
            using (var source = SpreadsheetDocument.Open(inputPath, false))
            {
                // A pivot cache keeps its own copy of the source data
                var leaks = removedNames.Count > 0 && source.WorkbookPart!.PivotTableCacheDefinitionParts.Any(p =>
                {
                    var sheet = p.PivotCacheDefinition?.CacheSource?.WorksheetSource?.Sheet?.Value;
                    return sheet == null || removedNames.Contains(sheet);
                });
                if (leaks)
                    return DocumentResult.Fail(
                        "A pivot table cache may hold data from a removed sheet. Remove the pivot table first.");
            }

            File.Copy(inputPath, outputPath, true);
            copied = true;
            using var doc = SpreadsheetDocument.Open(outputPath, true);
            var workbookPart = doc.WorkbookPart!;
            var workbook = workbookPart.Workbook!;
            var sheets = workbook.Sheets!.Elements<Sheet>().ToList();
            var kept = sheets.Where(s => wanted.Contains(s.Name!.Value!)).ToList();

            RemoveDefinedNames(workbook, sheets, kept, removedNames);

            foreach (var sheet in sheets.Except(kept))
            {
                var part = workbookPart.GetPartById(sheet.Id!.Value!);
                sheet.Remove();
                workbookPart.DeletePart(part);
            }

            // The calculation chain lists cells by sheet; Excel rebuilds it when missing
            if (workbookPart.CalculationChainPart != null)
                workbookPart.DeletePart(workbookPart.CalculationChainPart);

            SelectFirstVisibleSheet(workbookPart, kept);
            PruneSharedStrings(workbookPart);

            var broken = workbookPart.WorksheetParts
                .SelectMany(p => p.Worksheet!.Descendants<CellFormula>())
                .Count(f => removedNames.Any(name => RefersToSheet(f.Text, name)));

            workbook.Save();
            var message = $"Extracted {kept.Count} sheet(s).";
            if (broken > 0)
                message += $" {broken} formula(s) refer to removed sheets and will break.";
            return DocumentResult.Ok(message, outputPath);
        }
        catch (Exception ex)
        {
            // Only delete what this call created, never a file that was already there
            if (copied && File.Exists(outputPath)) File.Delete(outputPath);
            return DocumentResult.Fail($"Failed to extract sheets: {ex.Message}");
        }
    }

    private static bool RefersToSheet(string formula, string sheet) =>
        formula.Contains($"'{sheet.Replace("'", "''")}'!", StringComparison.OrdinalIgnoreCase)
        || Regex.IsMatch(formula, $@"(?<![\w'.]){Regex.Escape(sheet)}!", RegexOptions.IgnoreCase);

    private static void RemoveDefinedNames(Workbook workbook, List<Sheet> sheets, List<Sheet> kept,
        List<string> removedNames)
    {
        if (workbook.DefinedNames == null) return;

        foreach (var name in workbook.DefinedNames.Elements<DefinedName>().ToList())
        {
            // A sheet-level name identifies its sheet by position
            if (name.LocalSheetId?.Value is { } position)
            {
                var index = kept.IndexOf(sheets[(int)position]);
                if (index < 0)
                {
                    name.Remove();
                    continue;
                }

                name.LocalSheetId = (uint)index;
            }

            if (removedNames.Any(removed => RefersToSheet(name.Text, removed)))
                name.Remove();
        }

        if (!workbook.DefinedNames.HasChildren) workbook.DefinedNames.Remove();
    }

    private static void SelectFirstVisibleSheet(WorkbookPart workbookPart, List<Sheet> kept)
    {
        var active = kept.FindIndex(s => s.State == null || s.State.Value == SheetStateValues.Visible);
        if (active < 0)
        {
            // A workbook must show at least one sheet
            kept[0].State = null;
            active = 0;
        }

        foreach (var view in workbookPart.Workbook!.BookViews?.Elements<WorkbookView>()
                     ?? Enumerable.Empty<WorkbookView>())
        {
            view.ActiveTab = (uint)active;
            view.FirstSheet = null;
        }

        for (var i = 0; i < kept.Count; i++)
        {
            if (workbookPart.GetPartById(kept[i].Id!.Value!) is not WorksheetPart part) continue;
            foreach (var view in part.Worksheet!.Descendants<SheetView>())
                view.TabSelected = i == active ? true : null;
        }
    }

    private static void PruneSharedStrings(WorkbookPart workbookPart)
    {
        var table = workbookPart.SharedStringTablePart?.SharedStringTable;
        if (table == null) return;

        var items = table.Elements<SharedStringItem>().ToList();
        var used = new List<SharedStringItem>();
        var newIndex = new Dictionary<int, int>();
        var cells = workbookPart.WorksheetParts
            .SelectMany(p => p.Worksheet!.Descendants<Cell>())
            .Where(c => c.DataType?.Value == CellValues.SharedString);

        foreach (var cell in cells)
        {
            if (!int.TryParse(cell.CellValue?.Text, out var old) || old < 0 || old >= items.Count) continue;
            if (!newIndex.TryGetValue(old, out var index))
            {
                index = used.Count;
                newIndex[old] = index;
                used.Add(items[old]);
            }

            cell.CellValue = new CellValue(index.ToString());
        }

        table.RemoveAllChildren<SharedStringItem>();
        table.Append(used);
        table.Count = null;
        table.UniqueCount = null;
        table.Save();
    }
```

- [ ] **Step 4: Run all tests**

Run: `dotnet test DocMaster.sln`
Expected: `Passed!`, 161 tests.

- [ ] **Step 5: Commit**

```bash
git add src/DocMaster/Excel/ExcelHandler.cs tests/DocMaster.Tests/ExcelHandlerTests.cs
git -c user.name="Heera Sharma" -c user.email="35961880+sharmaharry@users.noreply.github.com" commit -m "Add Excel sheet extraction"
```

---

### Task 3: PowerPoint slides

**Files:**
- Modify: `src/DocMaster/PowerPoint/PowerPointHandler.cs` (add before `IsProtected`)
- Modify: `README.md` (feature table, API examples)
- Test: `tests/DocMaster.Tests/PowerPointHandlerTests.cs`

**Interfaces:**
- Consumes: `PathGuard.Check` (Task 1), `Word.WordHandler.IsFileEncrypted(string)`, existing `GetSlideCount`.
- Produces: `public DocumentResult PowerPointHandler.ExtractSlides(string inputPath, string outputPath, int startSlide, int endSlide)`

- [ ] **Step 1: Write the failing tests**

Add inside `PowerPointHandlerTests`:

```csharp
    private string CreateFourSlides(string name,
        Action<DocumentFormat.OpenXml.Packaging.PresentationPart,
            List<DocumentFormat.OpenXml.Packaging.SlidePart>>? customize = null)
    {
        var path = Path.Combine(_testDir, name);
        _handler.CreateWithSlides(path, new() { ("One", "a"), ("Two", "b"), ("Three", "c"), ("Four", "d") });
        using var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(path, true);
        var presentationPart = doc.PresentationPart!;
        var slides = presentationPart.Presentation!.SlideIdList!
            .Elements<DocumentFormat.OpenXml.Presentation.SlideId>()
            .Select(id => (DocumentFormat.OpenXml.Packaging.SlidePart)presentationPart.GetPartById(id.RelationshipId!))
            .ToList();
        customize?.Invoke(presentationPart, slides);
        return path;
    }

    private static void LinkSlide(DocumentFormat.OpenXml.Packaging.SlidePart from,
        DocumentFormat.OpenXml.Packaging.SlidePart to)
    {
        from.AddPart(to);
        from.Slide!.Descendants<DocumentFormat.OpenXml.Drawing.RunProperties>().First().Append(
            new DocumentFormat.OpenXml.Drawing.HyperlinkOnClick
            {
                Id = from.GetIdOfPart(to), Action = "ppaction://hlinksldjump"
            });
    }

    private static int SlideFileCount(string path)
    {
        using var zip = System.IO.Compression.ZipFile.OpenRead(path);
        return zip.Entries.Count(e => System.Text.RegularExpressions.Regex.IsMatch(
            e.FullName, @"slides/slide\d*\.xml$"));
    }

    [Fact]
    public void ExtractSlides_KeepsTheRange()
    {
        var input = CreateFourSlides("four.pptx");
        var output = Path.Combine(_testDir, "middle.pptx");

        var result = _handler.ExtractSlides(input, output, 2, 3);

        Assert.True(result.Success, result.Message);
        Assert.Equal(2, _handler.GetSlideCount(output));
        Assert.Contains("Two", _handler.GetSlideText(output, 1));
        Assert.Contains("Three", _handler.GetSlideText(output, 2));
        Assert.Equal(4, _handler.GetSlideCount(input));
    }

    [Fact]
    public void ExtractSlides_RemovedSlidesLeaveNoFiles_EvenWhenLinked()
    {
        // Kept slide 1 links to removed slide 3; removed slides 3 and 4 link to each other
        var input = CreateFourSlides("linked.pptx", (_, s) =>
        {
            LinkSlide(s[0], s[2]);
            LinkSlide(s[2], s[3]);
            LinkSlide(s[3], s[2]);
        });
        var output = Path.Combine(_testDir, "linked-out.pptx");

        var result = _handler.ExtractSlides(input, output, 1, 2);

        Assert.True(result.Success, result.Message);
        Assert.Equal(2, SlideFileCount(output));
        using var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(output, false);
        Assert.Empty(doc.PresentationPart!.SlideParts
            .SelectMany(p => p.Slide!.Descendants<DocumentFormat.OpenXml.Drawing.HyperlinkOnClick>()));
    }

    [Fact]
    public void ExtractSlides_UpdatesSectionsAndCustomShows()
    {
        var input = CreateFourSlides("sections.pptx", (presentationPart, slides) =>
        {
            var presentation = presentationPart.Presentation!;
            presentation.CustomShowList = new DocumentFormat.OpenXml.Presentation.CustomShowList(
                new DocumentFormat.OpenXml.Presentation.CustomShow(
                    new DocumentFormat.OpenXml.Presentation.SlideList(
                        new DocumentFormat.OpenXml.Presentation.SlideListEntry
                        {
                            Id = presentationPart.GetIdOfPart(slides[3])
                        })) { Name = "Short", Id = 0 });
            presentation.Append(new DocumentFormat.OpenXml.Presentation.PresentationExtensionList(
                new DocumentFormat.OpenXml.Presentation.PresentationExtension(
                    new DocumentFormat.OpenXml.Office2010.PowerPoint.SectionList(
                        new DocumentFormat.OpenXml.Office2010.PowerPoint.Section(
                            new DocumentFormat.OpenXml.Office2010.PowerPoint.SectionSlideIdList(
                                new DocumentFormat.OpenXml.Office2010.PowerPoint.SectionSlideIdListEntry { Id = 256 },
                                new DocumentFormat.OpenXml.Office2010.PowerPoint.SectionSlideIdListEntry { Id = 259 }))
                        { Name = "All", Id = "{00000000-0000-0000-0000-000000000001}" }))
                { Uri = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}" }));
        });
        var output = Path.Combine(_testDir, "sections-out.pptx");

        var result = _handler.ExtractSlides(input, output, 1, 1);

        Assert.True(result.Success, result.Message);
        using var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(output, false);
        var saved = doc.PresentationPart!.Presentation!;
        Assert.Null(saved.CustomShowList);
        var entry = saved.Descendants<DocumentFormat.OpenXml.Office2010.PowerPoint.SectionSlideIdListEntry>().Single();
        Assert.Equal(256u, entry.Id!.Value);
    }

    [Theory]
    [InlineData(0, 1)]
    [InlineData(3, 2)]
    [InlineData(1, 5)]
    public void ExtractSlides_InvalidRange_Fails(int start, int end)
    {
        var input = CreateFourSlides("range.pptx");
        var output = Path.Combine(_testDir, "range-out.pptx");

        var result = _handler.ExtractSlides(input, output, start, end);

        Assert.False(result.Success);
        Assert.False(File.Exists(output));
    }
```

- [ ] **Step 2: Run and confirm failure**

Run: `dotnet test DocMaster.sln --filter "FullyQualifiedName~PowerPointHandlerTests.ExtractSlides"`
Expected: build error `CS1061: 'PowerPointHandler' does not contain a definition for 'ExtractSlides'`.

- [ ] **Step 3: Add the method**

```csharp
    /// <summary>
    /// Copy a range of slides (1-based, inclusive) into a new presentation
    /// </summary>
    public DocumentResult ExtractSlides(string inputPath, string outputPath, int startSlide, int endSlide)
    {
        var copied = false;
        var invalid = PathGuard.Check(inputPath, outputPath);
        if (invalid != null) return invalid;
        if (Word.WordHandler.IsFileEncrypted(inputPath)) return DocumentResult.Fail("File is encrypted.");

        try
        {
            var total = GetSlideCount(inputPath);
            if (startSlide < 1 || endSlide < startSlide || endSlide > total)
                return DocumentResult.Fail(
                    $"Invalid slide range {startSlide}-{endSlide}. Presentation has {total} slides.");

            File.Copy(inputPath, outputPath, true);
            copied = true;
            using var doc = PresentationDocument.Open(outputPath, true);
            var presentationPart = doc.PresentationPart!;
            var presentation = presentationPart.Presentation!;

            var removed = presentation.SlideIdList!.Elements<SlideId>()
                .Where((_, i) => i < startSlide - 1 || i >= endSlide)
                .ToList();
            var removedParts = removed
                .Select(id => (OpenXmlPart)presentationPart.GetPartById(id.RelationshipId!))
                .ToHashSet();
            var removedIds = removed.Select(id => id.Id!.Value).ToHashSet();
            var removedRelationships = removed.Select(id => id.RelationshipId!.Value!).ToHashSet();

            // Links between slides would otherwise keep a removed slide inside the file
            foreach (var slidePart in presentationPart.SlideParts.ToList())
            {
                foreach (var link in slidePart.Parts.Where(p => removedParts.Contains(p.OpenXmlPart)).ToList())
                {
                    var clicks = slidePart.Slide!.Descendants<Drawing.HyperlinkOnClick>()
                        .Where(h => h.Id?.Value == link.RelationshipId).ToList();
                    clicks.ForEach(h => h.Remove());
                    var hovers = slidePart.Slide.Descendants<Drawing.HyperlinkOnHover>()
                        .Where(h => h.Id?.Value == link.RelationshipId).ToList();
                    hovers.ForEach(h => h.Remove());
                    slidePart.DeletePart(link.RelationshipId);
                }
            }

            foreach (var entry in presentation.Descendants<SlideListEntry>().ToList())
            {
                if (removedRelationships.Contains(entry.Id!.Value!)) entry.Remove();
            }

            foreach (var show in presentation.Descendants<CustomShow>().ToList())
            {
                if (!show.Descendants<SlideListEntry>().Any()) show.Remove();
            }

            if (presentation.CustomShowList is { HasChildren: false } emptyList) emptyList.Remove();

            foreach (var entry in presentation
                         .Descendants<DocumentFormat.OpenXml.Office2010.PowerPoint.SectionSlideIdListEntry>()
                         .ToList())
            {
                if (removedIds.Contains(entry.Id!.Value)) entry.Remove();
            }

            foreach (var slideId in removed)
            {
                var part = presentationPart.GetPartById(slideId.RelationshipId!);
                slideId.Remove();
                presentationPart.DeletePart(part);
            }

            presentation.Save();
            return DocumentResult.Ok($"Extracted slides {startSlide}-{endSlide}.", outputPath);
        }
        catch (Exception ex)
        {
            // Only delete what this call created, never a file that was already there
            if (copied && File.Exists(outputPath)) File.Delete(outputPath);
            return DocumentResult.Fail($"Failed to extract slides: {ex.Message}");
        }
    }
```

- [ ] **Step 4: Run all tests**

Run: `dotnet test DocMaster.sln`
Expected: `Passed!`, 167 tests.

- [ ] **Step 5: Update the README**

Replace the `Extract pages` row of the feature table with:

```markdown
| Extract pages | — | By sheet | By slide | By row range | Yes |
```

Add to the Excel, PowerPoint and CSV example blocks respectively:

```csharp
engine.Excel.ExtractSheets("book.xlsx", "summary.xlsx", new[] { "Summary" });
```

```csharp
engine.PowerPoint.ExtractSlides("deck.pptx", "part.pptx", startSlide: 2, endSlide: 4);
```

```csharp
engine.Csv.ExtractRows("people.csv", "first100.csv", startRow: 1, endRow: 100);
```

- [ ] **Step 6: Verify and commit**

Run: `dotnet build DocMaster.sln -c Release --no-incremental`
Expected: `0 Warning(s)`, `0 Error(s)`.

```bash
git add src/DocMaster/PowerPoint/PowerPointHandler.cs tests/DocMaster.Tests/PowerPointHandlerTests.cs README.md
git -c user.name="Heera Sharma" -c user.email="35961880+sharmaharry@users.noreply.github.com" commit -m "Add PowerPoint slide extraction"
```

---

### Task 4: Check against real decks (waits for sample files from the owner)

**Files:**
- Create: `tests/DocMaster.Tests/Fixtures/*.pptx` (2–3 decks saved by PowerPoint or similar, nothing private)
- Modify: `tests/DocMaster.Tests/DocMaster.Tests.csproj`
- Create: `tests/DocMaster.Tests/RealDeckTests.cs`

Skip this task if no files have been supplied, and say so in the pull request. Do not add an empty test: xUnit fails a theory with no data.

- [ ] **Step 1: Copy fixtures to the test output**

Add to the test project:

```xml
  <ItemGroup>
    <None Include="Fixtures\**" CopyToOutputDirectory="PreserveNewest" />
  </ItemGroup>
```

- [ ] **Step 2: Write the test**

```csharp
using DocMaster.PowerPoint;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace DocMaster.Tests;

public class RealDeckTests
{
    public static IEnumerable<object[]> Decks() =>
        Directory.GetFiles(Path.Combine(AppContext.BaseDirectory, "Fixtures"), "*.pptx")
            .Select(path => new object[] { path });

    [Theory]
    [MemberData(nameof(Decks))]
    public void ExtractSlides_FirstSlide_AddsNoValidationErrors(string input)
    {
        var output = Path.Combine(Path.GetTempPath(), $"deck_{Guid.NewGuid():N}.pptx");
        try
        {
            var result = new PowerPointHandler().ExtractSlides(input, output, 1, 1);

            Assert.True(result.Success, result.Message);
            Assert.Empty(Errors(output).Except(Errors(input)));
        }
        finally
        {
            File.Delete(output);
        }
    }

    private static List<string> Errors(string path)
    {
        using var doc = PresentationDocument.Open(path, false);
        return new OpenXmlValidator().Validate(doc).Select(e => e.Description).Distinct().ToList();
    }
}
```

- [ ] **Step 3: Run, open one output in PowerPoint by hand, and commit**

Run: `dotnet test DocMaster.sln`
Expected: `Passed!`, 167 tests plus one per deck.

```bash
git add tests/DocMaster.Tests
git -c user.name="Heera Sharma" -c user.email="35961880+sharmaharry@users.noreply.github.com" commit -m "Check slide extraction against real decks"
```

Pushing and opening the pull request need the owner's approval.
