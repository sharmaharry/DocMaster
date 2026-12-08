# Find and Replace Implementation Plan (stage 1 of 4)

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add find and replace to Excel, PowerPoint and CSV, fix Word's handling of text split across runs, and correct the README.

**Architecture:** Each handler gets a `FindAndReplace` method. The three Office handlers share one internal helper, `TextReplacer`, which matches across a list of OpenXML text elements. CSV works on the parsed grid.

**Tech Stack:** .NET 10, DocumentFormat.OpenXml 3.5.1, CsvHelper 31.0.2, xUnit 2.7.0.

**Spec:** `docs/superpowers/specs/2026-12-08-missing-document-features-design.md`

## Global Constraints

- No new dependencies.
- Signature everywhere: `DocumentResult FindAndReplace(string inputPath, string outputPath, string find, string replace)`.
- Matching is case-sensitive (ordinal). An empty `find` is a failure.
- The input file is never modified. Failures return `DocumentResult.Fail`; nothing throws.
- Success message: `Replaced {count} occurrence(s) of '{find}'.`
- Every public member has an XML doc comment. The build stays at 0 warnings.
- Work on branch `feature/find-and-replace`.
- Commit as the repository owner with no AI attribution lines. No git identity is configured, so each commit uses:
  `git -c user.name="sharmaharry" -c user.email="35961880+sharmaharry@users.noreply.github.com" commit -m "..."`
- Windows Smart App Control sometimes blocks a freshly built test DLL, and `dotnet test` then exits 0 having run nothing. Only a `Passed!` or `Failed!` summary line counts as a result. Do not disable the protection.

## Review Focus

1. Output path equal to input path: fails and leaves the input untouched (Tasks 1 and 4).
2. Excel formulas that read a replaced cell: the formula is unchanged and the workbook recalculates on open (Task 2).
3. CSV encoding: a UTF-8 BOM and non-ASCII text survive (Task 4).
4. Replacement containing the search text (`a` to `aa`): replaced once each, no loop (Task 1).
5. Text separated by a tab or line break: not treated as one word (Tasks 1 and 3).

---

### Task 1: Shared replacer and Word fix

**Files:**
- Create: `src/DocMaster/Common/TextReplacer.cs`
- Modify: `src/DocMaster/Word/WordHandler.cs` (method `FindAndReplace`)
- Test: `tests/DocMaster.Tests/WordHandlerTests.cs`

**Interfaces:**
- Produces, in namespace `DocMaster.Common`:
  - `internal static DocumentResult? TextReplacer.Validate(string inputPath, string outputPath, string find)`: a failure, or `null` when the arguments are usable.
  - `internal static int TextReplacer.Replace(IReadOnlyList<OpenXmlLeafTextElement> segments, string find, string replace)`: returns the number of matches replaced.
  - `internal static int TextReplacer.ReplaceInParagraph(IEnumerable<OpenXmlElement> content, Func<OpenXmlElement, bool> isText, Func<OpenXmlElement, bool> isBoundary, string find, string replace)`
  - `internal static DocumentResult TextReplacer.Success(int count, string find, string outputPath)`

- [ ] **Step 1: Create the branch and commit the design documents**

```bash
git switch -c feature/find-and-replace
git add docs/superpowers
git -c user.name="sharmaharry" -c user.email="35961880+sharmaharry@users.noreply.github.com" commit -m "Add design and plan for find and replace"
```

- [ ] **Step 2: Write the failing tests**

Add inside the `WordHandlerTests` class:

```csharp
    private string CreateDocx(string name, params DocumentFormat.OpenXml.OpenXmlElement[] runs)
    {
        var path = Path.Combine(_testDir, name);
        _handler.CreateEmpty(path);
        using var doc = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(path, true);
        var body = doc.MainDocumentPart!.Document!.Body!;
        body.RemoveAllChildren<DocumentFormat.OpenXml.Wordprocessing.Paragraph>();
        body.PrependChild(new DocumentFormat.OpenXml.Wordprocessing.Paragraph(runs));
        return path;
    }

    private static DocumentFormat.OpenXml.Wordprocessing.Run Run(string text) =>
        new(new DocumentFormat.OpenXml.Wordprocessing.Text(text)
        {
            Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve
        });

    private static string BodyText(string path)
    {
        using var doc = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(path, false);
        return doc.MainDocumentPart!.Document!.Body!.InnerText;
    }

    [Fact]
    public void FindAndReplace_MatchSplitAcrossRuns_IsReplaced()
    {
        var input = CreateDocx("split.docx", Run("Hello Wo"), Run("r"), Run("ld today"));
        var output = Path.Combine(_testDir, "split-out.docx");

        var result = _handler.FindAndReplace(input, output, "World", "There");

        Assert.True(result.Success, result.Message);
        Assert.Equal("Replaced 1 occurrence(s) of 'World'.", result.Message);
        Assert.Equal("Hello There today", BodyText(output));
        Assert.Equal("Hello World today", BodyText(input));
    }

    [Fact]
    public void FindAndReplace_ReplacementContainsSearchText_ReplacesEachOnce()
    {
        var input = CreateDocx("grow.docx", Run("a-a"));
        var output = Path.Combine(_testDir, "grow-out.docx");

        var result = _handler.FindAndReplace(input, output, "a", "aa");

        Assert.Equal("Replaced 2 occurrence(s) of 'a'.", result.Message);
        Assert.Equal("aa-aa", BodyText(output));
    }

    [Fact]
    public void FindAndReplace_DoesNotMatchAcrossTab()
    {
        var tab = new DocumentFormat.OpenXml.Wordprocessing.Run(
            new DocumentFormat.OpenXml.Wordprocessing.TabChar());
        var input = CreateDocx("tab.docx", Run("foo"), tab, Run("bar"));

        var result = _handler.FindAndReplace(input, Path.Combine(_testDir, "tab-out.docx"), "foobar", "x");

        Assert.Equal("Replaced 0 occurrence(s) of 'foobar'.", result.Message);
    }

    [Fact]
    public void FindAndReplace_EmptyFind_Fails()
    {
        var input = CreateDocx("empty-find.docx", Run("text"));

        var result = _handler.FindAndReplace(input, Path.Combine(_testDir, "o.docx"), "", "x");

        Assert.False(result.Success);
    }

    [Fact]
    public void FindAndReplace_OutputSameAsInput_Fails()
    {
        var input = CreateDocx("same.docx", Run("text"));

        var result = _handler.FindAndReplace(input, input, "text", "x");

        Assert.False(result.Success);
        Assert.Equal("text", BodyText(input));
    }

    [Fact]
    public void FindAndReplace_EncryptedInput_Fails()
    {
        var input = Path.Combine(_testDir, "locked.docx");
        File.WriteAllBytes(input, new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 });
        var output = Path.Combine(_testDir, "locked-out.docx");

        var result = _handler.FindAndReplace(input, output, "a", "b");

        Assert.False(result.Success);
        Assert.False(File.Exists(output));
    }
```

- [ ] **Step 3: Run the tests and confirm they fail**

Run: `dotnet test DocMaster.sln --filter "FullyQualifiedName~WordHandlerTests.FindAndReplace"`
Expected: `Failed!`. The split-run, message and encrypted-output assertions fail.

- [ ] **Step 4: Create `src/DocMaster/Common/TextReplacer.cs`**

```csharp
using DocumentFormat.OpenXml;
using S = DocumentFormat.OpenXml.Spreadsheet;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace DocMaster.Common;

/// <summary>
/// Shared find and replace logic.
/// </summary>
internal static class TextReplacer
{
    public static DocumentResult? Validate(string inputPath, string outputPath, string find)
    {
        if (string.IsNullOrEmpty(find))
            return DocumentResult.Fail("The text to find cannot be empty.");

        var comparison = OperatingSystem.IsWindows()
            ? StringComparison.OrdinalIgnoreCase
            : StringComparison.Ordinal;
        if (string.Equals(Path.GetFullPath(inputPath), Path.GetFullPath(outputPath), comparison))
            return DocumentResult.Fail("The output path must differ from the input path.");

        return null;
    }

    public static DocumentResult Success(int count, string find, string outputPath) =>
        DocumentResult.Ok($"Replaced {count} occurrence(s) of '{find}'.", outputPath);

    /// <summary>
    /// Replace matches in a paragraph, never matching across a boundary such as a tab or line break.
    /// </summary>
    public static int ReplaceInParagraph(
        IEnumerable<OpenXmlElement> content,
        Func<OpenXmlElement, bool> isText,
        Func<OpenXmlElement, bool> isBoundary,
        string find,
        string replace)
    {
        var count = 0;
        var segments = new List<OpenXmlLeafTextElement>();
        foreach (var element in content)
        {
            if (isBoundary(element))
            {
                count += Replace(segments, find, replace);
                segments.Clear();
            }
            else if (isText(element))
            {
                segments.Add((OpenXmlLeafTextElement)element);
            }
        }

        return count + Replace(segments, find, replace);
    }

    /// <summary>
    /// Replace matches in the combined text of the segments. A match that spans segments
    /// is written into the first one, so it takes that segment's formatting.
    /// </summary>
    public static int Replace(IReadOnlyList<OpenXmlLeafTextElement> segments, string find, string replace)
    {
        var starts = new int[segments.Count];
        var length = 0;
        for (var i = 0; i < segments.Count; i++)
        {
            starts[i] = length;
            length += segments[i].Text.Length;
        }

        var text = string.Concat(segments.Select(s => s.Text));
        var matches = new List<int>();
        for (var at = text.IndexOf(find, StringComparison.Ordinal);
             at >= 0;
             at = text.IndexOf(find, at + find.Length, StringComparison.Ordinal))
        {
            matches.Add(at);
        }

        // Last match first, so the offsets of earlier matches stay valid
        for (var m = matches.Count - 1; m >= 0; m--)
        {
            var start = matches[m];
            var end = start + find.Length;
            var first = Array.FindLastIndex(starts, s => s <= start);
            var last = Array.FindLastIndex(starts, s => s < end);
            var head = segments[first].Text[..(start - starts[first])];

            if (first == last)
            {
                Set(segments[first], head + replace + segments[first].Text[(end - starts[first])..]);
                continue;
            }

            Set(segments[first], head + replace);
            for (var i = first + 1; i < last; i++)
                Set(segments[i], string.Empty);
            Set(segments[last], segments[last].Text[(end - starts[last])..]);
        }

        return matches.Count;
    }

    private static void Set(OpenXmlLeafTextElement element, string value)
    {
        element.Text = value;

        // Without this, leading and trailing spaces are dropped
        if (element is W.Text word) word.Space = SpaceProcessingModeValues.Preserve;
        if (element is S.Text cell) cell.Space = SpaceProcessingModeValues.Preserve;
    }
}
```

- [ ] **Step 5: Replace the body of `FindAndReplace` in `WordHandler.cs`**

```csharp
    public DocumentResult FindAndReplace(string inputPath, string outputPath, string find, string replace)
    {
        var invalid = TextReplacer.Validate(inputPath, outputPath, find);
        if (invalid != null) return invalid;
        if (IsFileEncrypted(inputPath)) return DocumentResult.Fail("File is encrypted.");

        try
        {
            File.Copy(inputPath, outputPath, true);
            using var doc = WordprocessingDocument.Open(outputPath, true);
            var body = doc.MainDocumentPart?.Document?.Body;
            if (body == null) return DocumentResult.Fail("Document body not found.");

            var count = 0;
            foreach (var paragraph in body.Descendants<Paragraph>())
            {
                // A text box nests paragraphs, so take only this paragraph's own content
                var content = paragraph.Descendants()
                    .Where(e => e.Ancestors<Paragraph>().First() == paragraph);
                count += TextReplacer.ReplaceInParagraph(
                    content, e => e is Text, e => e is TabChar or Break or CarriageReturn, find, replace);
            }

            doc.MainDocumentPart!.Document!.Save();
            return TextReplacer.Success(count, find, outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Find and replace failed: {ex.Message}");
        }
    }
```

- [ ] **Step 6: Run the tests and confirm they pass**

Run: `dotnet test DocMaster.sln`
Expected: `Passed!`, 129 tests.

- [ ] **Step 7: Commit**

```bash
git add src/DocMaster/Common/TextReplacer.cs src/DocMaster/Word/WordHandler.cs tests/DocMaster.Tests/WordHandlerTests.cs
git -c user.name="sharmaharry" -c user.email="35961880+sharmaharry@users.noreply.github.com" commit -m "Fix Word find and replace for text split across runs"
```

---

### Task 2: Excel find and replace

**Files:**
- Modify: `src/DocMaster/Excel/ExcelHandler.cs` (add the method before `IsProtected`)
- Test: `tests/DocMaster.Tests/ExcelHandlerTests.cs`

**Interfaces:**
- Consumes: `TextReplacer.Validate`, `TextReplacer.Replace`, `TextReplacer.Success` (Task 1); `Word.WordHandler.IsFileEncrypted(string)`.
- Produces: `public DocumentResult ExcelHandler.FindAndReplace(string inputPath, string outputPath, string find, string replace)`

- [ ] **Step 1: Write the failing tests**

Add inside the `ExcelHandlerTests` class:

```csharp
    [Fact]
    public void FindAndReplace_ReplacesTextCells()
    {
        var input = Path.Combine(_testDir, "in.xlsx");
        var output = Path.Combine(_testDir, "out.xlsx");
        _handler.CreateFromData(input, new() { new() { "old name", "keep" }, new() { "old", "OLD" } });

        var result = _handler.FindAndReplace(input, output, "old", "new");

        Assert.True(result.Success, result.Message);
        Assert.Equal("Replaced 2 occurrence(s) of 'old'.", result.Message);
        Assert.Equal("new name", _handler.GetCellValue(output, "Sheet1", "A1"));
        Assert.Equal("OLD", _handler.GetCellValue(output, "Sheet1", "B2"));
        Assert.Equal("old name", _handler.GetCellValue(input, "Sheet1", "A1"));
    }

    [Fact]
    public void FindAndReplace_SharedRichText_CountsEveryCellThatUsesIt()
    {
        var input = Path.Combine(_testDir, "shared.xlsx");
        var output = Path.Combine(_testDir, "shared-out.xlsx");
        _handler.CreateFromData(input, new() { new() { "x", "x" } });
        using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(input, true))
        {
            var table = doc.WorkbookPart!.AddNewPart<DocumentFormat.OpenXml.Packaging.SharedStringTablePart>();
            table.SharedStringTable = new DocumentFormat.OpenXml.Spreadsheet.SharedStringTable(
                new DocumentFormat.OpenXml.Spreadsheet.SharedStringItem(
                    new DocumentFormat.OpenXml.Spreadsheet.Run(new DocumentFormat.OpenXml.Spreadsheet.Text("Hel")),
                    new DocumentFormat.OpenXml.Spreadsheet.Run(new DocumentFormat.OpenXml.Spreadsheet.Text("lo"))));
            foreach (var cell in doc.WorkbookPart.WorksheetParts.First().Worksheet!
                         .Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>())
            {
                cell.DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.SharedString;
                cell.CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue("0");
            }
        }

        var result = _handler.FindAndReplace(input, output, "Hello", "Bye");

        Assert.Equal("Replaced 2 occurrence(s) of 'Hello'.", result.Message);
        Assert.Equal("Bye", _handler.GetCellValue(output, "Sheet1", "B1"));
    }

    [Fact]
    public void FindAndReplace_LeavesFormulaAndRequestsRecalculation()
    {
        var input = Path.Combine(_testDir, "formula.xlsx");
        var output = Path.Combine(_testDir, "formula-out.xlsx");
        _handler.CreateFromData(input, new() { new() { "old", "cached old" } });
        using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(input, true))
        {
            var cell = doc.WorkbookPart!.WorksheetParts.First().Worksheet!
                .Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Last();
            cell.CellFormula = new DocumentFormat.OpenXml.Spreadsheet.CellFormula("\"old \"&A1");
        }

        var result = _handler.FindAndReplace(input, output, "old", "new");

        Assert.Equal("Replaced 1 occurrence(s) of 'old'.", result.Message);
        using var saved = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(output, false);
        var formula = saved.WorkbookPart!.WorksheetParts.First().Worksheet!
            .Descendants<DocumentFormat.OpenXml.Spreadsheet.CellFormula>().Single();
        Assert.Equal("\"old \"&A1", formula.Text);
        Assert.True(saved.WorkbookPart.Workbook!.CalculationProperties!.FullCalculationOnLoad!.Value);
    }

    [Fact]
    public void FindAndReplace_EmptyFind_Fails()
    {
        var input = Path.Combine(_testDir, "e.xlsx");
        _handler.CreateEmpty(input);

        var result = _handler.FindAndReplace(input, Path.Combine(_testDir, "e-out.xlsx"), "", "x");

        Assert.False(result.Success);
    }
```

- [ ] **Step 2: Run the tests and confirm they fail**

Run: `dotnet test DocMaster.sln --filter "FullyQualifiedName~ExcelHandlerTests.FindAndReplace"`
Expected: build error `CS1061: 'ExcelHandler' does not contain a definition for 'FindAndReplace'`.

- [ ] **Step 3: Add the method to `ExcelHandler.cs`**

```csharp
    /// <summary>
    /// Replace text in text cells. Formulas, numbers and dates are not searched.
    /// </summary>
    public DocumentResult FindAndReplace(string inputPath, string outputPath, string find, string replace)
    {
        var invalid = TextReplacer.Validate(inputPath, outputPath, find);
        if (invalid != null) return invalid;
        if (Word.WordHandler.IsFileEncrypted(inputPath)) return DocumentResult.Fail("File is encrypted.");

        try
        {
            File.Copy(inputPath, outputPath, true);
            using var doc = SpreadsheetDocument.Open(outputPath, true);
            var workbookPart = doc.WorkbookPart;
            if (workbookPart == null) return DocumentResult.Fail("Workbook not found.");

            // Shared strings are edited once each; remember the matches to count them per cell
            var table = workbookPart.SharedStringTablePart?.SharedStringTable;
            var sharedCounts = table?.Elements<SharedStringItem>()
                .Select(item => ReplaceInStringItem(item, find, replace))
                .ToList() ?? new List<int>();

            var count = 0;
            var hasFormulas = false;
            foreach (var sheetPart in workbookPart.WorksheetParts)
            {
                foreach (var cell in sheetPart.Worksheet!.Descendants<Cell>())
                {
                    if (cell.CellFormula != null)
                    {
                        hasFormulas = true;
                        continue;
                    }

                    var type = cell.DataType?.Value;
                    if (type == CellValues.SharedString)
                    {
                        if (int.TryParse(cell.CellValue?.Text, out var index) && index < sharedCounts.Count)
                            count += sharedCounts[index];
                    }
                    else if (type == CellValues.InlineString && cell.InlineString != null)
                    {
                        count += ReplaceInStringItem(cell.InlineString, find, replace);
                    }
                    else if (type == CellValues.String && cell.CellValue != null)
                    {
                        count += TextReplacer.Replace(new OpenXmlLeafTextElement[] { cell.CellValue }, find, replace);
                    }
                }

                sheetPart.Worksheet.Save();
            }

            table?.Save();

            if (count > 0 && hasFormulas)
            {
                var workbook = workbookPart.Workbook!;
                workbook.CalculationProperties ??= new CalculationProperties();
                workbook.CalculationProperties.FullCalculationOnLoad = true;
                workbook.Save();
            }

            return TextReplacer.Success(count, find, outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Find and replace failed: {ex.Message}");
        }
    }

    private static int ReplaceInStringItem(OpenXmlElement item, string find, string replace)
    {
        // Phonetic guides also contain text elements, so take only plain text and runs
        var segments = item.Elements()
            .SelectMany(e => e switch
            {
                Text text => new[] { text },
                Run run => run.Elements<Text>(),
                _ => Enumerable.Empty<Text>()
            })
            .Cast<OpenXmlLeafTextElement>()
            .ToList();
        return TextReplacer.Replace(segments, find, replace);
    }
```

- [ ] **Step 4: Run the tests and confirm they pass**

Run: `dotnet test DocMaster.sln`
Expected: `Passed!`, 133 tests.

- [ ] **Step 5: Commit**

```bash
git add src/DocMaster/Excel/ExcelHandler.cs tests/DocMaster.Tests/ExcelHandlerTests.cs
git -c user.name="sharmaharry" -c user.email="35961880+sharmaharry@users.noreply.github.com" commit -m "Add Excel find and replace"
```

---

### Task 3: PowerPoint find and replace

**Files:**
- Modify: `src/DocMaster/PowerPoint/PowerPointHandler.cs` (add the method before `IsProtected`)
- Test: `tests/DocMaster.Tests/PowerPointHandlerTests.cs`

**Interfaces:**
- Consumes: `TextReplacer.Validate`, `TextReplacer.ReplaceInParagraph`, `TextReplacer.Success` (Task 1); `Word.WordHandler.IsFileEncrypted(string)`.
- Produces: `public DocumentResult PowerPointHandler.FindAndReplace(string inputPath, string outputPath, string find, string replace)`

- [ ] **Step 1: Write the failing tests**

Add inside the `PowerPointHandlerTests` class:

```csharp
    private string CreateDeckWithRuns(string name, params DocumentFormat.OpenXml.OpenXmlElement[] children)
    {
        var path = Path.Combine(_testDir, name);
        _handler.CreateWithSlides(path, new() { ("Title", "placeholder") });
        using var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(path, true);
        var slide = doc.PresentationPart!.SlideParts.First().Slide!;
        var paragraph = slide.Descendants<DocumentFormat.OpenXml.Drawing.Paragraph>().Last();
        paragraph.RemoveAllChildren();
        paragraph.Append(children);
        return path;
    }

    private static DocumentFormat.OpenXml.Drawing.Run SlideRun(string text) =>
        new(new DocumentFormat.OpenXml.Drawing.Text(text));

    [Fact]
    public void FindAndReplace_ReplacesSplitRunsAndNotes()
    {
        var input = CreateDeckWithRuns("deck.pptx", SlideRun("Qua"), SlideRun("rterly report"));
        using (var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(input, true))
        {
            var notes = doc.PresentationPart!.SlideParts.First()
                .AddNewPart<DocumentFormat.OpenXml.Packaging.NotesSlidePart>();
            notes.NotesSlide = new DocumentFormat.OpenXml.Presentation.NotesSlide(
                new DocumentFormat.OpenXml.Presentation.CommonSlideData(
                    new DocumentFormat.OpenXml.Presentation.ShapeTree(
                        new DocumentFormat.OpenXml.Presentation.Shape(
                            new DocumentFormat.OpenXml.Presentation.TextBody(
                                new DocumentFormat.OpenXml.Drawing.BodyProperties(),
                                new DocumentFormat.OpenXml.Drawing.Paragraph(SlideRun("Quarterly notes")))))));
        }
        var output = Path.Combine(_testDir, "deck-out.pptx");

        var result = _handler.FindAndReplace(input, output, "Quarterly", "Annual");

        Assert.True(result.Success, result.Message);
        Assert.Equal("Replaced 2 occurrence(s) of 'Quarterly'.", result.Message);
        var text = _handler.ExtractText(output);
        Assert.Contains("Annual", text);
        Assert.Contains("Annual notes", text);
        Assert.Contains("Qua", _handler.ExtractText(input));
    }

    [Fact]
    public void FindAndReplace_DoesNotMatchAcrossLineBreak()
    {
        var input = CreateDeckWithRuns("br.pptx",
            SlideRun("foo"), new DocumentFormat.OpenXml.Drawing.Break(), SlideRun("bar"));

        var result = _handler.FindAndReplace(input, Path.Combine(_testDir, "br-out.pptx"), "foobar", "x");

        Assert.Equal("Replaced 0 occurrence(s) of 'foobar'.", result.Message);
    }

    [Fact]
    public void FindAndReplace_EmptyFind_Fails()
    {
        var input = Path.Combine(_testDir, "e.pptx");
        _handler.CreateEmpty(input);

        var result = _handler.FindAndReplace(input, Path.Combine(_testDir, "e-out.pptx"), "", "x");

        Assert.False(result.Success);
    }
```

- [ ] **Step 2: Run the tests and confirm they fail**

Run: `dotnet test DocMaster.sln --filter "FullyQualifiedName~PowerPointHandlerTests.FindAndReplace"`
Expected: build error `CS1061: 'PowerPointHandler' does not contain a definition for 'FindAndReplace'`.

- [ ] **Step 3: Add the method to `PowerPointHandler.cs`**

```csharp
    /// <summary>
    /// Replace text on slides and in speaker notes
    /// </summary>
    public DocumentResult FindAndReplace(string inputPath, string outputPath, string find, string replace)
    {
        var invalid = TextReplacer.Validate(inputPath, outputPath, find);
        if (invalid != null) return invalid;
        if (Word.WordHandler.IsFileEncrypted(inputPath)) return DocumentResult.Fail("File is encrypted.");

        try
        {
            File.Copy(inputPath, outputPath, true);
            using var doc = PresentationDocument.Open(outputPath, true);
            var presentationPart = doc.PresentationPart;
            if (presentationPart == null) return DocumentResult.Fail("Presentation not found.");

            var count = 0;
            foreach (var slidePart in presentationPart.SlideParts)
            {
                var roots = new OpenXmlPartRootElement?[] { slidePart.Slide, slidePart.NotesSlidePart?.NotesSlide };
                foreach (var root in roots.OfType<OpenXmlPartRootElement>())
                {
                    foreach (var paragraph in root.Descendants<Drawing.Paragraph>())
                    {
                        count += TextReplacer.ReplaceInParagraph(
                            paragraph.Descendants(), e => e is Drawing.Text, e => e is Drawing.Break, find, replace);
                    }

                    root.Save();
                }
            }

            return TextReplacer.Success(count, find, outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Find and replace failed: {ex.Message}");
        }
    }
```

- [ ] **Step 4: Run the tests and confirm they pass**

Run: `dotnet test DocMaster.sln`
Expected: `Passed!`, 136 tests.

- [ ] **Step 5: Commit**

```bash
git add src/DocMaster/PowerPoint/PowerPointHandler.cs tests/DocMaster.Tests/PowerPointHandlerTests.cs
git -c user.name="sharmaharry" -c user.email="35961880+sharmaharry@users.noreply.github.com" commit -m "Add PowerPoint find and replace"
```

---

### Task 4: CSV find and replace

**Files:**
- Modify: `src/DocMaster/Csv/CsvHandler.cs` (add the method after `ConvertDelimiter`)
- Test: `tests/DocMaster.Tests/CsvHandlerTests.cs`

**Interfaces:**
- Consumes: `TextReplacer.Validate`, `TextReplacer.Success` (Task 1); existing `ReadAsGrid`, `DetectDelimiter`, `EscapeField`.
- Produces: `public DocumentResult CsvHandler.FindAndReplace(string inputPath, string outputPath, string find, string replace)`

Fields are rewritten with the library's own escaping, so unnecessary quotes in the input are not kept, and blank lines are dropped (`ReadAsGrid` skips them).

- [ ] **Step 1: Write the failing tests**

Add inside the `CsvHandlerTests` class:

```csharp
    [Fact]
    public void FindAndReplace_ReplacesFieldsIncludingHeader()
    {
        var input = Path.Combine(_testDir, "in.csv");
        var output = Path.Combine(_testDir, "out.csv");
        File.WriteAllText(input, "city,city code\ncity hall,CITY\n");

        var result = _handler.FindAndReplace(input, output, "city", "town, new");

        Assert.True(result.Success, result.Message);
        Assert.Equal("Replaced 3 occurrence(s) of 'city'.", result.Message);
        var grid = _handler.ReadAsGrid(output, ",");
        Assert.Equal(new[] { "town, new", "town, new code" }, grid[0]);
        Assert.Equal(new[] { "town, new hall", "CITY" }, grid[1]);
    }

    [Fact]
    public void FindAndReplace_Tsv_KeepsTabDelimiter()
    {
        var input = Path.Combine(_testDir, "in.tsv");
        var output = Path.Combine(_testDir, "out.tsv");
        File.WriteAllText(input, "a,b,c\td\n");

        _handler.FindAndReplace(input, output, "d", "e");

        Assert.Equal("a,b,c\te", File.ReadAllText(output).TrimEnd());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void FindAndReplace_KeepsByteOrderMarkChoice(bool withBom)
    {
        var input = Path.Combine(_testDir, "bom.csv");
        var output = Path.Combine(_testDir, "bom-out.csv");
        File.WriteAllText(input, "name,café\n", new System.Text.UTF8Encoding(withBom));

        _handler.FindAndReplace(input, output, "name", "nom");

        Assert.Equal(withBom, File.ReadAllBytes(output)[0] == 0xEF);
        Assert.Contains("café", File.ReadAllText(output));
    }

    [Fact]
    public void FindAndReplace_OutputSameAsInput_Fails()
    {
        var input = Path.Combine(_testDir, "same.csv");
        File.WriteAllText(input, "a,b\n");

        var result = _handler.FindAndReplace(input, input, "a", "z");

        Assert.False(result.Success);
        Assert.Equal("a,b\n", File.ReadAllText(input));
    }
```

- [ ] **Step 2: Run the tests and confirm they fail**

Run: `dotnet test DocMaster.sln --filter "FullyQualifiedName~CsvHandlerTests.FindAndReplace"`
Expected: build error `CS1061: 'CsvHandler' does not contain a definition for 'FindAndReplace'`.

- [ ] **Step 3: Add the method to `CsvHandler.cs`**

```csharp
    /// <summary>
    /// Replace text in every field, keeping the delimiter and text encoding
    /// </summary>
    public DocumentResult FindAndReplace(string inputPath, string outputPath, string find, string replace)
    {
        var invalid = TextReplacer.Validate(inputPath, outputPath, find);
        if (invalid != null) return invalid;

        try
        {
            var delimiter = Path.GetExtension(inputPath).Equals(".tsv", StringComparison.OrdinalIgnoreCase)
                ? "\t"
                : DetectDelimiter(inputPath);

            Encoding encoding;
            using (var reader = new StreamReader(inputPath, new UTF8Encoding(false), true))
            {
                reader.Peek();
                encoding = reader.CurrentEncoding;
            }

            var count = 0;
            var output = new StringBuilder();
            foreach (var row in ReadAsGrid(inputPath, delimiter))
            {
                var fields = row.Select(field =>
                {
                    count += (field.Length - field.Replace(find, string.Empty).Length) / find.Length;
                    return EscapeField(field.Replace(find, replace), delimiter);
                }).ToList();
                output.AppendLine(string.Join(delimiter, fields));
            }

            File.WriteAllText(outputPath, output.ToString(), encoding);
            return TextReplacer.Success(count, find, outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Find and replace failed: {ex.Message}");
        }
    }
```

- [ ] **Step 4: Run the tests and confirm they pass**

Run: `dotnet test DocMaster.sln`
Expected: `Passed!`, 141 tests.

- [ ] **Step 5: Commit**

```bash
git add src/DocMaster/Csv/CsvHandler.cs tests/DocMaster.Tests/CsvHandlerTests.cs
git -c user.name="sharmaharry" -c user.email="35961880+sharmaharry@users.noreply.github.com" commit -m "Add CSV find and replace"
```

---

### Task 5: README

**Files:**
- Modify: `README.md` (feature table near the top)

- [ ] **Step 1: Replace these three rows of the feature table**

```markdown
| Remove passwords | Edit restrictions only¹ | Edit restrictions only¹ | Edit restrictions only¹ | N/A | Yes² |
| Find & Replace | Yes | Yes | Yes | Yes | — |
| Batch operations | Protection removal | Protection removal | Protection removal | — | Protection removal |
```

- [ ] **Step 2: Add these notes directly below the table**

```markdown
¹ Office files that need a password to open cannot be decrypted.
² PDF protection removal needs the owner password.
```

- [ ] **Step 3: Verify the whole solution**

Run: `dotnet build DocMaster.sln -c Release --no-incremental`
Expected: `0 Warning(s)`, `0 Error(s)`.

Run: `dotnet test DocMaster.sln -c Release --no-build`
Expected: `Passed!`, 141 tests.

- [ ] **Step 4: Commit**

```bash
git add README.md
git -c user.name="sharmaharry" -c user.email="35961880+sharmaharry@users.noreply.github.com" commit -m "Document find and replace and correct feature claims"
```

Pushing and opening the pull request need the owner's approval.
