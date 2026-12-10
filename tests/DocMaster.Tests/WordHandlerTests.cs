using DocMaster.Common;
using DocMaster.Word;

namespace DocMaster.Tests;

public class WordHandlerTests : IDisposable
{
    private readonly WordHandler _handler = new();
    private readonly string _testDir;

    public WordHandlerTests()
    {
        _testDir = Path.Combine(Path.GetTempPath(), $"DocMasterTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_testDir);
    }

    public void Dispose()
    {
        if (Directory.Exists(_testDir))
            Directory.Delete(_testDir, true);
    }

    [Fact]
    public void SupportedTypes_ContainsDocxAndDocm()
    {
        Assert.Contains(DocumentType.Docx, _handler.SupportedTypes);
        Assert.Contains(DocumentType.Docm, _handler.SupportedTypes);
    }

    [Theory]
    [InlineData("test.docx", true)]
    [InlineData("test.docm", true)]
    [InlineData("test.xlsx", false)]
    [InlineData("test.pdf", false)]
    public void CanHandle_ReturnsExpected(string file, bool expected)
    {
        Assert.Equal(expected, _handler.CanHandle(file));
    }

    [Fact]
    public void CreateEmpty_CreatesValidDocx()
    {
        var path = Path.Combine(_testDir, "empty.docx");
        var result = _handler.CreateEmpty(path);

        Assert.True(result.Success);
        Assert.True(File.Exists(path));
        Assert.True(new FileInfo(path).Length > 0);
    }

    [Fact]
    public void CreateWithContent_CreatesDocxWithText()
    {
        var path = Path.Combine(_testDir, "content.docx");
        var result = _handler.CreateWithContent(path, "Hello World", new DocMaster.Word.WordDocumentOptions { Title = "Test Title" });

        Assert.True(result.Success);
        Assert.True(File.Exists(path));

        var text = _handler.ExtractText(path);
        Assert.Contains("Hello World", text);
    }

    [Fact]
    public void GetMetadata_ReturnsCorrectType()
    {
        var path = Path.Combine(_testDir, "meta.docx");
        _handler.CreateWithContent(path, "Content", new DocMaster.Word.WordDocumentOptions { Title = "My Title" });

        var metadata = _handler.GetMetadata(path);

        Assert.Equal(DocumentType.Docx, metadata.DocumentType);
        Assert.Equal("meta.docx", metadata.FileName);
        Assert.True(metadata.FileSizeBytes > 0);
    }

    [Fact]
    public void ExtractText_ReturnsContent()
    {
        var path = Path.Combine(_testDir, "extract.docx");
        _handler.CreateWithContent(path, "Test paragraph content", new DocMaster.Word.WordDocumentOptions { Title = "Title" });

        var text = _handler.ExtractText(path);

        Assert.Contains("Test paragraph content", text);
    }

    [Fact]
    public void IsProtected_ReturnsFalseForUnprotected()
    {
        var path = Path.Combine(_testDir, "unprotected.docx");
        _handler.CreateEmpty(path);

        Assert.False(_handler.IsProtected(path));
    }

    [Fact]
    public void FindAndReplace_WorksCorrectly()
    {
        var inputPath = Path.Combine(_testDir, "replace_in.docx");
        var outputPath = Path.Combine(_testDir, "replace_out.docx");
        _handler.CreateWithContent(inputPath, "Hello World", new DocMaster.Word.WordDocumentOptions { Title = "Title" });

        var result = _handler.FindAndReplace(inputPath, outputPath, "Hello", "Goodbye");

        Assert.True(result.Success);
        var text = _handler.ExtractText(outputPath);
        Assert.Contains("Goodbye", text);
    }

    [Fact]
    public void MergeDocuments_CombinesFiles()
    {
        var path1 = Path.Combine(_testDir, "merge1.docx");
        var path2 = Path.Combine(_testDir, "merge2.docx");
        var outputPath = Path.Combine(_testDir, "merged.docx");

        _handler.CreateWithContent(path1, "First document", new DocMaster.Word.WordDocumentOptions { Title = "Doc1" });
        _handler.CreateWithContent(path2, "Second document", new DocMaster.Word.WordDocumentOptions { Title = "Doc2" });

        var result = _handler.MergeDocuments(new[] { path1, path2 }, outputPath);

        Assert.True(result.Success);
        Assert.True(File.Exists(outputPath));
    }

    [Fact]
    public void GetWordCount_ReturnsPositiveCount()
    {
        var path = Path.Combine(_testDir, "wordcount.docx");
        _handler.CreateWithContent(path, "One two three four five", new DocMaster.Word.WordDocumentOptions { Title = "Title" });

        var count = _handler.GetWordCount(path);
        Assert.True(count > 0);
    }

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

    [Fact]
    public void FindAndReplace_TextBoxStoredTwice_CountsOnceAndUpdatesBoth()
    {
        // Word saves a text box twice: the modern shape and a fallback for older readers
        static DocumentFormat.OpenXml.Wordprocessing.TextBoxContent Box() =>
            new(new DocumentFormat.OpenXml.Wordprocessing.Paragraph(Run("Acme")));
        var shape = new DocumentFormat.OpenXml.Office2010.Word.DrawingShape.WordprocessingShape(
            new DocumentFormat.OpenXml.Office2010.Word.DrawingShape.TextBoxInfo2(Box()));
        var drawing = new DocumentFormat.OpenXml.Wordprocessing.Drawing(
            new DocumentFormat.OpenXml.Drawing.Wordprocessing.Inline(
                new DocumentFormat.OpenXml.Drawing.Graphic(
                    new DocumentFormat.OpenXml.Drawing.GraphicData(shape)
                    {
                        Uri = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                    })));
        var picture = new DocumentFormat.OpenXml.Wordprocessing.Picture(
            new DocumentFormat.OpenXml.Vml.Shape(new DocumentFormat.OpenXml.Vml.TextBox(Box())));
        var content = new DocumentFormat.OpenXml.AlternateContent(
            new DocumentFormat.OpenXml.AlternateContentChoice(drawing) { Requires = "wps" },
            new DocumentFormat.OpenXml.AlternateContentFallback(picture));
        var input = CreateDocx("box.docx", new DocumentFormat.OpenXml.Wordprocessing.Run(content));
        var output = Path.Combine(_testDir, "box-out.docx");

        var result = _handler.FindAndReplace(input, output, "Acme", "Zenith");

        Assert.Equal("Replaced 1 occurrence(s) of 'Acme'.", result.Message);
        Assert.Equal("ZenithZenith", BodyText(output));
    }

    private string CreateDocxWithBlocks(string name, params DocumentFormat.OpenXml.OpenXmlElement[] blocks)
    {
        var path = Path.Combine(_testDir, name);
        _handler.CreateEmpty(path);
        using var doc = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(path, true);
        var body = doc.MainDocumentPart!.Document!.Body!;
        body.RemoveAllChildren<DocumentFormat.OpenXml.Wordprocessing.Paragraph>();
        foreach (var block in blocks.Reverse())
            body.PrependChild(block);
        return path;
    }

    private static DocumentFormat.OpenXml.Wordprocessing.TableCell DocCell(string text) =>
        new(new DocumentFormat.OpenXml.Wordprocessing.Paragraph(Run(text)));

    private static DocumentFormat.OpenXml.Wordprocessing.TableRow DocRow(
        params DocumentFormat.OpenXml.Wordprocessing.TableCell[] cells) => new(cells);

    private static DocumentFormat.OpenXml.Wordprocessing.Table DocTable(
        params DocumentFormat.OpenXml.Wordprocessing.TableRow[] rows) => new(rows);

    [Fact]
    public void ReadTables_ReturnsTablesInDocumentOrder()
    {
        var path = CreateDocxWithBlocks("tables.docx",
            DocTable(DocRow(DocCell("Name"), DocCell("Qty")), DocRow(DocCell("Pen"), DocCell("3"))),
            new DocumentFormat.OpenXml.Wordprocessing.Paragraph(Run("between")),
            DocTable(DocRow(DocCell("Solo"))));

        var tables = _handler.ReadTables(path);

        Assert.Equal(2, tables.Count);
        Assert.Equal(new[] { "Name", "Qty" }, tables[0][0]);
        Assert.Equal(new[] { "Pen", "3" }, tables[0][1]);
        Assert.Equal(new[] { "Solo" }, tables[1][0]);
    }

    [Fact]
    public void ReadTables_MergedCells_KeepEveryRowTheSameWidth()
    {
        var wide = DocCell("Wide");
        wide.PrependChild(new DocumentFormat.OpenXml.Wordprocessing.TableCellProperties(
            new DocumentFormat.OpenXml.Wordprocessing.GridSpan { Val = 2 }));
        var tall = DocCell("Tall");
        tall.PrependChild(new DocumentFormat.OpenXml.Wordprocessing.TableCellProperties(
            new DocumentFormat.OpenXml.Wordprocessing.VerticalMerge
            {
                Val = DocumentFormat.OpenXml.Wordprocessing.MergedCellValues.Restart
            }));
        var below = DocCell("ghost");
        below.PrependChild(new DocumentFormat.OpenXml.Wordprocessing.TableCellProperties(
            new DocumentFormat.OpenXml.Wordprocessing.VerticalMerge()));
        var path = CreateDocxWithBlocks("merged.docx", DocTable(
            DocRow(wide, DocCell("C")),
            DocRow(tall, DocCell("y"), DocCell("z")),
            DocRow(below, DocCell("y2"), DocCell("z2"))));

        var table = _handler.ReadTables(path).Single();

        Assert.Equal(new[] { "Wide", "", "C" }, table[0]);
        Assert.Equal(new[] { "Tall", "y", "z" }, table[1]);
        Assert.Equal(new[] { "", "y2", "z2" }, table[2]);
    }

    [Fact]
    public void ReadTables_CellText_KeepsParagraphsTabsAndBreaksButNotDeletedText()
    {
        var cell = new DocumentFormat.OpenXml.Wordprocessing.TableCell(
            new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                Run("one"),
                new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.TabChar()),
                Run("two")),
            new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                Run("a"),
                new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.Break()),
                Run("b")),
            new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                new DocumentFormat.OpenXml.Wordprocessing.DeletedRun(
                    new DocumentFormat.OpenXml.Wordprocessing.Run(
                        new DocumentFormat.OpenXml.Wordprocessing.DeletedText("gone"))),
                Run("kept")));
        var path = CreateDocxWithBlocks("cell.docx", DocTable(DocRow(cell)));

        var text = _handler.ReadTables(path).Single().Single().Single();

        Assert.Equal("one\ttwo\na\nb\nkept", text);
    }

    [Fact]
    public void ReadTables_NestedTable_IsListedSeparatelyAfterItsParent()
    {
        var outer = new DocumentFormat.OpenXml.Wordprocessing.TableCell(
            new DocumentFormat.OpenXml.Wordprocessing.Paragraph(Run("outer")),
            DocTable(DocRow(DocCell("inner"))),
            new DocumentFormat.OpenXml.Wordprocessing.Paragraph());
        var path = CreateDocxWithBlocks("nested.docx", DocTable(DocRow(outer)));

        var tables = _handler.ReadTables(path);

        Assert.Equal(2, tables.Count);
        Assert.Equal("outer", tables[0][0][0]);
        Assert.Equal("inner", tables[1][0][0]);
    }

    [Fact]
    public void ReadTables_TableInTextBoxStoredTwice_IsReturnedOnce()
    {
        static DocumentFormat.OpenXml.Wordprocessing.TextBoxContent Box() =>
            new(DocTable(DocRow(DocCell("boxed"))), new DocumentFormat.OpenXml.Wordprocessing.Paragraph());
        var shape = new DocumentFormat.OpenXml.Office2010.Word.DrawingShape.WordprocessingShape(
            new DocumentFormat.OpenXml.Office2010.Word.DrawingShape.TextBoxInfo2(Box()));
        var drawing = new DocumentFormat.OpenXml.Wordprocessing.Drawing(
            new DocumentFormat.OpenXml.Drawing.Wordprocessing.Inline(
                new DocumentFormat.OpenXml.Drawing.Graphic(
                    new DocumentFormat.OpenXml.Drawing.GraphicData(shape)
                    {
                        Uri = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                    })));
        var picture = new DocumentFormat.OpenXml.Wordprocessing.Picture(
            new DocumentFormat.OpenXml.Vml.Shape(new DocumentFormat.OpenXml.Vml.TextBox(Box())));
        var content = new DocumentFormat.OpenXml.AlternateContent(
            new DocumentFormat.OpenXml.AlternateContentChoice(drawing) { Requires = "wps" },
            new DocumentFormat.OpenXml.AlternateContentFallback(picture));
        var path = CreateDocxWithBlocks("boxed.docx",
            new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                new DocumentFormat.OpenXml.Wordprocessing.Run(content)));

        var tables = _handler.ReadTables(path);

        Assert.Equal("boxed", Assert.Single(tables)[0][0]);
    }

    [Fact]
    public void ReadTables_NoTables_ReturnsEmptyList()
    {
        var path = CreateDocxWithBlocks("none.docx",
            new DocumentFormat.OpenXml.Wordprocessing.Paragraph(Run("just text")));

        Assert.Empty(_handler.ReadTables(path));
    }

    [Fact]
    public void ReadTables_EncryptedFile_Throws()
    {
        var path = Path.Combine(_testDir, "locked-tables.docx");
        File.WriteAllBytes(path, new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 });

        Assert.Throws<InvalidOperationException>(() => _handler.ReadTables(path));
    }

    [Fact]
    public void ReadTables_RowsAndCellsInsideContentControls_AreKept()
    {
        var rowControl = new DocumentFormat.OpenXml.Wordprocessing.SdtRow(
            new DocumentFormat.OpenXml.Wordprocessing.SdtContentRow(DocRow(DocCell("data1"), DocCell("data2"))));
        var cellControl = new DocumentFormat.OpenXml.Wordprocessing.TableRow(
            DocCell("a"),
            new DocumentFormat.OpenXml.Wordprocessing.SdtCell(
                new DocumentFormat.OpenXml.Wordprocessing.SdtContentCell(DocCell("b"))));
        var path = CreateDocxWithBlocks("controls.docx",
            new DocumentFormat.OpenXml.Wordprocessing.Table(DocRow(DocCell("H1"), DocCell("H2")), rowControl, cellControl));

        var table = _handler.ReadTables(path).Single();

        Assert.Equal(new[] { "H1", "H2" }, table[0]);
        Assert.Equal(new[] { "data1", "data2" }, table[1]);
        Assert.Equal(new[] { "a", "b" }, table[2]);
    }

    [Fact]
    public void ReadTables_RowsThatStartOrEndPartWayAcrossTheGrid_AreAligned()
    {
        var startsLate = DocRow(DocCell("onlyB"));
        startsLate.PrependChild(new DocumentFormat.OpenXml.Wordprocessing.TableRowProperties(
            new DocumentFormat.OpenXml.Wordprocessing.GridBefore { Val = 1 }));
        var endsEarly = DocRow(DocCell("onlyA"));
        endsEarly.PrependChild(new DocumentFormat.OpenXml.Wordprocessing.TableRowProperties(
            new DocumentFormat.OpenXml.Wordprocessing.GridAfter { Val = 1 }));
        var path = CreateDocxWithBlocks("grid.docx",
            DocTable(DocRow(DocCell("A"), DocCell("B")), startsLate, endsEarly));

        var table = _handler.ReadTables(path).Single();

        Assert.Equal(new[] { "A", "B" }, table[0]);
        Assert.Equal(new[] { "", "onlyB" }, table[1]);
        Assert.Equal(new[] { "onlyA", "" }, table[2]);
    }

    [Fact]
    public void ReadTables_DeletedTabsBreaksAndRows_AreLeftOut()
    {
        var cell = new DocumentFormat.OpenXml.Wordprocessing.TableCell(
            new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                Run("keep"),
                new DocumentFormat.OpenXml.Wordprocessing.DeletedRun(
                    new DocumentFormat.OpenXml.Wordprocessing.Run(
                        new DocumentFormat.OpenXml.Wordprocessing.TabChar(),
                        new DocumentFormat.OpenXml.Wordprocessing.DeletedText("gone"),
                        new DocumentFormat.OpenXml.Wordprocessing.Break()))));
        var deletedRow = DocRow(DocCell("removed"));
        deletedRow.PrependChild(new DocumentFormat.OpenXml.Wordprocessing.TableRowProperties(
            new DocumentFormat.OpenXml.Wordprocessing.Deleted { Id = "7", Author = "someone" }));
        var path = CreateDocxWithBlocks("deleted.docx", DocTable(DocRow(cell), deletedRow));

        var table = _handler.ReadTables(path).Single();

        Assert.Equal("keep", Assert.Single(table).Single());
    }
}
