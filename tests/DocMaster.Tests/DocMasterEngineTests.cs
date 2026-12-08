using DocMaster.Common;

namespace DocMaster.Tests;

public class DocMasterEngineTests : IDisposable
{
    private readonly DocMasterEngine _engine = new();
    private readonly string _testDir;

    public DocMasterEngineTests()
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
    public void Word_PropertyIsNotNull()
    {
        Assert.NotNull(_engine.Word);
    }

    [Fact]
    public void Excel_PropertyIsNotNull()
    {
        Assert.NotNull(_engine.Excel);
    }

    [Fact]
    public void PowerPoint_PropertyIsNotNull()
    {
        Assert.NotNull(_engine.PowerPoint);
    }

    [Fact]
    public void Csv_PropertyIsNotNull()
    {
        Assert.NotNull(_engine.Csv);
    }

    [Fact]
    public void Pdf_PropertyIsNotNull()
    {
        Assert.NotNull(_engine.Pdf);
    }

    [Fact]
    public void Security_PropertyIsNotNull()
    {
        Assert.NotNull(_engine.Security);
    }

    [Fact]
    public void IsSupported_ReturnsTrueForDocx()
    {
        Assert.True(DocMasterEngine.IsSupported("file.docx"));
    }

    [Fact]
    public void IsSupported_ReturnsTrueForXlsx()
    {
        Assert.True(DocMasterEngine.IsSupported("file.xlsx"));
    }

    [Fact]
    public void IsSupported_ReturnsTrueForPptx()
    {
        Assert.True(DocMasterEngine.IsSupported("file.pptx"));
    }

    [Fact]
    public void IsSupported_ReturnsTrueForCsv()
    {
        Assert.True(DocMasterEngine.IsSupported("file.csv"));
    }

    [Fact]
    public void IsSupported_ReturnsTrueForPdf()
    {
        Assert.True(DocMasterEngine.IsSupported("file.pdf"));
    }

    [Fact]
    public void IsSupported_ReturnsFalseForUnsupported()
    {
        Assert.False(DocMasterEngine.IsSupported("file.xyz"));
    }

    [Fact]
    public void ExtractText_WorksForDocx()
    {
        var path = Path.Combine(_testDir, "test.docx");
        _engine.Word.CreateWithContent(path, "Engine test content", new DocMaster.Word.WordDocumentOptions { Title = "Title" });

        var text = _engine.ExtractText(path);

        Assert.Contains("Engine test content", text);
    }

    [Fact]
    public void ExtractText_WorksForXlsx()
    {
        var path = Path.Combine(_testDir, "test.xlsx");
        var data = new List<List<string>>
        {
            new() { "Col1" },
            new() { "ExcelData" }
        };
        _engine.Excel.CreateFromData(path, data);

        var text = _engine.ExtractText(path);

        Assert.Contains("ExcelData", text);
    }

    [Fact]
    public void ExtractText_WorksForPptx()
    {
        var path = Path.Combine(_testDir, "test.pptx");
        var slides = new List<(string Title, string Content)>
        {
            ("Slide Title", "Slide Body")
        };
        _engine.PowerPoint.CreateWithSlides(path, slides);

        var text = _engine.ExtractText(path);

        Assert.Contains("Slide Title", text);
    }

    [Fact]
    public void ExtractText_WorksForCsv()
    {
        var path = Path.Combine(_testDir, "test.csv");
        File.WriteAllText(path, "Name,Value\nTest,123\n");

        var text = _engine.ExtractText(path);

        Assert.Contains("Test", text);
    }

    [Fact]
    public void ExtractText_WorksForPdf()
    {
        var path = Path.Combine(_testDir, "test.pdf");
        _engine.Pdf.CreateWithContent(path, "PDF engine content");

        var text = _engine.ExtractText(path);

        Assert.NotNull(text);
    }

    [Fact]
    public void GetMetadata_WorksForDocx()
    {
        var path = Path.Combine(_testDir, "meta.docx");
        _engine.Word.CreateEmpty(path);

        var metadata = _engine.GetMetadata(path);

        Assert.Equal(DocumentType.Docx, metadata.DocumentType);
    }

    [Fact]
    public void GetMetadata_WorksForPdf()
    {
        var path = Path.Combine(_testDir, "meta.pdf");
        _engine.Pdf.CreateEmpty(path);

        var metadata = _engine.GetMetadata(path);

        Assert.Equal(DocumentType.Pdf, metadata.DocumentType);
    }

    [Fact]
    public void CreateEmpty_WorksForDocx()
    {
        var path = Path.Combine(_testDir, "new.docx");

        var result = _engine.CreateEmpty(path);

        Assert.True(result.Success);
        Assert.True(File.Exists(path));
    }

    [Fact]
    public void CreateEmpty_WorksForXlsx()
    {
        var path = Path.Combine(_testDir, "new.xlsx");

        var result = _engine.CreateEmpty(path);

        Assert.True(result.Success);
        Assert.True(File.Exists(path));
    }

    [Fact]
    public void CreateEmpty_WorksForPptx()
    {
        var path = Path.Combine(_testDir, "new.pptx");

        var result = _engine.CreateEmpty(path);

        Assert.True(result.Success);
        Assert.True(File.Exists(path));
    }

    [Fact]
    public void CreateEmpty_WorksForCsv()
    {
        var path = Path.Combine(_testDir, "new.csv");

        var result = _engine.CreateEmpty(path);

        Assert.True(result.Success);
        Assert.True(File.Exists(path));
    }

    [Fact]
    public void CreateEmpty_WorksForPdf()
    {
        var path = Path.Combine(_testDir, "new.pdf");

        var result = _engine.CreateEmpty(path);

        Assert.True(result.Success);
        Assert.True(File.Exists(path));
    }
}
