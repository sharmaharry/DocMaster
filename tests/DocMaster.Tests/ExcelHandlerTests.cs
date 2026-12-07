using DocMaster.Common;
using DocMaster.Excel;

namespace DocMaster.Tests;

public class ExcelHandlerTests : IDisposable
{
    private readonly ExcelHandler _handler = new();
    private readonly string _testDir;

    public ExcelHandlerTests()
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
    public void SupportedTypes_ContainsXlsxAndXlsm()
    {
        Assert.Contains(DocumentType.Xlsx, _handler.SupportedTypes);
        Assert.Contains(DocumentType.Xlsm, _handler.SupportedTypes);
    }

    [Theory]
    [InlineData("test.xlsx", true)]
    [InlineData("test.xlsm", true)]
    [InlineData("test.docx", false)]
    public void CanHandle_ReturnsExpected(string file, bool expected)
    {
        Assert.Equal(expected, _handler.CanHandle(file));
    }

    [Fact]
    public void CreateEmpty_CreatesValidXlsx()
    {
        var path = Path.Combine(_testDir, "empty.xlsx");
        var result = _handler.CreateEmpty(path);

        Assert.True(result.Success);
        Assert.True(File.Exists(path));
        Assert.True(new FileInfo(path).Length > 0);
    }

    [Fact]
    public void CreateFromData_CreatesWorkbookWithData()
    {
        var path = Path.Combine(_testDir, "data.xlsx");
        var data = new List<List<string>>
        {
            new() { "Name", "Age", "City" },
            new() { "Alice", "30", "NYC" },
            new() { "Bob", "25", "LA" }
        };

        var result = _handler.CreateFromData(path, data);

        Assert.True(result.Success);
        Assert.True(File.Exists(path));
    }

    [Fact]
    public void GetSheetNames_ReturnsSheets()
    {
        var path = Path.Combine(_testDir, "sheets.xlsx");
        _handler.CreateEmpty(path);

        var sheets = _handler.GetSheetNames(path);

        Assert.NotEmpty(sheets);
    }

    [Fact]
    public void ReadSheet_ReturnsData()
    {
        var path = Path.Combine(_testDir, "read.xlsx");
        var data = new List<List<string>>
        {
            new() { "Col1", "Col2" },
            new() { "A", "B" }
        };
        _handler.CreateFromData(path, data);

        var sheets = _handler.GetSheetNames(path);
        var readData = _handler.ReadSheet(path, sheets[0]);

        Assert.NotEmpty(readData);
    }

    [Fact]
    public void GetMetadata_ReturnsCorrectType()
    {
        var path = Path.Combine(_testDir, "meta.xlsx");
        _handler.CreateEmpty(path);

        var metadata = _handler.GetMetadata(path);

        Assert.Equal(DocumentType.Xlsx, metadata.DocumentType);
    }

    [Fact]
    public void ExtractText_ReturnsContent()
    {
        var path = Path.Combine(_testDir, "extract.xlsx");
        var data = new List<List<string>>
        {
            new() { "Name" },
            new() { "TestValue" }
        };
        _handler.CreateFromData(path, data);

        var text = _handler.ExtractText(path);

        Assert.Contains("TestValue", text);
    }

    [Fact]
    public void IsProtected_ReturnsFalseForUnprotected()
    {
        var path = Path.Combine(_testDir, "unprotected.xlsx");
        _handler.CreateEmpty(path);

        Assert.False(_handler.IsProtected(path));
    }
}
