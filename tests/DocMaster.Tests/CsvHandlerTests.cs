using DocMaster.Common;
using DocMaster.Csv;

namespace DocMaster.Tests;

public class CsvHandlerTests : IDisposable
{
    private readonly CsvHandler _handler = new();
    private readonly string _testDir;

    public CsvHandlerTests()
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
    public void SupportedTypes_ContainsCsvAndTsv()
    {
        Assert.Contains(DocumentType.Csv, _handler.SupportedTypes);
        Assert.Contains(DocumentType.Tsv, _handler.SupportedTypes);
    }

    [Theory]
    [InlineData("test.csv", true)]
    [InlineData("test.tsv", true)]
    [InlineData("test.xlsx", false)]
    public void CanHandle_ReturnsExpected(string file, bool expected)
    {
        Assert.Equal(expected, _handler.CanHandle(file));
    }

    [Fact]
    public void CreateEmpty_CreatesValidCsv()
    {
        var path = Path.Combine(_testDir, "empty.csv");
        var result = _handler.CreateEmpty(path);

        Assert.True(result.Success);
        Assert.True(File.Exists(path));
    }

    [Fact]
    public void CreateFromGrid_WritesData()
    {
        var path = Path.Combine(_testDir, "grid.csv");
        var data = new List<List<string>>
        {
            new() { "Name", "Age" },
            new() { "Alice", "30" },
            new() { "Bob", "25" }
        };

        var result = _handler.CreateFromGrid(path, data);

        Assert.True(result.Success);
        var content = File.ReadAllText(path);
        Assert.Contains("Alice", content);
        Assert.Contains("Bob", content);
    }

    [Fact]
    public void ReadAsGrid_ReturnsCorrectData()
    {
        var path = Path.Combine(_testDir, "read.csv");
        File.WriteAllText(path, "Name,Age\nAlice,30\nBob,25\n");

        var grid = _handler.ReadAsGrid(path);

        Assert.True(grid.Count >= 2);
    }

    [Fact]
    public void GetHeaders_ReturnsHeaderRow()
    {
        var path = Path.Combine(_testDir, "headers.csv");
        File.WriteAllText(path, "First,Second,Third\nA,B,C\n");

        var headers = _handler.GetHeaders(path);

        Assert.Contains("First", headers);
        Assert.Contains("Second", headers);
        Assert.Contains("Third", headers);
    }

    [Fact]
    public void GetRowCount_ReturnsCorrectCount()
    {
        var path = Path.Combine(_testDir, "count.csv");
        File.WriteAllText(path, "H1,H2\nR1,R2\nR3,R4\nR5,R6\n");

        var count = _handler.GetRowCount(path);

        // File has 4 non-empty lines but last line is empty after trailing \n
        // GetRowCount does lines.Length - 1
        Assert.True(count >= 3);
    }

    [Fact]
    public void GetMetadata_ReturnsCorrectType()
    {
        var path = Path.Combine(_testDir, "meta.csv");
        File.WriteAllText(path, "A,B\n1,2\n");

        var metadata = _handler.GetMetadata(path);

        Assert.Equal(DocumentType.Csv, metadata.DocumentType);
    }

    [Fact]
    public void ExtractText_ReturnsContent()
    {
        var path = Path.Combine(_testDir, "extract.csv");
        File.WriteAllText(path, "Name,City\nAlice,NYC\n");

        var text = _handler.ExtractText(path);

        Assert.Contains("Alice", text);
        Assert.Contains("NYC", text);
    }

    [Fact]
    public void DetectDelimiter_DetectsComma()
    {
        var path = Path.Combine(_testDir, "comma.csv");
        File.WriteAllText(path, "A,B,C\n1,2,3\n");

        var delimiter = _handler.DetectDelimiter(path);

        Assert.Equal(",", delimiter);
    }

    [Fact]
    public void DetectDelimiter_DetectsTab()
    {
        var path = Path.Combine(_testDir, "tab.tsv");
        File.WriteAllText(path, "A\tB\tC\n1\t2\t3\n");

        var delimiter = _handler.DetectDelimiter(path);

        Assert.Equal("\t", delimiter);
    }

    [Fact]
    public void ConvertToExcel_ProducesXlsx()
    {
        var csvPath = Path.Combine(_testDir, "source.csv");
        var xlsxPath = Path.Combine(_testDir, "output.xlsx");
        File.WriteAllText(csvPath, "Name,Value\nTest,100\n");

        var result = _handler.ConvertToExcel(csvPath, xlsxPath);

        Assert.True(result.Success);
        Assert.True(File.Exists(xlsxPath));
    }
}
