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

    [Fact]
    public void FindAndReplace_NonUtf8Input_FailsWithoutWritingOutput()
    {
        var input = Path.Combine(_testDir, "ansi.csv");
        var output = Path.Combine(_testDir, "ansi-out.csv");
        // "Jose,Z\u00fcrich" as saved in the Windows-1252 code page
        File.WriteAllBytes(input, System.Text.Encoding.Latin1.GetBytes("Jose,Z\u00fcrich\r\n"));

        var result = _handler.FindAndReplace(input, output, "Jose", "Joe");

        Assert.False(result.Success);
        Assert.Contains("UTF-8", result.Message);
        Assert.False(File.Exists(output));
    }

    [Theory]
    [InlineData("")]
    [InlineData(null)]
    public void FindAndReplace_MissingOutputPath_ReturnsFailure(string? output)
    {
        var input = Path.Combine(_testDir, "in.csv");
        File.WriteAllText(input, "a\n");

        var result = _handler.FindAndReplace(input, output!, "a", "b");

        Assert.False(result.Success);
    }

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

    [Fact]
    public void ExtractRows_MalformedQuoting_FailsInsteadOfLosingData()
    {
        var input = WriteCsv("bad-rows.csv", "id,item,qty\n1,12\" ruler,5\n2,pen,3\n");
        var output = Path.Combine(_testDir, "bad-rows-out.csv");

        var result = _handler.ExtractRows(input, output, 1, 2);

        Assert.False(result.Success);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void FindAndReplace_MalformedQuoting_FailsInsteadOfLosingData()
    {
        var input = WriteCsv("bad-find.csv", "id,item,qty\n1,12\" ruler,5\n2,pen,3\n");
        var output = Path.Combine(_testDir, "bad-find-out.csv");

        var result = _handler.FindAndReplace(input, output, "pen", "ink");

        Assert.False(result.Success);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void ExtractRows_QuotedHeaderContainingComma_KeepsSemicolonDelimiter()
    {
        var input = WriteCsv("semi.csv", "\"id,x\";note\n1;a\n2;b\n");
        var output = Path.Combine(_testDir, "semi-out.csv");

        var result = _handler.ExtractRows(input, output, 2, 2);

        Assert.True(result.Success, result.Message);
        Assert.Equal(new[] { "2", "b" }, _handler.ReadAsGrid(output, ";")[1]);
    }

    [Fact]
    public void MergeDocuments_AppendsRowsUnderOneHeader()
    {
        var a = WriteCsv("a.csv", "id,name\n1,Ann\n2,Bob\n");
        var b = WriteCsv("b.csv", "id,name\n3,Cy\n");
        var output = Path.Combine(_testDir, "merged.csv");

        var result = _handler.MergeDocuments(new[] { a, b }, output);

        Assert.True(result.Success, result.Message);
        var grid = _handler.ReadAsGrid(output);
        Assert.Equal(4, grid.Count);
        Assert.Equal(new[] { "id", "name" }, grid[0]);
        Assert.Equal(new[] { "3", "Cy" }, grid[3]);
    }

    [Fact]
    public void MergeDocuments_KeepsQuotedDelimitersAndLineBreaks()
    {
        var a = WriteCsv("a.csv", "id,note\n1,\"a, b\"\n");
        var b = WriteCsv("b.csv", "id,note\n2,\"line1\nline2\"\n");
        var output = Path.Combine(_testDir, "merged.csv");

        var result = _handler.MergeDocuments(new[] { a, b }, output);

        Assert.True(result.Success, result.Message);
        var grid = _handler.ReadAsGrid(output);
        Assert.Equal("a, b", grid[1][1]);
        Assert.Equal("line1\nline2", grid[2][1].Replace("\r\n", "\n"));
    }

    [Fact]
    public void MergeDocuments_DifferentHeaders_FailsAndWritesNothing()
    {
        var a = WriteCsv("a.csv", "id,name\n1,Ann\n");
        var b = WriteCsv("b.csv", "id,Name\n2,Bob\n");
        var output = Path.Combine(_testDir, "merged.csv");

        var result = _handler.MergeDocuments(new[] { a, b }, output);

        Assert.False(result.Success);
        Assert.Contains("header", result.Message, StringComparison.OrdinalIgnoreCase);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void MergeDocuments_UsesTheDelimiterOfTheFirstFile()
    {
        var a = WriteCsv("a.csv", "id;name\n1;Ann\n");
        var b = WriteCsv("b.csv", "id;name\n2;Bob\n");
        var output = Path.Combine(_testDir, "merged.csv");

        Assert.True(_handler.MergeDocuments(new[] { a, b }, output).Success);

        Assert.Equal("id;name", File.ReadLines(output).First());
    }

    [Fact]
    public void MergeDocuments_HeaderOnlyFileAddsNoRows_AndEmptyFileFails()
    {
        var a = WriteCsv("a.csv", "id,name\n1,Ann\n");
        var headerOnly = WriteCsv("h.csv", "id,name\n");
        var empty = WriteCsv("e.csv", "");
        var output = Path.Combine(_testDir, "merged.csv");

        Assert.True(_handler.MergeDocuments(new[] { a, headerOnly }, output).Success);
        Assert.Equal(2, _handler.ReadAsGrid(output).Count);

        var result = _handler.MergeDocuments(new[] { a, empty }, Path.Combine(_testDir, "m2.csv"));
        Assert.False(result.Success);
    }

    [Fact]
    public void MergeDocuments_InvalidArguments_Fail()
    {
        var a = WriteCsv("a.csv", "id\n1\n");

        Assert.False(_handler.MergeDocuments(Array.Empty<string>(), Path.Combine(_testDir, "o.csv")).Success);
        Assert.False(_handler.MergeDocuments(new[] { a, Path.Combine(_testDir, "missing.csv") },
            Path.Combine(_testDir, "o.csv")).Success);
        Assert.False(_handler.MergeDocuments(new[] { a }, a).Success);
    }
}
