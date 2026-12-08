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
}
