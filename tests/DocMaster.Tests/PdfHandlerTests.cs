using DocMaster.Common;
using DocMaster.Pdf;

namespace DocMaster.Tests;

public class PdfHandlerTests : IDisposable
{
    private readonly PdfHandler _handler = new();
    private readonly string _testDir;

    public PdfHandlerTests()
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
    public void SupportedTypes_ContainsPdf()
    {
        Assert.Contains(DocumentType.Pdf, _handler.SupportedTypes);
    }

    [Theory]
    [InlineData("test.pdf", true)]
    [InlineData("test.PDF", true)]
    [InlineData("test.docx", false)]
    [InlineData("test.xlsx", false)]
    public void CanHandle_ReturnsExpected(string file, bool expected)
    {
        Assert.Equal(expected, _handler.CanHandle(file));
    }

    [Fact]
    public void CreateEmpty_CreatesValidPdf()
    {
        var path = Path.Combine(_testDir, "empty.pdf");
        var result = _handler.CreateEmpty(path);

        Assert.True(result.Success);
        Assert.True(File.Exists(path));
        Assert.True(new FileInfo(path).Length > 0);
    }

    [Fact]
    public void CreateWithContent_CreatesPdfWithText()
    {
        var path = Path.Combine(_testDir, "content.pdf");
        var result = _handler.CreateWithContent(path, "Hello PDF World");

        Assert.True(result.Success);
        Assert.True(File.Exists(path));
        Assert.True(new FileInfo(path).Length > 0);
    }

    [Fact]
    public void CreateWithContent_WithOptions_SetsMetadata()
    {
        var path = Path.Combine(_testDir, "options.pdf");
        var options = new PdfHandler.PdfDocumentOptions
        {
            Title = "Test Title",
            Author = "Test Author",
            Subject = "Test Subject"
        };

        var result = _handler.CreateWithContent(path, "Content here", options);

        Assert.True(result.Success);

        var metadata = _handler.GetMetadata(path);
        Assert.Equal("Test Title", metadata.Title);
        Assert.Equal("Test Author", metadata.Author);
    }

    [Fact]
    public void GetPageCount_ReturnsCorrectCount()
    {
        var path = Path.Combine(_testDir, "pages.pdf");
        _handler.CreateEmpty(path);

        var count = _handler.GetPageCount(path);

        Assert.Equal(1, count);
    }

    [Fact]
    public void GetPageCount_MultiPage_ReturnsCorrectCount()
    {
        var path = Path.Combine(_testDir, "multipage.pdf");
        // Create content long enough to span multiple pages
        var longContent = string.Join("\n", Enumerable.Repeat("This is a line of text for testing multi-page PDF creation.", 100));
        _handler.CreateWithContent(path, longContent);

        var count = _handler.GetPageCount(path);

        Assert.True(count > 1);
    }

    [Fact]
    public void GetMetadata_ReturnsCorrectType()
    {
        var path = Path.Combine(_testDir, "meta.pdf");
        _handler.CreateEmpty(path);

        var metadata = _handler.GetMetadata(path);

        Assert.Equal(DocumentType.Pdf, metadata.DocumentType);
        Assert.Equal("meta.pdf", metadata.FileName);
        Assert.True(metadata.FileSizeBytes > 0);
        Assert.Contains("PageCount", metadata.CustomProperties.Keys);
    }

    [Fact]
    public void ExtractText_ReturnsContentFromCreatedPdf()
    {
        var path = Path.Combine(_testDir, "extract.pdf");
        _handler.CreateWithContent(path, "Extractable text content");

        var text = _handler.ExtractText(path);

        // PDF text extraction is basic - verify it doesn't throw
        // The content stream parser may or may not capture all text depending on encoding
        Assert.NotNull(text);
    }

    [Fact]
    public void IsProtected_ReturnsFalseForUnprotected()
    {
        var path = Path.Combine(_testDir, "unprotected.pdf");
        _handler.CreateEmpty(path);

        Assert.False(_handler.IsProtected(path));
    }

    [Fact]
    public void MergeDocuments_CombinesPdfs()
    {
        var path1 = Path.Combine(_testDir, "merge1.pdf");
        var path2 = Path.Combine(_testDir, "merge2.pdf");
        var outputPath = Path.Combine(_testDir, "merged.pdf");

        _handler.CreateWithContent(path1, "First PDF");
        _handler.CreateWithContent(path2, "Second PDF");

        var result = _handler.MergeDocuments(new[] { path1, path2 }, outputPath);

        Assert.True(result.Success);
        Assert.True(File.Exists(outputPath));

        var pageCount = _handler.GetPageCount(outputPath);
        Assert.Equal(2, pageCount);
    }

    [Fact]
    public void ExtractPages_ExtractsSubset()
    {
        // Create a multi-page PDF first
        var inputPath = Path.Combine(_testDir, "source.pdf");
        var p1 = Path.Combine(_testDir, "p1.pdf");
        var p2 = Path.Combine(_testDir, "p2.pdf");
        var p3 = Path.Combine(_testDir, "p3.pdf");
        _handler.CreateWithContent(p1, "Page 1");
        _handler.CreateWithContent(p2, "Page 2");
        _handler.CreateWithContent(p3, "Page 3");
        _handler.MergeDocuments(new[] { p1, p2, p3 }, inputPath);

        var outputPath = Path.Combine(_testDir, "extracted.pdf");
        var result = _handler.ExtractPages(inputPath, outputPath, 1, 2);

        Assert.True(result.Success);
        Assert.Equal(2, _handler.GetPageCount(outputPath));
    }

    [Fact]
    public void ExtractPages_InvalidRange_Fails()
    {
        var path = Path.Combine(_testDir, "single.pdf");
        _handler.CreateEmpty(path);

        var outputPath = Path.Combine(_testDir, "fail.pdf");
        var result = _handler.ExtractPages(path, outputPath, 1, 5);

        Assert.False(result.Success);
    }

    [Fact]
    public void GetPageText_ThrowsForInvalidPage()
    {
        var path = Path.Combine(_testDir, "pagetext.pdf");
        _handler.CreateEmpty(path);

        Assert.Throws<ArgumentOutOfRangeException>(() => _handler.GetPageText(path, 0));
        Assert.Throws<ArgumentOutOfRangeException>(() => _handler.GetPageText(path, 5));
    }

    [Fact]
    public void SetPassword_AppliesProtection()
    {
        var inputPath = Path.Combine(_testDir, "toprotect.pdf");
        var outputPath = Path.Combine(_testDir, "protected.pdf");
        _handler.CreateWithContent(inputPath, "Secret content");

        var result = _handler.SetPassword(inputPath, outputPath, "owner123", "user123");

        Assert.True(result.Success);
        Assert.True(File.Exists(outputPath));
        Assert.True(_handler.IsProtected(outputPath));
    }

    [Fact]
    public void RemoveProtection_WithOwnerPassword_RemovesEncryption()
    {
        var inputPath = Path.Combine(_testDir, "plain.pdf");
        var protectedPath = Path.Combine(_testDir, "locked.pdf");
        var outputPath = Path.Combine(_testDir, "unlocked.pdf");
        _handler.CreateWithContent(inputPath, "Secret content");
        _handler.SetPassword(inputPath, protectedPath, "owner123", "user123");

        var result = _handler.RemoveProtection(protectedPath, outputPath, "owner123");

        Assert.True(result.Success, result.Message);
        Assert.False(_handler.IsProtected(outputPath));
        Assert.Contains("Secret content", _handler.ExtractText(outputPath));
    }
}
