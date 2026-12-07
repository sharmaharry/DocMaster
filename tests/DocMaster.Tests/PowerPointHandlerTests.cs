using DocMaster.Common;
using DocMaster.PowerPoint;

namespace DocMaster.Tests;

public class PowerPointHandlerTests : IDisposable
{
    private readonly PowerPointHandler _handler = new();
    private readonly string _testDir;

    public PowerPointHandlerTests()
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
    public void SupportedTypes_ContainsPptx()
    {
        Assert.Contains(DocumentType.Pptx, _handler.SupportedTypes);
    }

    [Theory]
    [InlineData("test.pptx", true)]
    [InlineData("test.docx", false)]
    [InlineData("test.pdf", false)]
    public void CanHandle_ReturnsExpected(string file, bool expected)
    {
        Assert.Equal(expected, _handler.CanHandle(file));
    }

    [Fact]
    public void CreateEmpty_CreatesValidPptx()
    {
        var path = Path.Combine(_testDir, "empty.pptx");
        var result = _handler.CreateEmpty(path);

        Assert.True(result.Success);
        Assert.True(File.Exists(path));
        Assert.True(new FileInfo(path).Length > 0);
    }

    [Fact]
    public void CreateWithSlides_CreatesPresentation()
    {
        var path = Path.Combine(_testDir, "slides.pptx");
        var slides = new List<(string Title, string Content)>
        {
            ("Slide 1", "First slide content"),
            ("Slide 2", "Second slide content")
        };

        var result = _handler.CreateWithSlides(path, slides);

        Assert.True(result.Success);
        Assert.True(File.Exists(path));
    }

    [Fact]
    public void GetSlideCount_ReturnsCorrectCount()
    {
        var path = Path.Combine(_testDir, "count.pptx");
        var slides = new List<(string Title, string Content)>
        {
            ("S1", "C1"),
            ("S2", "C2"),
            ("S3", "C3")
        };
        _handler.CreateWithSlides(path, slides);

        var count = _handler.GetSlideCount(path);

        Assert.Equal(3, count);
    }

    [Fact]
    public void GetMetadata_ReturnsCorrectType()
    {
        var path = Path.Combine(_testDir, "meta.pptx");
        _handler.CreateEmpty(path);

        var metadata = _handler.GetMetadata(path);

        Assert.Equal(DocumentType.Pptx, metadata.DocumentType);
    }

    [Fact]
    public void ExtractText_ReturnsSlideContent()
    {
        var path = Path.Combine(_testDir, "text.pptx");
        var slides = new List<(string Title, string Content)>
        {
            ("Test Title", "Test body content")
        };
        _handler.CreateWithSlides(path, slides);

        var text = _handler.ExtractText(path);

        Assert.Contains("Test Title", text);
        Assert.Contains("Test body content", text);
    }

    [Fact]
    public void IsProtected_ReturnsFalseForUnprotected()
    {
        var path = Path.Combine(_testDir, "unprotected.pptx");
        _handler.CreateEmpty(path);

        Assert.False(_handler.IsProtected(path));
    }
}
