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
}
