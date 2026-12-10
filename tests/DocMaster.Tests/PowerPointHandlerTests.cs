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

    private string CreateFourSlides(string name,
        Action<DocumentFormat.OpenXml.Packaging.PresentationPart,
            List<DocumentFormat.OpenXml.Packaging.SlidePart>>? customize = null)
    {
        var path = Path.Combine(_testDir, name);
        _handler.CreateWithSlides(path, new() { ("One", "a"), ("Two", "b"), ("Three", "c"), ("Four", "d") });
        using var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(path, true);
        var presentationPart = doc.PresentationPart!;
        var slides = presentationPart.Presentation!.SlideIdList!
            .Elements<DocumentFormat.OpenXml.Presentation.SlideId>()
            .Select(id => (DocumentFormat.OpenXml.Packaging.SlidePart)presentationPart.GetPartById(id.RelationshipId!))
            .ToList();
        customize?.Invoke(presentationPart, slides);
        return path;
    }

    private static void LinkSlide(DocumentFormat.OpenXml.Packaging.SlidePart from,
        DocumentFormat.OpenXml.Packaging.SlidePart to)
    {
        from.AddPart(to);
        from.Slide!.Descendants<DocumentFormat.OpenXml.Drawing.RunProperties>().First().Append(
            new DocumentFormat.OpenXml.Drawing.HyperlinkOnClick
            {
                Id = from.GetIdOfPart(to), Action = "ppaction://hlinksldjump"
            });
    }

    private static int SlideFileCount(string path)
    {
        using var zip = System.IO.Compression.ZipFile.OpenRead(path);
        return zip.Entries.Count(e => System.Text.RegularExpressions.Regex.IsMatch(
            e.FullName, @"slides/slide\d*\.xml$"));
    }

    [Fact]
    public void ExtractSlides_KeepsTheRange()
    {
        var input = CreateFourSlides("four.pptx");
        var output = Path.Combine(_testDir, "middle.pptx");

        var result = _handler.ExtractSlides(input, output, 2, 3);

        Assert.True(result.Success, result.Message);
        Assert.Equal(2, _handler.GetSlideCount(output));
        Assert.Contains("Two", _handler.GetSlideText(output, 1));
        Assert.Contains("Three", _handler.GetSlideText(output, 2));
        Assert.Equal(4, _handler.GetSlideCount(input));
    }

    [Fact]
    public void ExtractSlides_RemovedSlidesLeaveNoFiles_EvenWhenLinked()
    {
        // Kept slide 1 links to removed slide 3; removed slides 3 and 4 link to each other
        var input = CreateFourSlides("linked.pptx", (_, s) =>
        {
            LinkSlide(s[0], s[2]);
            LinkSlide(s[2], s[3]);
            LinkSlide(s[3], s[2]);
        });
        var output = Path.Combine(_testDir, "linked-out.pptx");

        var result = _handler.ExtractSlides(input, output, 1, 2);

        Assert.True(result.Success, result.Message);
        Assert.Equal(2, SlideFileCount(output));
        using var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(output, false);
        Assert.Empty(doc.PresentationPart!.SlideParts
            .SelectMany(p => p.Slide!.Descendants<DocumentFormat.OpenXml.Drawing.HyperlinkOnClick>()));
    }

    [Fact]
    public void ExtractSlides_UpdatesSectionsAndCustomShows()
    {
        var input = CreateFourSlides("sections.pptx", (presentationPart, slides) =>
        {
            var presentation = presentationPart.Presentation!;
            presentation.CustomShowList = new DocumentFormat.OpenXml.Presentation.CustomShowList(
                new DocumentFormat.OpenXml.Presentation.CustomShow(
                    new DocumentFormat.OpenXml.Presentation.SlideList(
                        new DocumentFormat.OpenXml.Presentation.SlideListEntry
                        {
                            Id = presentationPart.GetIdOfPart(slides[3])
                        })) { Name = "Short", Id = 0 });
            presentation.Append(new DocumentFormat.OpenXml.Presentation.PresentationExtensionList(
                new DocumentFormat.OpenXml.Presentation.PresentationExtension(
                    new DocumentFormat.OpenXml.Office2010.PowerPoint.SectionList(
                        new DocumentFormat.OpenXml.Office2010.PowerPoint.Section(
                            new DocumentFormat.OpenXml.Office2010.PowerPoint.SectionSlideIdList(
                                new DocumentFormat.OpenXml.Office2010.PowerPoint.SectionSlideIdListEntry { Id = 256 },
                                new DocumentFormat.OpenXml.Office2010.PowerPoint.SectionSlideIdListEntry { Id = 259 }))
                        { Name = "All", Id = "{00000000-0000-0000-0000-000000000001}" }))
                { Uri = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}" }));
        });
        var output = Path.Combine(_testDir, "sections-out.pptx");

        var result = _handler.ExtractSlides(input, output, 1, 1);

        Assert.True(result.Success, result.Message);
        using var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(output, false);
        var saved = doc.PresentationPart!.Presentation!;
        Assert.Null(saved.CustomShowList);
        var entry = saved.Descendants<DocumentFormat.OpenXml.Office2010.PowerPoint.SectionSlideIdListEntry>().Single();
        Assert.Equal(256u, entry.Id!.Value);
    }

    [Theory]
    [InlineData(0, 1)]
    [InlineData(3, 2)]
    [InlineData(1, 5)]
    public void ExtractSlides_InvalidRange_Fails(int start, int end)
    {
        var input = CreateFourSlides("range.pptx");
        var output = Path.Combine(_testDir, "range-out.pptx");

        var result = _handler.ExtractSlides(input, output, start, end);

        Assert.False(result.Success);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void ExtractSlides_DropsThumbnailAndDocumentPartList()
    {
        var input = CreateFourSlides("props.pptx");
        using (var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(input, true))
        {
            doc.AddNewPart<DocumentFormat.OpenXml.Packaging.ThumbnailPart>("image/jpeg", "rIdThumb")
                .FeedData(new MemoryStream(new byte[] { 1, 2, 3 }));
            doc.AddExtendedFilePropertiesPart().Properties = new DocumentFormat.OpenXml.ExtendedProperties.Properties(
                new DocumentFormat.OpenXml.ExtendedProperties.Application("SecretTitle"));
        }
        var output = Path.Combine(_testDir, "props-out.pptx");

        _handler.ExtractSlides(input, output, 2, 3);

        using var saved = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(output, false);
        Assert.Null(saved.ThumbnailPart);
        Assert.Null(saved.ExtendedFilePropertiesPart);
    }

    [Fact]
    public void ExtractSlides_RemovesSlideReferencedByViewSettings()
    {
        var input = CreateFourSlides("view.pptx", (presentationPart, slides) =>
        {
            var view = presentationPart.AddNewPart<DocumentFormat.OpenXml.Packaging.ViewPropertiesPart>();
            view.AddPart(slides[3]);
            view.ViewProperties = new DocumentFormat.OpenXml.Presentation.ViewProperties(
                new DocumentFormat.OpenXml.Presentation.OutlineViewProperties(
                    new DocumentFormat.OpenXml.Presentation.OutlineViewSlideList(
                        new DocumentFormat.OpenXml.Presentation.OutlineViewSlideListEntry
                        {
                            Id = view.GetIdOfPart(slides[3])
                        })));
        });
        var output = Path.Combine(_testDir, "view-out.pptx");

        var result = _handler.ExtractSlides(input, output, 1, 2);

        Assert.True(result.Success, result.Message);
        Assert.Equal(2, SlideFileCount(output));
    }

    [Fact]
    public void ExtractSlides_ZoomPreviewOfRemovedSlide_Fails()
    {
        var input = CreateFourSlides("zoom.pptx", (_, slides) =>
        {
            var zoom = new DocumentFormat.OpenXml.OpenXmlUnknownElement(
                "pslz", "sldZmObj", "http://schemas.microsoft.com/office/powerpoint/2016/slidezoom");
            zoom.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("sldId", "", "258"));
            slides[0].Slide!.CommonSlideData!.ShapeTree!.Append(zoom);
        });
        var output = Path.Combine(_testDir, "zoom-out.pptx");

        var result = _handler.ExtractSlides(input, output, 1, 2);

        Assert.False(result.Success);
        Assert.Contains("zoom", result.Message);
        Assert.False(File.Exists(output));
    }

    private static DocumentFormat.OpenXml.Drawing.TableCell SlideCell(params string[] paragraphs)
    {
        var body = new DocumentFormat.OpenXml.Drawing.TextBody(
            new DocumentFormat.OpenXml.Drawing.BodyProperties(),
            new DocumentFormat.OpenXml.Drawing.ListStyle());
        foreach (var text in paragraphs)
        {
            var paragraph = new DocumentFormat.OpenXml.Drawing.Paragraph();
            var parts = text.Split('|');
            for (var i = 0; i < parts.Length; i++)
            {
                if (i > 0) paragraph.Append(new DocumentFormat.OpenXml.Drawing.Break());
                paragraph.Append(new DocumentFormat.OpenXml.Drawing.Run(new DocumentFormat.OpenXml.Drawing.Text(parts[i])));
            }
            body.Append(paragraph);
        }

        return new DocumentFormat.OpenXml.Drawing.TableCell(body);
    }

    private static DocumentFormat.OpenXml.Drawing.TableRow SlideRow(
        params DocumentFormat.OpenXml.Drawing.TableCell[] cells) => new(cells);

    private static DocumentFormat.OpenXml.Drawing.Table SlideTable(
        params DocumentFormat.OpenXml.Drawing.TableRow[] rows) => new(rows);

    private string CreateDeckWithTables(string name,
        params (int Slide, DocumentFormat.OpenXml.Drawing.Table Table)[] tables)
    {
        var path = Path.Combine(_testDir, name);
        _handler.CreateWithSlides(path, new() { ("One", "a"), ("Two", "b"), ("Three", "c") });
        using var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(path, true);
        var presentationPart = doc.PresentationPart!;
        var slideParts = presentationPart.Presentation!.SlideIdList!
            .Elements<DocumentFormat.OpenXml.Presentation.SlideId>()
            .Select(id => (DocumentFormat.OpenXml.Packaging.SlidePart)presentationPart.GetPartById(id.RelationshipId!))
            .ToList();

        uint shapeId = 100;
        foreach (var (slide, table) in tables)
        {
            slideParts[slide - 1].Slide!.CommonSlideData!.ShapeTree!.Append(
                new DocumentFormat.OpenXml.Presentation.GraphicFrame(
                    new DocumentFormat.OpenXml.Presentation.NonVisualGraphicFrameProperties(
                        new DocumentFormat.OpenXml.Presentation.NonVisualDrawingProperties
                            { Id = shapeId++, Name = "Table" },
                        new DocumentFormat.OpenXml.Presentation.NonVisualGraphicFrameDrawingProperties(),
                        new DocumentFormat.OpenXml.Presentation.ApplicationNonVisualDrawingProperties()),
                    new DocumentFormat.OpenXml.Drawing.Graphic(
                        new DocumentFormat.OpenXml.Drawing.GraphicData(table)
                        {
                            Uri = "http://schemas.openxmlformats.org/drawingml/2006/table"
                        })));
        }

        return path;
    }

    [Fact]
    public void ReadTables_ReturnsTablesInSlideOrder()
    {
        var path = CreateDeckWithTables("tables.pptx",
            (3, SlideTable(SlideRow(SlideCell("Z")))),
            (1, SlideTable(SlideRow(SlideCell("A"), SlideCell("B")), SlideRow(SlideCell("1"), SlideCell("2")))));

        var tables = _handler.ReadTables(path);

        Assert.Equal(2, tables.Count);
        Assert.Equal(new[] { "A", "B" }, tables[0][0]);
        Assert.Equal(new[] { "1", "2" }, tables[0][1]);
        Assert.Equal(new[] { "Z" }, tables[1][0]);
    }

    [Fact]
    public void ReadTables_MergedCells_AreEmptyAfterTheFirst()
    {
        var wide = SlideCell("Wide");
        wide.GridSpan = 2;
        var acrossGhost = SlideCell("ghost");
        acrossGhost.HorizontalMerge = true;
        var tall = SlideCell("Tall");
        tall.RowSpan = 2;
        var belowGhost = SlideCell("ghost");
        belowGhost.VerticalMerge = true;
        var path = CreateDeckWithTables("merged.pptx", (1, SlideTable(
            SlideRow(wide, acrossGhost, SlideCell("C")),
            SlideRow(tall, SlideCell("y"), SlideCell("z")),
            SlideRow(belowGhost, SlideCell("y2"), SlideCell("z2")))));

        var table = _handler.ReadTables(path).Single();

        Assert.Equal(new[] { "Wide", "", "C" }, table[0]);
        Assert.Equal(new[] { "Tall", "y", "z" }, table[1]);
        Assert.Equal(new[] { "", "y2", "z2" }, table[2]);
    }

    [Fact]
    public void ReadTables_CellText_JoinsParagraphsAndKeepsLineBreaks()
    {
        var path = CreateDeckWithTables("text.pptx",
            (1, SlideTable(SlideRow(SlideCell("first|second", "next paragraph")))));

        var text = _handler.ReadTables(path).Single().Single().Single();

        Assert.Equal("first\nsecond\nnext paragraph", text);
    }

    [Fact]
    public void ReadTables_NoTables_ReturnsEmptyList()
    {
        var path = CreateDeckWithTables("none.pptx");

        Assert.Empty(_handler.ReadTables(path));
    }

    [Fact]
    public void ReadTables_EncryptedFile_Throws()
    {
        var path = Path.Combine(_testDir, "locked-tables.pptx");
        File.WriteAllBytes(path, new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 });

        Assert.Throws<InvalidOperationException>(() => _handler.ReadTables(path));
    }

    private string MakeDeck(string name, params string[] titles)
    {
        var path = Path.Combine(_testDir, name);
        _handler.CreateWithSlides(path, titles.Select(t => (t, t + " body")).ToList());
        return path;
    }

    [Fact]
    public void MergeDocuments_AppendsSlidesInOrder()
    {
        var a = MakeDeck("a.pptx", "A1", "A2");
        var b = MakeDeck("b.pptx", "B1");
        var c = MakeDeck("c.pptx", "C1", "C2");
        var output = Path.Combine(_testDir, "merged.pptx");

        var result = _handler.MergeDocuments(new[] { a, b, c }, output);

        Assert.True(result.Success, result.Message);
        Assert.Equal(5, _handler.GetSlideCount(output));
        Assert.Contains("A1", _handler.GetSlideText(output, 1));
        Assert.Contains("B1", _handler.GetSlideText(output, 3));
        Assert.Contains("C2", _handler.GetSlideText(output, 5));
        using var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(output, false);
        var ids = doc.PresentationPart!.Presentation!.SlideIdList!
            .Elements<DocumentFormat.OpenXml.Presentation.SlideId>().Select(s => s.Id!.Value).ToList();
        Assert.Equal(ids.Count, ids.Distinct().Count());
    }

    [Fact]
    public void MergeDocuments_KeepsTheFirstFileUnchanged()
    {
        var a = MakeDeck("a.pptx", "A1");
        var before = File.ReadAllBytes(a);
        var b = MakeDeck("b.pptx", "B1");

        Assert.True(_handler.MergeDocuments(new[] { a, b }, Path.Combine(_testDir, "merged.pptx")).Success);

        Assert.Equal(before, File.ReadAllBytes(a));
    }

    [Fact]
    public void MergeDocuments_AppendedSlideKeepsItsLayoutAndMaster()
    {
        var a = MakeDeck("a.pptx", "A1");
        var b = MakeDeck("b.pptx", "B1");
        AddMasterAndLayout(b);
        var output = Path.Combine(_testDir, "merged.pptx");

        var result = _handler.MergeDocuments(new[] { a, b }, output);

        Assert.True(result.Success, result.Message);
        using var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(output, false);
        var presentationPart = doc.PresentationPart!;
        var master = Assert.Single(presentationPart.SlideMasterParts);
        var slide = presentationPart.SlideParts.Single(s => s.SlideLayoutPart != null);
        Assert.Same(master, slide.SlideLayoutPart!.SlideMasterPart);
        Assert.Single(presentationPart.Presentation!.SlideMasterIdList!
            .Elements<DocumentFormat.OpenXml.Presentation.SlideMasterId>());
        var layoutIds = master.SlideMaster!.SlideLayoutIdList!
            .Elements<DocumentFormat.OpenXml.Presentation.SlideLayoutId>().Select(l => l.Id!.Value);
        var masterIds = presentationPart.Presentation.SlideMasterIdList!
            .Elements<DocumentFormat.OpenXml.Presentation.SlideMasterId>().Select(m => m.Id!.Value);
        Assert.Equal(layoutIds.Count() + masterIds.Count(), layoutIds.Concat(masterIds).Distinct().Count());
    }

    [Fact]
    public void MergeDocuments_AppendedSlideKeepsItsImage()
    {
        var a = MakeDeck("a.pptx", "A1");
        var b = MakeDeck("b.pptx", "B1");
        using (var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(b, true))
        {
            var slide = doc.PresentationPart!.SlideParts.First();
            var image = slide.AddNewPart<DocumentFormat.OpenXml.Packaging.ImagePart>("image/png");
            image.FeedData(new MemoryStream(new byte[] { 0x89, 0x50, 0x4E, 0x47, 1, 2, 3 }));
        }

        var output = Path.Combine(_testDir, "merged.pptx");
        Assert.True(_handler.MergeDocuments(new[] { a, b }, output).Success);

        using var merged = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(output, false);
        Assert.Single(merged.PresentationPart!.SlideParts.SelectMany(s => s.ImageParts));
    }

    [Fact]
    public void MergeDocuments_SpeakerNotesAreNotCopied_AndTheResultSaysSo()
    {
        var a = MakeDeck("a.pptx", "A1");
        var b = MakeDeck("b.pptx", "B1");
        using (var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(b, true))
        {
            var notes = doc.PresentationPart!.SlideParts.First().AddNewPart<DocumentFormat.OpenXml.Packaging.NotesSlidePart>();
            notes.NotesSlide = new DocumentFormat.OpenXml.Presentation.NotesSlide(
                new DocumentFormat.OpenXml.Presentation.CommonSlideData(
                    new DocumentFormat.OpenXml.Presentation.ShapeTree()));
        }

        var output = Path.Combine(_testDir, "merged.pptx");
        var result = _handler.MergeDocuments(new[] { a, b }, output);

        Assert.True(result.Success, result.Message);
        Assert.Contains("notes", result.Message, StringComparison.OrdinalIgnoreCase);
        using var merged = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(output, false);
        Assert.All(merged.PresentationPart!.SlideParts, s => Assert.Null(s.NotesSlidePart));
    }

    [Fact]
    public void MergeDocuments_DifferentSlideSizes_FailsAndWritesNothing()
    {
        var a = MakeDeck("a.pptx", "A1");
        var b = MakeDeck("b.pptx", "B1");
        using (var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(b, true))
            doc.PresentationPart!.Presentation!.SlideSize =
                new DocumentFormat.OpenXml.Presentation.SlideSize { Cx = 9144000, Cy = 6858000 };
        using (var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(a, true))
            doc.PresentationPart!.Presentation!.SlideSize =
                new DocumentFormat.OpenXml.Presentation.SlideSize { Cx = 12192000, Cy = 6858000 };

        var output = Path.Combine(_testDir, "merged.pptx");
        var result = _handler.MergeDocuments(new[] { a, b }, output);

        Assert.False(result.Success);
        Assert.Contains("size", result.Message, StringComparison.OrdinalIgnoreCase);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void MergeDocuments_InvalidArguments_Fail()
    {
        var a = MakeDeck("a.pptx", "A1");
        var output = Path.Combine(_testDir, "merged.pptx");
        var locked = Path.Combine(_testDir, "locked.pptx");
        File.WriteAllBytes(locked, new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 });

        Assert.False(_handler.MergeDocuments(Array.Empty<string>(), output).Success);
        Assert.False(_handler.MergeDocuments(new[] { a, Path.Combine(_testDir, "missing.pptx") }, output).Success);
        Assert.False(_handler.MergeDocuments(new[] { a }, a).Success);
        Assert.False(_handler.MergeDocuments(new[] { a, locked }, output).Success);
        Assert.False(File.Exists(output));
    }

    // Gives a deck one slide master with one layout (and the theme they need), and points its first slide at the layout
    private static void AddMasterAndLayout(string path)
    {
        using var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(path, true);
        var presentationPart = doc.PresentationPart!;
        var masterPart = presentationPart.AddNewPart<DocumentFormat.OpenXml.Packaging.SlideMasterPart>();
        var layoutPart = masterPart.AddNewPart<DocumentFormat.OpenXml.Packaging.SlideLayoutPart>();
        var themePart = masterPart.AddNewPart<DocumentFormat.OpenXml.Packaging.ThemePart>();
        themePart.Theme = new DocumentFormat.OpenXml.Drawing.Theme(
            "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"T\"><a:themeElements>" +
            "<a:clrScheme name=\"C\"><a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1><a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1>" +
            "<a:dk2><a:srgbClr val=\"1F497D\"/></a:dk2><a:lt2><a:srgbClr val=\"EEECE1\"/></a:lt2>" +
            "<a:accent1><a:srgbClr val=\"4F81BD\"/></a:accent1><a:accent2><a:srgbClr val=\"C0504D\"/></a:accent2><a:accent3><a:srgbClr val=\"9BBB59\"/></a:accent3>" +
            "<a:accent4><a:srgbClr val=\"8064A2\"/></a:accent4><a:accent5><a:srgbClr val=\"4BACC6\"/></a:accent5><a:accent6><a:srgbClr val=\"F79646\"/></a:accent6>" +
            "<a:hlink><a:srgbClr val=\"0000FF\"/></a:hlink><a:folHlink><a:srgbClr val=\"800080\"/></a:folHlink></a:clrScheme>" +
            "<a:fontScheme name=\"F\"><a:majorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont>" +
            "<a:minorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont></a:fontScheme>" +
            "<a:fmtScheme name=\"M\"><a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:fillStyleLst>" +
            "<a:lnStyleLst><a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln><a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln><a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln></a:lnStyleLst>" +
            "<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>" +
            "<a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>" +
            "</a:themeElements></a:theme>");
        masterPart.AddPart(themePart);

        static DocumentFormat.OpenXml.Presentation.CommonSlideData Empty() =>
            new(new DocumentFormat.OpenXml.Presentation.ShapeTree(
                new DocumentFormat.OpenXml.Presentation.NonVisualGroupShapeProperties(
                    new DocumentFormat.OpenXml.Presentation.NonVisualDrawingProperties { Id = 1, Name = "" },
                    new DocumentFormat.OpenXml.Presentation.NonVisualGroupShapeDrawingProperties(),
                    new DocumentFormat.OpenXml.Presentation.ApplicationNonVisualDrawingProperties()),
                new DocumentFormat.OpenXml.Presentation.GroupShapeProperties()));

        layoutPart.SlideLayout = new DocumentFormat.OpenXml.Presentation.SlideLayout(Empty());
        layoutPart.AddPart(masterPart);
        masterPart.SlideMaster = new DocumentFormat.OpenXml.Presentation.SlideMaster(
            Empty(),
            new DocumentFormat.OpenXml.Presentation.ColorMap
            {
                Background1 = DocumentFormat.OpenXml.Drawing.ColorSchemeIndexValues.Light1,
                Text1 = DocumentFormat.OpenXml.Drawing.ColorSchemeIndexValues.Dark1,
                Background2 = DocumentFormat.OpenXml.Drawing.ColorSchemeIndexValues.Light2,
                Text2 = DocumentFormat.OpenXml.Drawing.ColorSchemeIndexValues.Dark2,
                Accent1 = DocumentFormat.OpenXml.Drawing.ColorSchemeIndexValues.Accent1,
                Accent2 = DocumentFormat.OpenXml.Drawing.ColorSchemeIndexValues.Accent2,
                Accent3 = DocumentFormat.OpenXml.Drawing.ColorSchemeIndexValues.Accent3,
                Accent4 = DocumentFormat.OpenXml.Drawing.ColorSchemeIndexValues.Accent4,
                Accent5 = DocumentFormat.OpenXml.Drawing.ColorSchemeIndexValues.Accent5,
                Accent6 = DocumentFormat.OpenXml.Drawing.ColorSchemeIndexValues.Accent6,
                Hyperlink = DocumentFormat.OpenXml.Drawing.ColorSchemeIndexValues.Hyperlink,
                FollowedHyperlink = DocumentFormat.OpenXml.Drawing.ColorSchemeIndexValues.FollowedHyperlink
            },
            new DocumentFormat.OpenXml.Presentation.SlideLayoutIdList(
                new DocumentFormat.OpenXml.Presentation.SlideLayoutId
                {
                    Id = 2147483649, RelationshipId = masterPart.GetIdOfPart(layoutPart)
                }));

        var presentation = presentationPart.Presentation!;
        var masterIds = presentation.SlideMasterIdList ??= new DocumentFormat.OpenXml.Presentation.SlideMasterIdList();
        masterIds.Append(new DocumentFormat.OpenXml.Presentation.SlideMasterId
        {
            Id = 2147483648, RelationshipId = presentationPart.GetIdOfPart(masterPart)
        });
        presentationPart.SlideParts.First().AddPart(layoutPart);
    }

    [Fact]
    public void MergeDocuments_EveryDeckWithAMaster_GetsUniqueMasterAndLayoutIds()
    {
        var a = MakeDeck("a.pptx", "A1");
        var b = MakeDeck("b.pptx", "B1");
        var c = MakeDeck("c.pptx", "C1");
        AddMasterAndLayout(a);
        AddMasterAndLayout(b);
        AddMasterAndLayout(c);
        var output = Path.Combine(_testDir, "merged.pptx");

        var result = _handler.MergeDocuments(new[] { a, b, c }, output);

        Assert.True(result.Success, result.Message);
        using var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(output, false);
        var presentationPart = doc.PresentationPart!;
        var ids = presentationPart.Presentation!.SlideMasterIdList!
            .Elements<DocumentFormat.OpenXml.Presentation.SlideMasterId>().Select(m => m.Id!.Value)
            .Concat(presentationPart.SlideMasterParts.SelectMany(m => m.SlideMaster!.SlideLayoutIdList!
                .Elements<DocumentFormat.OpenXml.Presentation.SlideLayoutId>().Select(l => l.Id!.Value)))
            .ToList();
        Assert.Equal(6, ids.Count);
        Assert.Equal(ids.Count, ids.Distinct().Count());
    }

    [Fact]
    public void MergeDocuments_AppendedVideo_IsCopiedIntoTheNewFile()
    {
        var a = MakeDeck("a.pptx", "A1");
        var b = MakeDeck("b.pptx", "B1");
        using (var doc = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(b, true))
        {
            var media = doc.CreateMediaDataPart("video/mp4", ".mp4");
            using (var stream = media.GetStream()) stream.Write(new byte[] { 1, 2, 3, 4 });
            doc.PresentationPart!.SlideParts.First().AddVideoReferenceRelationship(media);
        }

        var output = Path.Combine(_testDir, "merged.pptx");
        var result = _handler.MergeDocuments(new[] { a, b }, output);

        Assert.True(result.Success, result.Message);
        using var merged = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(output, false);
        var slide = merged.PresentationPart!.SlideParts.Single(s => s.DataPartReferenceRelationships.Any());
        var copied = Assert.Single(slide.DataPartReferenceRelationships).DataPart;
        using var data = copied.GetStream();
        Assert.Equal(4, data.Length);
    }

    [Fact]
    public void MergeDocuments_FailureKeepsAnExistingOutputFile()
    {
        var a = MakeDeck("a.pptx", "A1");
        var output = Path.Combine(_testDir, "merged.pptx");
        File.WriteAllText(output, "precious");

        var result = _handler.MergeDocuments(new[] { a, Path.Combine(_testDir, "missing.pptx") }, output);

        Assert.False(result.Success);
        Assert.Equal("precious", File.ReadAllText(output));
    }
}
