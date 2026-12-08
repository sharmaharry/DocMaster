using System.IO.Packaging;
using System.Text;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using DocMaster.Common;
using Drawing = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace DocMaster.PowerPoint;

/// <summary>
/// Handler for PPTX documents
/// </summary>
public class PowerPointHandler : IDocumentHandler, IPasswordRemover, IDocumentCreator
{
    /// <inheritdoc />
    public IReadOnlyList<DocumentType> SupportedTypes =>
        new[] { DocumentType.Pptx }.ToList().AsReadOnly();

    /// <inheritdoc />
    public bool CanHandle(string filePath)
    {
        return Path.GetExtension(filePath).ToLowerInvariant() == ".pptx";
    }

    /// <summary>
    /// Get metadata from a PowerPoint presentation
    /// </summary>
    public DocumentMetadata GetMetadata(string filePath)
    {
        var metadata = new DocumentMetadata
        {
            FileName = Path.GetFileName(filePath),
            DocumentType = DocumentType.Pptx,
            FileSizeBytes = new FileInfo(filePath).Length
        };

        if (Word.WordHandler.IsFileEncrypted(filePath))
        {
            metadata.IsPasswordProtected = true;
            return metadata;
        }

        try
        {
            using var doc = PresentationDocument.Open(filePath, false);
            var props = doc.PackageProperties;
            metadata.Title = props.Title;
            metadata.Author = props.Creator;
            metadata.Subject = props.Subject;
            metadata.Description = props.Description;
            metadata.CreatedDate = props.Created;
            metadata.ModifiedDate = props.Modified;
            metadata.IsPasswordProtected = IsProtected(filePath);
        }
        catch
        {
            metadata.IsPasswordProtected = true;
        }

        return metadata;
    }

    /// <summary>
    /// Extract all text from all slides and notes
    /// </summary>
    public string ExtractText(string filePath)
    {
        if (Word.WordHandler.IsFileEncrypted(filePath))
            throw new InvalidOperationException("File is encrypted.");

        var sb = new StringBuilder();
        using var doc = PresentationDocument.Open(filePath, false);
        var presentation = doc.PresentationPart?.Presentation;
        if (presentation?.SlideIdList == null) return string.Empty;

        int slideNum = 1;
        foreach (var slideId in presentation.SlideIdList.Elements<SlideId>())
        {
            var slidePart = (SlidePart)doc.PresentationPart!.GetPartById(slideId.RelationshipId!);
            sb.AppendLine($"--- Slide {slideNum} ---");

            // Extract slide text
            foreach (var text in slidePart.Slide!.Descendants<Drawing.Text>())
            {
                if (!string.IsNullOrWhiteSpace(text.Text))
                    sb.AppendLine(text.Text);
            }

            // Extract notes
            var notesPart = slidePart.NotesSlidePart;
            if (notesPart != null)
            {
                sb.AppendLine("[Notes]");
                foreach (var text in notesPart.NotesSlide!.Descendants<Drawing.Text>())
                {
                    if (!string.IsNullOrWhiteSpace(text.Text))
                        sb.AppendLine(text.Text);
                }
            }

            sb.AppendLine();
            slideNum++;
        }

        return sb.ToString().Trim();
    }

    /// <summary>
    /// Get the number of slides
    /// </summary>
    public int GetSlideCount(string filePath)
    {
        using var doc = PresentationDocument.Open(filePath, false);
        return doc.PresentationPart?.Presentation?.SlideIdList?.Count() ?? 0;
    }

    /// <summary>
    /// Get text from a specific slide (1-based index)
    /// </summary>
    public string GetSlideText(string filePath, int slideNumber)
    {
        using var doc = PresentationDocument.Open(filePath, false);
        var slideIds = doc.PresentationPart?.Presentation?.SlideIdList?.Elements<SlideId>().ToList();
        if (slideIds == null || slideNumber < 1 || slideNumber > slideIds.Count)
            throw new ArgumentOutOfRangeException(nameof(slideNumber));

        var slidePart = (SlidePart)doc.PresentationPart!.GetPartById(slideIds[slideNumber - 1].RelationshipId!);
        var sb = new StringBuilder();
        foreach (var text in slidePart.Slide!.Descendants<Drawing.Text>())
        {
            if (!string.IsNullOrWhiteSpace(text.Text))
                sb.AppendLine(text.Text);
        }
        return sb.ToString().Trim();
    }

    /// <summary>
    /// Create an empty presentation
    /// </summary>
    public DocumentResult CreateEmpty(string outputPath)
    {
        try
        {
            using var doc = PresentationDocument.Create(outputPath, PresentationDocumentType.Presentation);
            var presentationPart = doc.AddPresentationPart();
            presentationPart.Presentation = new Presentation(
                new SlideIdList(),
                new SlideSize { Cx = 9144000, Cy = 6858000 },
                new NotesSize { Cx = 6858000, Cy = 9144000 }
            );
            presentationPart.Presentation.Save();
            return DocumentResult.Ok("Empty presentation created.", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to create presentation: {ex.Message}");
        }
    }

    /// <summary>
    /// Create a presentation with slides from title/content pairs
    /// </summary>
    public DocumentResult CreateWithSlides(string outputPath, List<(string Title, string Content)> slides)
    {
        try
        {
            using var doc = PresentationDocument.Create(outputPath, PresentationDocumentType.Presentation);
            var presentationPart = doc.AddPresentationPart();
            presentationPart.Presentation = new Presentation(
                new SlideIdList(),
                new SlideSize { Cx = 9144000, Cy = 6858000 },
                new NotesSize { Cx = 6858000, Cy = 9144000 }
            );

            uint slideId = 256;
            foreach (var (title, content) in slides)
            {
                var slidePart = presentationPart.AddNewPart<SlidePart>();
                slidePart.Slide = CreateTextSlide(title, content);

                var slideIdList = presentationPart.Presentation.SlideIdList!;
                slideIdList.Append(new SlideId
                {
                    Id = slideId++,
                    RelationshipId = presentationPart.GetIdOfPart(slidePart)
                });
            }

            presentationPart.Presentation.Save();
            return DocumentResult.Ok($"Presentation created with {slides.Count} slides.", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to create presentation: {ex.Message}");
        }
    }

    /// <summary>
    /// Replace text on slides and in speaker notes
    /// </summary>
    public DocumentResult FindAndReplace(string inputPath, string outputPath, string find, string replace)
    {
        var invalid = TextReplacer.Validate(inputPath, outputPath, find);
        if (invalid != null) return invalid;
        if (Word.WordHandler.IsFileEncrypted(inputPath)) return DocumentResult.Fail("File is encrypted.");

        try
        {
            File.Copy(inputPath, outputPath, true);
            using var doc = PresentationDocument.Open(outputPath, true);
            var presentationPart = doc.PresentationPart;
            if (presentationPart == null) return DocumentResult.Fail("Presentation not found.");

            var count = 0;
            foreach (var slidePart in presentationPart.SlideParts)
            {
                var roots = new OpenXmlPartRootElement?[] { slidePart.Slide, slidePart.NotesSlidePart?.NotesSlide };
                foreach (var root in roots.OfType<OpenXmlPartRootElement>())
                {
                    foreach (var paragraph in root.Descendants<Drawing.Paragraph>())
                    {
                        count += TextReplacer.ReplaceInParagraph(
                            paragraph.Descendants(), e => e is Drawing.Text, e => e is Drawing.Break, find, replace);
                    }

                    root.Save();
                }
            }

            return TextReplacer.Success(count, find, outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Find and replace failed: {ex.Message}");
        }
    }

    /// <summary>
    /// Check if the presentation has protection
    /// </summary>
    public bool IsProtected(string filePath)
    {
        if (Word.WordHandler.IsFileEncrypted(filePath)) return true;
        try
        {
            using var doc = PresentationDocument.Open(filePath, false);
            var presentation = doc.PresentationPart?.Presentation;
            if (presentation == null) return false;

            var modVerifier = presentation.GetFirstChild<P.ModificationVerifier>();
            return modVerifier != null;
        }
        catch
        {
            return true;
        }
    }

    /// <summary>
    /// Remove protection from the presentation
    /// </summary>
    public DocumentResult RemoveProtection(string inputPath, string outputPath, string? password = null)
    {
        if (Word.WordHandler.IsFileEncrypted(inputPath))
        {
            return DocumentResult.Fail(
                "File is encrypted. Full encryption removal requires the original Office application.");
        }

        return RemoveEditingRestrictions(inputPath, outputPath);
    }

    /// <summary>
    /// Remove editing restrictions from the presentation
    /// </summary>
    public DocumentResult RemoveEditingRestrictions(string inputPath, string outputPath)
    {
        try
        {
            File.Copy(inputPath, outputPath, true);

            using (var doc = PresentationDocument.Open(outputPath, true))
            {
                var presentation = doc.PresentationPart?.Presentation;
                if (presentation != null)
                {
                    var modVerifier = presentation.GetFirstChild<P.ModificationVerifier>();
                    modVerifier?.Remove();
                    presentation.Save();
                }
            }

            RemoveProtectionViaXml(outputPath);

            return DocumentResult.Ok("PowerPoint protections removed.", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to remove protection: {ex.Message}");
        }
    }

    private void RemoveProtectionViaXml(string filePath)
    {
        try
        {
            using var package = Package.Open(filePath, FileMode.Open, FileAccess.ReadWrite);
            var presentationUri = new Uri("/ppt/presentation.xml", UriKind.Relative);

            if (!package.PartExists(presentationUri)) return;

            var part = package.GetPart(presentationUri);
            var xmlDoc = new XmlDocument();
            using (var stream = part.GetStream(FileMode.Open, FileAccess.Read))
            {
                xmlDoc.Load(stream);
            }

            var nsMgr = new XmlNamespaceManager(xmlDoc.NameTable);
            nsMgr.AddNamespace("p", "http://schemas.openxmlformats.org/presentationml/2006/main");

            var nodes = xmlDoc.SelectNodes("//p:modifyVerifier", nsMgr);
            if (nodes != null)
            {
                bool modified = false;
                foreach (XmlNode node in nodes)
                {
                    node.ParentNode?.RemoveChild(node);
                    modified = true;
                }

                if (modified)
                {
                    using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
                    xmlDoc.Save(stream);
                }
            }
        }
        catch
        {
            // Silent fail
        }
    }

    private Slide CreateTextSlide(string title, string content)
    {
        return new Slide(
            new CommonSlideData(
                new ShapeTree(
                    new P.NonVisualGroupShapeProperties(
                        new P.NonVisualDrawingProperties { Id = 1, Name = "" },
                        new P.NonVisualGroupShapeDrawingProperties(),
                        new ApplicationNonVisualDrawingProperties()
                    ),
                    new GroupShapeProperties(new Drawing.TransformGroup()),
                    CreateTextShape(2, "Title", title, 457200, 274638, 8229600, 1143000, 2800),
                    CreateTextShape(3, "Content", content, 457200, 1600200, 8229600, 4525963, 1800)
                )
            )
        );
    }

    private P.Shape CreateTextShape(uint id, string name, string text, int x, int y, int cx, int cy, int fontSize)
    {
        return new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = name },
                new P.NonVisualShapeDrawingProperties(),
                new ApplicationNonVisualDrawingProperties()
            ),
            new P.ShapeProperties(
                new Drawing.Transform2D(
                    new Drawing.Offset { X = x, Y = y },
                    new Drawing.Extents { Cx = cx, Cy = cy }
                ),
                new Drawing.PresetGeometry(new Drawing.AdjustValueList()) { Preset = Drawing.ShapeTypeValues.Rectangle }
            ),
            new P.TextBody(
                new Drawing.BodyProperties(),
                new Drawing.ListStyle(),
                new Drawing.Paragraph(
                    new Drawing.Run(
                        new Drawing.RunProperties { Language = "en-US", FontSize = fontSize },
                        new Drawing.Text(text)
                    )
                )
            )
        );
    }
}
