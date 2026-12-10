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
    /// Copy a range of slides (1-based, inclusive) into a new presentation
    /// </summary>
    public DocumentResult ExtractSlides(string inputPath, string outputPath, int startSlide, int endSlide)
    {
        var copied = false;
        var invalid = PathGuard.Check(inputPath, outputPath);
        if (invalid != null) return invalid;
        if (Word.WordHandler.IsFileEncrypted(inputPath)) return DocumentResult.Fail("File is encrypted.");

        try
        {
            var total = GetSlideCount(inputPath);
            if (startSlide < 1 || endSlide < startSlide || endSlide > total)
                return DocumentResult.Fail(
                    $"Invalid slide range {startSlide}-{endSlide}. Presentation has {total} slides.");

            if (HasZoomPreviewOfRemovedSlide(inputPath, startSlide, endSlide))
                return DocumentResult.Fail(
                    "A slide or section zoom on a kept slide shows a picture of a removed slide. Delete the zoom first.");

            File.Copy(inputPath, outputPath, true);
            copied = true;
            using var doc = PresentationDocument.Open(outputPath, true);
            var presentationPart = doc.PresentationPart!;
            var presentation = presentationPart.Presentation!;

            var removed = presentation.SlideIdList!.Elements<SlideId>()
                .Where((_, i) => i < startSlide - 1 || i >= endSlide)
                .ToList();
            var removedParts = removed
                .Select(id => (OpenXmlPart)presentationPart.GetPartById(id.RelationshipId!))
                .ToHashSet();
            var removedIds = removed.Select(id => id.Id!.Value).ToHashSet();
            var removedRelationships = removed.Select(id => id.RelationshipId!.Value!).ToHashSet();

            // Any link to a removed slide (from another slide, view settings and so on) keeps it in the file
            foreach (var owner in ReachableParts(doc, removedParts).Where(p => p != presentationPart).ToList())
            {
                foreach (var link in owner.Parts.Where(p => removedParts.Contains(p.OpenXmlPart)).ToList())
                {
                    owner.RootElement?.Descendants()
                        .Where(e => e.GetAttributes().Any(a =>
                            a.NamespaceUri == RelationshipNamespace && a.Value == link.RelationshipId))
                        .ToList()
                        .ForEach(e => e.Remove());
                    owner.DeletePart(link.RelationshipId);
                }
            }

            foreach (var entry in presentation.Descendants<SlideListEntry>().ToList())
            {
                if (removedRelationships.Contains(entry.Id!.Value!)) entry.Remove();
            }

            foreach (var show in presentation.Descendants<CustomShow>().ToList())
            {
                if (!show.Descendants<SlideListEntry>().Any()) show.Remove();
            }

            if (presentation.CustomShowList is { HasChildren: false } emptyList) emptyList.Remove();

            foreach (var entry in presentation
                         .Descendants<DocumentFormat.OpenXml.Office2010.PowerPoint.SectionSlideIdListEntry>()
                         .ToList())
            {
                if (removedIds.Contains(entry.Id!.Value)) entry.Remove();
            }

            foreach (var slideId in removed)
            {
                var part = presentationPart.GetPartById(slideId.RelationshipId!);
                slideId.Remove();
                presentationPart.DeletePart(part);
            }

            if (removed.Count > 0)
            {
                // The preview picture and the list of slide titles would still show what was removed
                if (doc.ThumbnailPart != null) doc.DeletePart(doc.ThumbnailPart);
                if (doc.ExtendedFilePropertiesPart != null) doc.DeletePart(doc.ExtendedFilePropertiesPart);
            }

            if (ReachableParts(doc, new HashSet<OpenXmlPart>()).Any(removedParts.Contains))
                throw new InvalidOperationException("A removed slide is still referenced inside the file.");

            presentation.Save();
            return DocumentResult.Ok($"Extracted slides {startSlide}-{endSlide}.", outputPath);
        }
        catch (Exception ex)
        {
            // Do not leave a partial result. Before the copy, an existing file is left alone
            if (copied && File.Exists(outputPath)) File.Delete(outputPath);
            return DocumentResult.Fail($"Failed to extract slides: {ex.Message}");
        }
    }

    private const string RelationshipNamespace =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private static HashSet<OpenXmlPart> ReachableParts(OpenXmlPartContainer root, HashSet<OpenXmlPart> doNotEnter)
    {
        var found = new HashSet<OpenXmlPart>();
        var queue = new Queue<OpenXmlPartContainer>(new[] { root });
        while (queue.Count > 0)
        {
            foreach (var child in queue.Dequeue().Parts.Select(p => p.OpenXmlPart))
            {
                if (!doNotEnter.Contains(child) && found.Add(child))
                    queue.Enqueue(child);
            }
        }

        return found;
    }

    // A zoom stores a rendered picture of its target slide
    private static bool HasZoomPreviewOfRemovedSlide(string path, int startSlide, int endSlide)
    {
        using var doc = PresentationDocument.Open(path, false);
        var presentationPart = doc.PresentationPart!;
        var ids = presentationPart.Presentation!.SlideIdList!.Elements<SlideId>().ToList();
        var removedIds = ids.Where((_, i) => i < startSlide - 1 || i >= endSlide)
            .Select(id => id.Id!.Value.ToString())
            .ToHashSet();
        if (removedIds.Count == 0) return false;

        return ids.Skip(startSlide - 1).Take(endSlide - startSlide + 1)
            .Select(id => (SlidePart)presentationPart.GetPartById(id.RelationshipId!))
            .SelectMany(part => part.Slide!.Descendants())
            .Any(e => e.LocalName == "sectionZmObj"
                      || (e.LocalName == "sldZmObj"
                          && e.GetAttributes().Any(a => a.LocalName == "sldId" && removedIds.Contains(a.Value!))));
    }

    /// <summary>
    /// Append the slides of every later presentation to a copy of the first, with their layouts, masters,
    /// themes and images. Speaker notes of appended slides are not copied.
    /// </summary>
    public DocumentResult MergeDocuments(IEnumerable<string> inputPaths, string outputPath)
    {
        var paths = inputPaths?.ToList() ?? new List<string>();
        if (paths.Count == 0) return DocumentResult.Fail("No input files provided.");

        foreach (var path in paths)
        {
            var invalid = PathGuard.Check(path, outputPath);
            if (invalid != null) return invalid;
            if (!File.Exists(path)) return DocumentResult.Fail($"File not found: {path}");
            if (Word.WordHandler.IsFileEncrypted(path))
                return DocumentResult.Fail($"{Path.GetFileName(path)} is encrypted.");
        }

        var temp = $"{outputPath}.{Guid.NewGuid():N}.tmp";
        try
        {
            // Check every later file before anything is written
            var firstSize = SlideSizeOf(paths[0]);
            foreach (var path in paths.Skip(1))
            {
                if (SlideSizeOf(path) != firstSize)
                    return DocumentResult.Fail(
                        $"{Path.GetFileName(path)} has a different slide size than {Path.GetFileName(paths[0])}.");
                if (HasSlideLinks(path))
                    return DocumentResult.Fail(
                        $"{Path.GetFileName(path)} has a link or zoom to another slide, which would point at the wrong slide after merging.");
            }

            // Work on a temporary copy, so a failure never touches a file that is already at the output path
            File.Copy(paths[0], temp, true);
            var notesSkipped = false;
            using (var target = PresentationDocument.Open(temp, true))
            {
                var targetPart = target.PresentationPart!;
                var presentation = targetPart.Presentation!;
                RemoveSections(presentation);
                presentation.SlideIdList ??= new SlideIdList();

                foreach (var path in paths.Skip(1))
                {
                    using var source = PresentationDocument.Open(path, false);
                    notesSkipped |= AppendSlides(source.PresentationPart!, targetPart);
                }

                presentation.Save();
                if (target.ThumbnailPart != null) target.DeletePart(target.ThumbnailPart);
                if (target.ExtendedFilePropertiesPart != null) target.DeletePart(target.ExtendedFilePropertiesPart);
            }

            var message = $"Merged {paths.Count} presentations into {GetSlideCount(temp)} slides.";
            if (notesSkipped) message += " Speaker notes of appended slides were not copied.";
            File.Move(temp, outputPath, true);
            return DocumentResult.Ok(message, outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to merge presentations: {ex.Message}");
        }
        finally
        {
            if (File.Exists(temp)) File.Delete(temp);
        }
    }

    private static (long Width, long Height) SlideSizeOf(string path)
    {
        using var doc = PresentationDocument.Open(path, false);
        var size = doc.PresentationPart?.Presentation?.SlideSize;
        return (size?.Cx?.Value ?? 0, size?.Cy?.Value ?? 0);
    }

    private static bool HasSlideLinks(string path)
    {
        using var doc = PresentationDocument.Open(path, false);
        return doc.PresentationPart!.SlideParts.Any(slide =>
            slide.Slide!.Descendants<Drawing.HyperlinkOnClick>()
                .Any(h => h.Action?.Value?.Contains("ppaction://hlinksldjump", StringComparison.Ordinal) == true
                          || h.Action?.Value?.Contains("ppaction://hlinkshowjump", StringComparison.Ordinal) == true)
            || slide.Slide.Descendants().Any(e => e.LocalName is "sldZmObj" or "sectionZmObj"));
    }

    // Slides added after the last section would belong to no section
    private static void RemoveSections(Presentation presentation)
    {
        foreach (var extension in presentation.PresentationExtensionList?.Elements<PresentationExtension>().ToList()
                                  ?? new List<PresentationExtension>())
        {
            if (extension.Descendants<DocumentFormat.OpenXml.Office2010.PowerPoint.SectionList>().Any())
                extension.Remove();
        }
    }

    // Returns true when a slide had speaker notes that were left behind
    private static bool AppendSlides(PresentationPart source, PresentationPart target)
    {
        var notesSkipped = false;
        var presentation = target.Presentation!;

        // Copy each master once, with its layouts and theme. Layout parts keep their relationship ids.
        var copiedMedia = new Dictionary<MediaDataPart, MediaDataPart>();
        var copiedMasters = new Dictionary<SlideMasterPart, SlideMasterPart>();
        foreach (var master in source.SlideMasterParts)
        {
            var copy = target.AddPart(master);
            copiedMasters[master] = copy;

            var masterIds = presentation.SlideMasterIdList ??= new SlideMasterIdList();
            var layoutIds = copy.SlideMaster!.SlideLayoutIdList!.Elements<SlideLayoutId>().ToList();
            var used = UsedLayoutAndMasterIds(target);
            var next = Math.Max(used.DefaultIfEmpty(2147483647u).Max() + 1, 2147483648u);
            var masterEntry = new SlideMasterId { Id = next++, RelationshipId = target.GetIdOfPart(copy) };
            foreach (var layoutId in layoutIds) layoutId.Id = next++;
            masterIds.Append(masterEntry);
            copy.SlideMaster.Save();
        }

        var slideIds = presentation.SlideIdList!;
        foreach (var sourceId in source.Presentation!.SlideIdList!.Elements<SlideId>())
        {
            var sourceSlide = (SlidePart)source.GetPartById(sourceId.RelationshipId!);
            var slide = target.AddNewPart<SlidePart>();
            using (var stream = sourceSlide.GetStream())
                slide.FeedData(stream);

            foreach (var pair in sourceSlide.Parts)
            {
                if (pair.OpenXmlPart is NotesSlidePart)
                {
                    notesSkipped = true;
                    continue;
                }

                if (pair.OpenXmlPart is SlideLayoutPart layout)
                {
                    // The copied master keeps the relationship ids of its layouts
                    var sourceMaster = layout.SlideMasterPart!;
                    var copiedMaster = copiedMasters[sourceMaster];
                    slide.AddPart(copiedMaster.GetPartById(sourceMaster.GetIdOfPart(layout)), pair.RelationshipId);
                    continue;
                }

                slide.AddPart(pair.OpenXmlPart, pair.RelationshipId);
            }

            foreach (var data in sourceSlide.DataPartReferenceRelationships)
            {
                if (data.DataPart is not MediaDataPart sourceMedia) continue;
                if (!copiedMedia.TryGetValue(sourceMedia, out var media))
                {
                    media = ((PresentationDocument)target.OpenXmlPackage)
                        .CreateMediaDataPart(sourceMedia.ContentType, Path.GetExtension(sourceMedia.Uri.ToString()));
                    using var from = sourceMedia.GetStream();
                    using var to = media.GetStream(FileMode.Create);
                    from.CopyTo(to);
                    copiedMedia[sourceMedia] = media;
                }

                switch (data)
                {
                    case AudioReferenceRelationship:
                        slide.AddAudioReferenceRelationship(media, data.Id);
                        break;
                    case VideoReferenceRelationship:
                        slide.AddVideoReferenceRelationship(media, data.Id);
                        break;
                    default:
                        slide.AddMediaReferenceRelationship(media, data.Id);
                        break;
                }
            }
            foreach (var link in sourceSlide.HyperlinkRelationships)
                slide.AddHyperlinkRelationship(link.Uri, link.IsExternal, link.Id);
            foreach (var external in sourceSlide.ExternalRelationships)
                slide.AddExternalRelationship(external.RelationshipType, external.Uri, external.Id);

            var newId = Math.Max(slideIds.Elements<SlideId>().Select(s => s.Id!.Value).DefaultIfEmpty(255u).Max() + 1, 256u);
            slideIds.Append(new SlideId { Id = newId, RelationshipId = target.GetIdOfPart(slide) });
        }

        return notesSkipped;
    }

    // Master and layout ids share one number space. Layout ids are stored in the master parts.
    private static IEnumerable<uint> UsedLayoutAndMasterIds(PresentationPart part) =>
        part.Presentation!.SlideMasterIdList!.Elements<SlideMasterId>().Select(m => m.Id!.Value)
            .Concat(part.SlideMasterParts.SelectMany(m =>
                m.SlideMaster!.SlideLayoutIdList?.Elements<SlideLayoutId>().Select(l => l.Id!.Value)
                ?? Enumerable.Empty<uint>()));

    /// <summary>
    /// Read every table on the slides as rows of cell text, in slide order. Merged cells keep their text
    /// in the first position.
    /// </summary>
    public List<List<List<string>>> ReadTables(string filePath)
    {
        if (Word.WordHandler.IsFileEncrypted(filePath))
            throw new InvalidOperationException("File is encrypted.");

        using var doc = PresentationDocument.Open(filePath, false);
        var presentationPart = doc.PresentationPart;
        var slideIds = presentationPart?.Presentation?.SlideIdList?.Elements<SlideId>()
                       ?? Enumerable.Empty<SlideId>();

        return slideIds
            .Select(id => (SlidePart)presentationPart!.GetPartById(id.RelationshipId!))
            .SelectMany(slide => slide.Slide!.Descendants<Drawing.Table>())
            .Select(table => table.Elements<Drawing.TableRow>()
                .Select(row => row.Elements<Drawing.TableCell>()
                    .Select(cell => cell.HorizontalMerge?.Value == true || cell.VerticalMerge?.Value == true
                        ? string.Empty
                        : ReadCellText(cell))
                    .ToList())
                .ToList())
            .ToList();
    }

    private static string ReadCellText(Drawing.TableCell cell) =>
        string.Join("\n", cell.TextBody?.Elements<Drawing.Paragraph>().Select(paragraph =>
            string.Concat(paragraph.Descendants().Select(e => e switch
            {
                Drawing.Text text => text.Text,
                Drawing.Break => "\n",
                _ => string.Empty
            }))) ?? Enumerable.Empty<string>());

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
