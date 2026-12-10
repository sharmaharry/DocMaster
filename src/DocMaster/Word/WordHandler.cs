using System.IO.Packaging;
using System.Text;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocMaster.Common;
using DocumentType = DocMaster.Common.DocumentType;

namespace DocMaster.Word;

/// <summary>
/// Options for creating Word documents
/// </summary>
public class WordDocumentOptions
{
    /// <summary>Document title.</summary>
    public string? Title { get; set; }
    /// <summary>Document author.</summary>
    public string? Author { get; set; }
    /// <summary>Document subject.</summary>
    public string? Subject { get; set; }
    /// <summary>Document description.</summary>
    public string? Description { get; set; }
    /// <summary>Font family used for the text.</summary>
    public string FontName { get; set; } = "Calibri";
    /// <summary>Font size in points.</summary>
    public int FontSize { get; set; } = 11;
    /// <summary>Page width in inches.</summary>
    public double PageWidthInches { get; set; } = 8.5;
    /// <summary>Page height in inches.</summary>
    public double PageHeightInches { get; set; } = 11;
    /// <summary>Top margin in inches.</summary>
    public double MarginTopInches { get; set; } = 1;
    /// <summary>Bottom margin in inches.</summary>
    public double MarginBottomInches { get; set; } = 1;
    /// <summary>Left margin in inches.</summary>
    public double MarginLeftInches { get; set; } = 1;
    /// <summary>Right margin in inches.</summary>
    public double MarginRightInches { get; set; } = 1;
}

/// <summary>
/// Handler for DOCX and DOCM documents
/// </summary>
public class WordHandler : IDocumentHandler, IPasswordRemover, IDocumentCreator
{
    /// <inheritdoc />
    public IReadOnlyList<DocumentType> SupportedTypes =>
        new[] { DocumentType.Docx, DocumentType.Docm }.ToList().AsReadOnly();

    /// <inheritdoc />
    public bool CanHandle(string filePath)
    {
        var ext = Path.GetExtension(filePath).ToLowerInvariant();
        return ext == ".docx" || ext == ".docm";
    }

    /// <summary>
    /// Get metadata from a Word document
    /// </summary>
    public DocumentMetadata GetMetadata(string filePath)
    {
        var metadata = new DocumentMetadata
        {
            FileName = Path.GetFileName(filePath),
            DocumentType = DocumentTypeHelper.FromExtension(filePath),
            FileSizeBytes = new FileInfo(filePath).Length
        };

        if (IsFileEncrypted(filePath))
        {
            metadata.IsPasswordProtected = true;
            return metadata;
        }

        try
        {
            using var doc = WordprocessingDocument.Open(filePath, false);
            var props = doc.PackageProperties;
            metadata.Title = props.Title;
            metadata.Author = props.Creator;
            metadata.Subject = props.Subject;
            metadata.Description = props.Description;
            metadata.CreatedDate = props.Created;
            metadata.ModifiedDate = props.Modified;
            metadata.IsPasswordProtected = IsProtectedInternal(doc);
        }
        catch
        {
            metadata.IsPasswordProtected = true;
        }

        return metadata;
    }

    /// <summary>
    /// Extract all text from a Word document including headers, body, tables, and footers
    /// </summary>
    public string ExtractText(string filePath)
    {
        if (IsFileEncrypted(filePath))
            throw new InvalidOperationException("File is encrypted. Provide password to decrypt first.");

        var sb = new StringBuilder();
        using var doc = WordprocessingDocument.Open(filePath, false);
        var body = doc.MainDocumentPart?.Document?.Body;

        if (body == null) return string.Empty;

        // Extract headers
        foreach (var headerPart in doc.MainDocumentPart?.HeaderParts ?? Enumerable.Empty<HeaderPart>())
        {
            sb.AppendLine(headerPart.Header!.InnerText);
        }

        // Extract body text
        foreach (var element in body.Elements())
        {
            if (element is Paragraph para)
            {
                sb.AppendLine(para.InnerText);
            }
            else if (element is Table table)
            {
                foreach (var row in table.Elements<TableRow>())
                {
                    var cells = row.Elements<TableCell>().Select(c => c.InnerText);
                    sb.AppendLine(string.Join("\t", cells));
                }
            }
        }

        // Extract footers
        foreach (var footerPart in doc.MainDocumentPart?.FooterParts ?? Enumerable.Empty<FooterPart>())
        {
            sb.AppendLine(footerPart.Footer!.InnerText);
        }

        return sb.ToString().Trim();
    }

    /// <summary>
    /// Get the number of paragraphs in the document
    /// </summary>
    public int GetParagraphCount(string filePath)
    {
        using var doc = WordprocessingDocument.Open(filePath, false);
        return doc.MainDocumentPart?.Document?.Body?.Elements<Paragraph>().Count() ?? 0;
    }

    /// <summary>
    /// Get approximate word count
    /// </summary>
    public int GetWordCount(string filePath)
    {
        var text = ExtractText(filePath);
        return text.Split(new[] { ' ', '\t', '\n', '\r' }, StringSplitOptions.RemoveEmptyEntries).Length;
    }

    /// <summary>
    /// Get all paragraphs as a list of strings
    /// </summary>
    public List<string> GetParagraphs(string filePath)
    {
        using var doc = WordprocessingDocument.Open(filePath, false);
        return doc.MainDocumentPart?.Document?.Body?
            .Elements<Paragraph>()
            .Select(p => p.InnerText)
            .Where(t => !string.IsNullOrWhiteSpace(t))
            .ToList() ?? new List<string>();
    }

    /// <summary>
    /// Create an empty Word document
    /// </summary>
    public DocumentResult CreateEmpty(string outputPath)
    {
        try
        {
            using var doc = WordprocessingDocument.Create(outputPath, WordprocessingDocumentType.Document);
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            mainPart.Document.Save();
            return DocumentResult.Ok("Empty Word document created.", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to create document: {ex.Message}");
        }
    }

    /// <summary>
    /// Create a Word document with text content and options
    /// </summary>
    public DocumentResult CreateWithContent(string outputPath, string content, WordDocumentOptions? options = null)
    {
        options ??= new WordDocumentOptions();
        try
        {
            var docType = Path.GetExtension(outputPath).ToLowerInvariant() == ".docm"
                ? WordprocessingDocumentType.MacroEnabledDocument
                : WordprocessingDocumentType.Document;

            using var doc = WordprocessingDocument.Create(outputPath, docType);
            var mainPart = doc.AddMainDocumentPart();
            var body = new Body();

            // Add page settings
            var sectionProps = new SectionProperties(
                new PageSize
                {
                    Width = (UInt32Value)(uint)(options.PageWidthInches * 1440),
                    Height = (UInt32Value)(uint)(options.PageHeightInches * 1440)
                },
                new PageMargin
                {
                    Top = (int)(options.MarginTopInches * 1440),
                    Bottom = (int)(options.MarginBottomInches * 1440),
                    Left = (UInt32Value)(uint)(options.MarginLeftInches * 1440),
                    Right = (UInt32Value)(uint)(options.MarginRightInches * 1440)
                }
            );

            // Add content paragraphs
            var lines = content.Split('\n');
            foreach (var line in lines)
            {
                var run = new Run(new Text(line) { Space = SpaceProcessingModeValues.Preserve });
                run.RunProperties = new RunProperties(
                    new RunFonts { Ascii = options.FontName, HighAnsi = options.FontName },
                    new FontSize { Val = (options.FontSize * 2).ToString() }
                );
                body.AppendChild(new Paragraph(run));
            }

            body.AppendChild(sectionProps);
            mainPart.Document = new Document(body);

            // Set properties
            if (!string.IsNullOrEmpty(options.Title)) doc.PackageProperties.Title = options.Title;
            if (!string.IsNullOrEmpty(options.Author)) doc.PackageProperties.Creator = options.Author;
            if (!string.IsNullOrEmpty(options.Subject)) doc.PackageProperties.Subject = options.Subject;
            if (!string.IsNullOrEmpty(options.Description)) doc.PackageProperties.Description = options.Description;

            mainPart.Document.Save();
            return DocumentResult.Ok("Word document created with content.", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to create document: {ex.Message}");
        }
    }

    /// <summary>
    /// Find and replace text in a Word document
    /// </summary>
    public DocumentResult FindAndReplace(string inputPath, string outputPath, string find, string replace)
    {
        var invalid = TextReplacer.Validate(inputPath, outputPath, find);
        if (invalid != null) return invalid;
        if (IsFileEncrypted(inputPath)) return DocumentResult.Fail("File is encrypted.");

        try
        {
            File.Copy(inputPath, outputPath, true);
            using var doc = WordprocessingDocument.Open(outputPath, true);
            var body = doc.MainDocumentPart?.Document?.Body;
            if (body == null) return DocumentResult.Fail("Document body not found.");

            var count = 0;
            foreach (var paragraph in body.Descendants<Paragraph>())
            {
                // A text box nests paragraphs, so take only this paragraph's own content
                var content = paragraph.Descendants()
                    .Where(e => e.Ancestors<Paragraph>().First() == paragraph);
                var replaced = TextReplacer.ReplaceInParagraph(
                    content, e => e is Text, e => e is TabChar or Break or CarriageReturn, find, replace);

                // Fallback content duplicates a text box for older readers, so it is not counted
                if (!paragraph.Ancestors<AlternateContentFallback>().Any())
                    count += replaced;
            }

            doc.MainDocumentPart!.Document!.Save();
            return TextReplacer.Success(count, find, outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Find and replace failed: {ex.Message}");
        }
    }

    /// <summary>
    /// Merge multiple Word documents into one
    /// </summary>
    public DocumentResult MergeDocuments(IEnumerable<string> inputPaths, string outputPath)
    {
        try
        {
            var paths = inputPaths.ToList();
            if (paths.Count == 0) return DocumentResult.Fail("No input files provided.");

            File.Copy(paths[0], outputPath, true);
            using var mainDoc = WordprocessingDocument.Open(outputPath, true);
            var mainBody = mainDoc.MainDocumentPart!.Document!.Body!;

            // Remove section properties from main body for merging
            var mainSection = mainBody.Elements<SectionProperties>().FirstOrDefault();

            for (int i = 1; i < paths.Count; i++)
            {
                // Add page break before each merged document
                mainBody.AppendChild(new Paragraph(
                    new Run(new Break { Type = BreakValues.Page })));

                using var srcDoc = WordprocessingDocument.Open(paths[i], false);
                var srcBody = srcDoc.MainDocumentPart?.Document?.Body;
                if (srcBody == null) continue;

                foreach (var element in srcBody.Elements().ToList())
                {
                    if (element is SectionProperties) continue;
                    mainBody.AppendChild(element.CloneNode(true));
                }
            }

            if (mainSection != null)
            {
                mainBody.AppendChild(mainSection.CloneNode(true));
            }

            mainDoc.MainDocumentPart!.Document.Save();
            return DocumentResult.Ok($"Merged {paths.Count} documents.", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Merge failed: {ex.Message}");
        }
    }

    /// <summary>
    /// Read every table in the document body as rows of cell text. Merged cells keep their text in the
    /// first position, and a nested table is listed after the table that contains it.
    /// </summary>
    public List<List<List<string>>> ReadTables(string filePath)
    {
        if (IsFileEncrypted(filePath))
            throw new InvalidOperationException("File is encrypted. Provide password to decrypt first.");

        using var doc = WordprocessingDocument.Open(filePath, false);
        var body = doc.MainDocumentPart?.Document?.Body;
        if (body == null) return new List<List<List<string>>>();

        // Word stores a text box twice, once as a fallback for older readers
        return body.Descendants<Table>()
            .Where(table => !table.Ancestors<AlternateContentFallback>().Any())
            .Select(table => table.Elements().SelectMany(RowsOf).Where(row => row.TableRowProperties?.GetFirstChild<Deleted>() == null)
                .Select(ReadTableRow).ToList())
            .ToList();
    }

    // Rows and cells can be wrapped in content controls or custom XML
    private static IEnumerable<TableRow> RowsOf(OpenXmlElement element) => element switch
    {
        TableRow row => new[] { row },
        SdtRow sdt => (sdt.SdtContentRow?.Elements() ?? Enumerable.Empty<OpenXmlElement>()).SelectMany(RowsOf),
        CustomXmlRow custom => custom.Elements().SelectMany(RowsOf),
        _ => Enumerable.Empty<TableRow>()
    };

    private static IEnumerable<TableCell> CellsOf(OpenXmlElement element) => element switch
    {
        TableCell cell => new[] { cell },
        SdtCell sdt => (sdt.SdtContentCell?.Elements() ?? Enumerable.Empty<OpenXmlElement>()).SelectMany(CellsOf),
        CustomXmlCell custom => custom.Elements().SelectMany(CellsOf),
        _ => Enumerable.Empty<TableCell>()
    };

    private static List<string> ReadTableRow(TableRow row)
    {
        var cells = new List<string>();
        var rowProperties = row.TableRowProperties;
        for (var i = 0; i < (rowProperties?.GetFirstChild<GridBefore>()?.Val?.Value ?? 0); i++)
            cells.Add(string.Empty);

        foreach (var cell in row.Elements().SelectMany(CellsOf))
        {
            var properties = cell.TableCellProperties;
            var merge = properties?.VerticalMerge;
            var continuesAbove = merge != null && (merge.Val == null || merge.Val.Value == MergedCellValues.Continue);
            cells.Add(continuesAbove ? string.Empty : ReadCellText(cell));

            for (var i = 1; i < (properties?.GridSpan?.Val?.Value ?? 1); i++)
                cells.Add(string.Empty);
        }

        for (var i = 0; i < (rowProperties?.GetFirstChild<GridAfter>()?.Val?.Value ?? 0); i++)
            cells.Add(string.Empty);

        return cells;
    }

    private static string ReadCellText(TableCell cell)
    {
        // Leave out paragraphs of nested tables and of text boxes: they are not this cell's own text
        var textBox = cell.Ancestors<TextBoxContent>().FirstOrDefault();
        var paragraphs = cell.Descendants<Paragraph>()
            .Where(p => p.Ancestors<TableCell>().First() == cell
                        && p.Ancestors<TextBoxContent>().FirstOrDefault() == textBox);
        var lines = paragraphs
            // Word needs a paragraph after a nested table at the end of a cell; it is not text
            .Where(p => !(p.PreviousSibling() is Table && p.NextSibling() == null && !p.HasChildren))
            .Select(ReadParagraphText);
        return string.Join("\n", lines);
    }

    private static string ReadParagraphText(Paragraph paragraph)
    {
        var text = new StringBuilder();
        foreach (var element in paragraph.Descendants().Where(e => e.Ancestors<Paragraph>().First() == paragraph
                                                          && !e.Ancestors<DeletedRun>().Any()
                                                          && !e.Ancestors<MoveFromRun>().Any()))
        {
            switch (element)
            {
                case Text run:
                    text.Append(run.Text);
                    break;
                case TabChar:
                    text.Append('\t');
                    break;
                case CarriageReturn:
                    text.Append('\n');
                    break;
                case Break lineBreak when lineBreak.Type == null || lineBreak.Type.Value == BreakValues.TextWrapping:
                    text.Append('\n');
                    break;
            }
        }

        return text.ToString();
    }

    /// <summary>
    /// Check if the document has any protection
    /// </summary>
    public bool IsProtected(string filePath)
    {
        if (IsFileEncrypted(filePath)) return true;
        try
        {
            using var doc = WordprocessingDocument.Open(filePath, false);
            return IsProtectedInternal(doc);
        }
        catch
        {
            return true;
        }
    }

    private bool IsProtectedInternal(WordprocessingDocument doc)
    {
        var settings = doc.MainDocumentPart?.DocumentSettingsPart?.Settings;
        if (settings == null) return false;

        var docProtection = settings.Elements<DocumentProtection>().FirstOrDefault();
        if (docProtection != null) return true;

        var writeProtection = settings.Elements<WriteProtection>().FirstOrDefault();
        return writeProtection != null;
    }

    /// <summary>
    /// Remove password protection (requires password if encrypted)
    /// </summary>
    public DocumentResult RemoveProtection(string inputPath, string outputPath, string? password = null)
    {
        if (IsFileEncrypted(inputPath))
        {
            if (string.IsNullOrEmpty(password))
                return DocumentResult.Fail("File is encrypted. Password is required to decrypt.");

            return RemoveEncryption(inputPath, outputPath, password);
        }

        return RemoveEditingRestrictions(inputPath, outputPath);
    }

    /// <summary>
    /// Remove editing restrictions without needing the password
    /// </summary>
    public DocumentResult RemoveEditingRestrictions(string inputPath, string outputPath)
    {
        try
        {
            File.Copy(inputPath, outputPath, true);

            // First try with OpenXML SDK
            using (var doc = WordprocessingDocument.Open(outputPath, true))
            {
                var settings = doc.MainDocumentPart?.DocumentSettingsPart?.Settings;
                if (settings != null)
                {
                    var docProtection = settings.Elements<DocumentProtection>().FirstOrDefault();
                    docProtection?.Remove();

                    var writeProtection = settings.Elements<WriteProtection>().FirstOrDefault();
                    writeProtection?.Remove();

                    settings.Save();
                }
                doc.MainDocumentPart?.Document!.Save();
            }

            // Also try raw XML manipulation for thorough removal
            RemoveProtectionViaXml(outputPath);

            return DocumentResult.Ok("Editing restrictions removed.", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to remove protection: {ex.Message}");
        }
    }

    /// <summary>
    /// Remove encryption from a document (requires the original password)
    /// </summary>
    public DocumentResult RemoveEncryption(string inputPath, string outputPath, string password)
    {
        try
        {
            // Open encrypted package with password
            using var package = Package.Open(inputPath, FileMode.Open, FileAccess.Read);
            // Note: Full decryption of Office files requires COM interop or third-party library
            // This is a limitation - OpenXML SDK cannot decrypt files directly
            return DocumentResult.Fail(
                "Full file decryption requires the original Office application or a specialized decryption library. " +
                "OpenXML SDK can only remove editing restrictions, not file-level encryption. " +
                "Consider using Microsoft.Office.Interop.Word or a library like Aspose for full decryption.");
        }
        catch
        {
            return DocumentResult.Fail(
                "Cannot decrypt this file. Full encryption removal requires the original Office application. " +
                "DocMaster can remove editing restrictions (which don't require the password).");
        }
    }

    /// <summary>
    /// Remove protection by directly manipulating the XML inside the ZIP package
    /// </summary>
    private void RemoveProtectionViaXml(string filePath)
    {
        try
        {
            using var package = Package.Open(filePath, FileMode.Open, FileAccess.ReadWrite);
            var settingsUri = new Uri("/word/settings.xml", UriKind.Relative);

            if (!package.PartExists(settingsUri)) return;

            var settingsPart = package.GetPart(settingsUri);
            var xmlDoc = new XmlDocument();
            using (var stream = settingsPart.GetStream(FileMode.Open, FileAccess.Read))
            {
                xmlDoc.Load(stream);
            }

            var nsMgr = new XmlNamespaceManager(xmlDoc.NameTable);
            nsMgr.AddNamespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main");

            // Remove documentProtection
            var protectionNodes = xmlDoc.SelectNodes("//w:documentProtection", nsMgr);
            if (protectionNodes != null)
            {
                foreach (XmlNode node in protectionNodes)
                    node.ParentNode?.RemoveChild(node);
            }

            // Remove writeProtection
            var writeProtNodes = xmlDoc.SelectNodes("//w:writeProtection", nsMgr);
            if (writeProtNodes != null)
            {
                foreach (XmlNode node in writeProtNodes)
                    node.ParentNode?.RemoveChild(node);
            }

            using (var stream = settingsPart.GetStream(FileMode.Create, FileAccess.Write))
            {
                xmlDoc.Save(stream);
            }
        }
        catch
        {
            // Silent fail - SDK method already attempted
        }
    }

    /// <summary>
    /// Check if a file is OLE compound (encrypted) by reading magic bytes
    /// </summary>
    public static bool IsFileEncrypted(string filePath)
    {
        try
        {
            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read);
            var header = new byte[8];
            if (fs.Read(header, 0, 8) < 8) return false;

            // OLE Compound File magic bytes: D0 CF 11 E0 A1 B1 1A E1
            return header[0] == 0xD0 && header[1] == 0xCF &&
                   header[2] == 0x11 && header[3] == 0xE0 &&
                   header[4] == 0xA1 && header[5] == 0xB1 &&
                   header[6] == 0x1A && header[7] == 0xE1;
        }
        catch
        {
            return false;
        }
    }
}
