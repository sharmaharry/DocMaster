using System.Text;
using DocMaster.Common;
using PdfSharpCore.Drawing;
using PdfSharpCore.Pdf;
using PdfSharpCore.Pdf.IO;
using PdfSharpCore.Pdf.Security;

namespace DocMaster.Pdf;

/// <summary>
/// Handler for PDF document operations
/// </summary>
public class PdfHandler : IDocumentHandler, IDocumentCreator
{
    /// <summary>
    /// PDF creation options
    /// </summary>
    public class PdfDocumentOptions
    {
        /// <summary>Document title.</summary>
        public string Title { get; set; } = string.Empty;
        /// <summary>Document author.</summary>
        public string Author { get; set; } = string.Empty;
        /// <summary>Document subject.</summary>
        public string Subject { get; set; } = string.Empty;
        /// <summary>Font family used for the text.</summary>
        public string FontName { get; set; } = "Helvetica";
        /// <summary>Font size in points.</summary>
        public double FontSize { get; set; } = 12;
        /// <summary>Left margin in points.</summary>
        public double MarginLeft { get; set; } = 40;
        /// <summary>Top margin in points.</summary>
        public double MarginTop { get; set; } = 40;
        /// <summary>Right margin in points.</summary>
        public double MarginRight { get; set; } = 40;
        /// <summary>Bottom margin in points.</summary>
        public double MarginBottom { get; set; } = 40;
        /// <summary>Page width in points. Defaults to A4.</summary>
        public double PageWidth { get; set; } = 595;  // A4 in points
        /// <summary>Page height in points. Defaults to A4.</summary>
        public double PageHeight { get; set; } = 842;
    }

    /// <inheritdoc />
    public IReadOnlyList<DocumentType> SupportedTypes => new[] { DocumentType.Pdf };

    /// <inheritdoc />
    public bool CanHandle(string filePath)
    {
        var ext = Path.GetExtension(filePath);
        return ext.Equals(".pdf", StringComparison.OrdinalIgnoreCase);
    }

    // ── Metadata ─────────────────────────────────────────────────

    /// <summary>
    /// Get metadata from a PDF document
    /// </summary>
    public DocumentMetadata GetMetadata(string filePath)
    {
        using var document = PdfReader.Open(filePath, PdfDocumentOpenMode.InformationOnly);

        return new DocumentMetadata
        {
            FileName = Path.GetFileName(filePath),
            DocumentType = DocumentType.Pdf,
            FileSizeBytes = new FileInfo(filePath).Length,
            Title = document.Info.Title,
            Author = document.Info.Author,
            Subject = document.Info.Subject,
            Description = document.Info.Keywords,
            CreatedDate = document.Info.CreationDate != default ? document.Info.CreationDate : null,
            ModifiedDate = document.Info.ModificationDate != default ? document.Info.ModificationDate : null,
            IsPasswordProtected = IsProtected(filePath),
            CustomProperties = new Dictionary<string, string>
            {
                { "PageCount", document.PageCount.ToString() },
                { "Creator", document.Info.Creator ?? string.Empty },
                { "Producer", document.Info.Producer ?? string.Empty }
            }
        };
    }

    // ── Text Extraction ──────────────────────────────────────────

    /// <summary>
    /// Extract text content from a PDF document.
    /// Uses a basic content stream parser for text extraction.
    /// </summary>
    public string ExtractText(string filePath)
    {
        using var document = PdfReader.Open(filePath, PdfDocumentOpenMode.ReadOnly);
        var sb = new StringBuilder();

        for (int i = 0; i < document.PageCount; i++)
        {
            var page = document.Pages[i];
            var pageText = ExtractTextFromPage(page);
            if (!string.IsNullOrWhiteSpace(pageText))
            {
                if (sb.Length > 0) sb.AppendLine();
                sb.Append(pageText);
            }
        }

        return sb.ToString();
    }

    /// <summary>
    /// Get the number of pages in a PDF
    /// </summary>
    public int GetPageCount(string filePath)
    {
        using var document = PdfReader.Open(filePath, PdfDocumentOpenMode.InformationOnly);
        return document.PageCount;
    }

    /// <summary>
    /// Extract text from a specific page (1-based index)
    /// </summary>
    public string GetPageText(string filePath, int pageNumber)
    {
        using var document = PdfReader.Open(filePath, PdfDocumentOpenMode.ReadOnly);
        if (pageNumber < 1 || pageNumber > document.PageCount)
            throw new ArgumentOutOfRangeException(nameof(pageNumber),
                $"Page number must be between 1 and {document.PageCount}");

        return ExtractTextFromPage(document.Pages[pageNumber - 1]);
    }

    // ── Creation ─────────────────────────────────────────────────

    /// <summary>
    /// Create an empty PDF document
    /// </summary>
    public DocumentResult CreateEmpty(string outputPath)
    {
        try
        {
            var document = new PdfDocument();
            document.AddPage();
            document.Save(outputPath);
            return DocumentResult.Ok("Empty PDF created", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to create PDF: {ex.Message}");
        }
    }

    /// <summary>
    /// Create a PDF with text content
    /// </summary>
    public DocumentResult CreateWithContent(string outputPath, string content, PdfDocumentOptions? options = null)
    {
        try
        {
            options ??= new PdfDocumentOptions();
            var document = new PdfDocument();

            if (!string.IsNullOrWhiteSpace(options.Title))
                document.Info.Title = options.Title;
            if (!string.IsNullOrWhiteSpace(options.Author))
                document.Info.Author = options.Author;
            if (!string.IsNullOrWhiteSpace(options.Subject))
                document.Info.Subject = options.Subject;

            var font = new XFont(options.FontName, options.FontSize);
            var brush = XBrushes.Black;
            var usableWidth = options.PageWidth - options.MarginLeft - options.MarginRight;

            var lines = content.Split('\n');
            var page = document.AddPage();
            page.Width = new XUnit(options.PageWidth);
            page.Height = new XUnit(options.PageHeight);
            var gfx = XGraphics.FromPdfPage(page);
            double y = options.MarginTop;
            double lineHeight = options.FontSize * 1.5;

            foreach (var rawLine in lines)
            {
                var wrappedLines = WrapText(gfx, rawLine, font, usableWidth);
                foreach (var line in wrappedLines)
                {
                    if (y + lineHeight > options.PageHeight - options.MarginBottom)
                    {
                        page = document.AddPage();
                        page.Width = new XUnit(options.PageWidth);
                        page.Height = new XUnit(options.PageHeight);
                        gfx = XGraphics.FromPdfPage(page);
                        y = options.MarginTop;
                    }

                    gfx.DrawString(line, font, brush,
                        new XRect(options.MarginLeft, y, usableWidth, lineHeight),
                        XStringFormats.TopLeft);
                    y += lineHeight;
                }
            }

            document.Save(outputPath);
            return DocumentResult.Ok($"PDF created with {document.PageCount} page(s)", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to create PDF: {ex.Message}");
        }
    }

    // ── Merge & Split ────────────────────────────────────────────

    /// <summary>
    /// Merge multiple PDFs into one
    /// </summary>
    public DocumentResult MergeDocuments(IEnumerable<string> inputPaths, string outputPath)
    {
        try
        {
            var output = new PdfDocument();
            foreach (var path in inputPaths)
            {
                using var input = PdfReader.Open(path, PdfDocumentOpenMode.Import);
                for (int i = 0; i < input.PageCount; i++)
                {
                    output.AddPage(input.Pages[i]);
                }
            }
            output.Save(outputPath);
            return DocumentResult.Ok($"Merged into {output.PageCount} pages", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to merge PDFs: {ex.Message}");
        }
    }

    /// <summary>
    /// Extract specific pages from a PDF into a new document
    /// </summary>
    public DocumentResult ExtractPages(string inputPath, string outputPath, int startPage, int endPage)
    {
        try
        {
            using var input = PdfReader.Open(inputPath, PdfDocumentOpenMode.Import);
            if (startPage < 1 || endPage > input.PageCount || startPage > endPage)
                return DocumentResult.Fail(
                    $"Invalid page range {startPage}-{endPage}. Document has {input.PageCount} pages.");

            var output = new PdfDocument();
            for (int i = startPage - 1; i < endPage; i++)
            {
                output.AddPage(input.Pages[i]);
            }
            output.Save(outputPath);
            return DocumentResult.Ok($"Extracted pages {startPage}-{endPage}", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to extract pages: {ex.Message}");
        }
    }

    // ── Protection ───────────────────────────────────────────────

    /// <summary>
    /// Check if a PDF is password-protected
    /// </summary>
    public bool IsProtected(string filePath)
    {
        try
        {
            // Try to detect protection by reading raw bytes
            var bytes = File.ReadAllBytes(filePath);
            var content = Encoding.ASCII.GetString(bytes);
            return content.Contains("/Encrypt");
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Set a password on a PDF document
    /// </summary>
    public DocumentResult SetPassword(string inputPath, string outputPath,
        string ownerPassword, string? userPassword = null)
    {
        try
        {
            using var document = PdfReader.Open(inputPath, PdfDocumentOpenMode.Modify);

            var securitySettings = document.SecuritySettings;
            securitySettings.OwnerPassword = ownerPassword;
            if (!string.IsNullOrWhiteSpace(userPassword))
                securitySettings.UserPassword = userPassword;

            // Set permissions
            securitySettings.PermitAccessibilityExtractContent = true;
            securitySettings.PermitAnnotations = false;
            securitySettings.PermitAssembleDocument = false;
            securitySettings.PermitExtractContent = false;
            securitySettings.PermitFormsFill = false;
            securitySettings.PermitFullQualityPrint = true;
            securitySettings.PermitModifyDocument = false;
            securitySettings.PermitPrint = true;

            document.Save(outputPath);
            return DocumentResult.Ok("Password protection applied", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to set password: {ex.Message}");
        }
    }

    /// <summary>
    /// Remove password protection from a PDF
    /// </summary>
    public DocumentResult RemoveProtection(string inputPath, string outputPath, string? password = null)
    {
        try
        {
            PdfDocument document;
            if (!string.IsNullOrWhiteSpace(password))
            {
                document = PdfReader.Open(inputPath, password, PdfDocumentOpenMode.Modify);
            }
            else
            {
                document = PdfReader.Open(inputPath, PdfDocumentOpenMode.Modify);
            }

            using (document)
            {
                // Clear security settings by saving without encryption
                document.SecuritySettings.OwnerPassword = string.Empty;
                document.SecuritySettings.UserPassword = string.Empty;
                document.Save(outputPath);
            }

            return DocumentResult.Ok("Password protection removed from PDF", outputPath);
        }
        catch (PdfReaderException ex) when (ex.Message.Contains("password"))
        {
            return DocumentResult.Fail("Cannot open PDF: incorrect or missing password");
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to remove password: {ex.Message}");
        }
    }

    // ── Helpers ───────────────────────────────────────────────────

    private static string ExtractTextFromPage(PdfPage page)
    {
        // PdfSharpCore doesn't have built-in text extraction from existing PDFs.
        // We parse the content stream for text operators (Tj, TJ, ', ")
        try
        {
            var content = page.Contents;
            if (content == null || content.Elements.Count == 0)
                return string.Empty;

            var sb = new StringBuilder();
            foreach (var item in content.Elements)
            {
                if (item is PdfSharpCore.Pdf.Advanced.PdfReference reference)
                {
                    var stream = reference.Value as PdfSharpCore.Pdf.PdfDictionary;
                    if (stream != null && stream.Stream != null)
                    {
                        var bytes = stream.Stream.UnfilteredValue;
                        if (bytes != null && bytes.Length > 0)
                        {
                            var text = ExtractTextFromContentStream(bytes);
                            if (!string.IsNullOrWhiteSpace(text))
                                sb.Append(text);
                        }
                    }
                }
            }

            return sb.ToString().Trim();
        }
        catch
        {
            return string.Empty;
        }
    }

    private static string ExtractTextFromContentStream(byte[] streamBytes)
    {
        var sb = new StringBuilder();
        var streamText = Encoding.UTF8.GetString(streamBytes);

        // Parse PDF text operators: (text) Tj, [(text)] TJ
        int i = 0;
        while (i < streamText.Length)
        {
            if (streamText[i] == '(')
            {
                // Extract string literal
                int depth = 1;
                int start = i + 1;
                i++;
                while (i < streamText.Length && depth > 0)
                {
                    if (streamText[i] == '(' && streamText[i - 1] != '\\') depth++;
                    else if (streamText[i] == ')' && streamText[i - 1] != '\\') depth--;
                    i++;
                }

                var extracted = streamText[start..(i - 1)];
                // Unescape common PDF string escapes
                extracted = extracted
                    .Replace("\\n", "\n")
                    .Replace("\\r", "\r")
                    .Replace("\\t", "\t")
                    .Replace("\\(", "(")
                    .Replace("\\)", ")")
                    .Replace("\\\\", "\\");
                sb.Append(extracted);
            }
            else if (i + 1 < streamText.Length && streamText[i] == 'T' && streamText[i + 1] == '*')
            {
                sb.AppendLine();
                i += 2;
            }
            else
            {
                i++;
            }
        }

        return sb.ToString();
    }

    private static List<string> WrapText(XGraphics gfx, string text, XFont font, double maxWidth)
    {
        var lines = new List<string>();
        if (string.IsNullOrEmpty(text))
        {
            lines.Add(string.Empty);
            return lines;
        }

        var words = text.Split(' ');
        var currentLine = new StringBuilder();

        foreach (var word in words)
        {
            var testLine = currentLine.Length == 0 ? word : $"{currentLine} {word}";
            var size = gfx.MeasureString(testLine, font);

            if (size.Width > maxWidth && currentLine.Length > 0)
            {
                lines.Add(currentLine.ToString());
                currentLine.Clear();
                currentLine.Append(word);
            }
            else
            {
                currentLine.Clear();
                currentLine.Append(testLine);
            }
        }

        if (currentLine.Length > 0)
            lines.Add(currentLine.ToString());

        return lines;
    }
}
