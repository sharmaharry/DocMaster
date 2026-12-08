namespace DocMaster.Common;

/// <summary>
/// Supported document types
/// </summary>
public enum DocumentType
{
    /// <summary>The file type is not recognized.</summary>
    Unknown,
    /// <summary>Word document (.docx).</summary>
    Docx,
    /// <summary>Macro-enabled Word document (.docm).</summary>
    Docm,
    /// <summary>Excel workbook (.xlsx).</summary>
    Xlsx,
    /// <summary>Macro-enabled Excel workbook (.xlsm).</summary>
    Xlsm,
    /// <summary>PowerPoint presentation (.pptx).</summary>
    Pptx,
    /// <summary>PDF document (.pdf).</summary>
    Pdf,
    /// <summary>Comma-separated values file (.csv).</summary>
    Csv,
    /// <summary>Tab-separated values file (.tsv).</summary>
    Tsv
}

/// <summary>
/// Types of document protection
/// </summary>
public enum ProtectionType
{
    /// <summary>No protection.</summary>
    None,
    /// <summary>Editing is restricted.</summary>
    EditingRestriction,
    /// <summary>The file is encrypted with a password.</summary>
    PasswordEncryption,
    /// <summary>The document structure is protected.</summary>
    StructureProtection,
    /// <summary>A worksheet is protected.</summary>
    SheetProtection
}

/// <summary>
/// Result of a document operation
/// </summary>
public class DocumentResult
{
    /// <summary>Whether the operation succeeded.</summary>
    public bool Success { get; set; }
    /// <summary>Description of the outcome.</summary>
    public string Message { get; set; } = string.Empty;
    /// <summary>Path of the output file, if one was produced.</summary>
    public string? OutputPath { get; set; }

    /// <summary>Creates a successful result.</summary>
    public static DocumentResult Ok(string message, string? outputPath = null) =>
        new() { Success = true, Message = message, OutputPath = outputPath };

    /// <summary>Creates a failed result.</summary>
    public static DocumentResult Fail(string message) =>
        new() { Success = false, Message = message };
}

/// <summary>
/// Document metadata information
/// </summary>
public class DocumentMetadata
{
    /// <summary>File name without the directory.</summary>
    public string FileName { get; set; } = string.Empty;
    /// <summary>Type of the document.</summary>
    public DocumentType DocumentType { get; set; }
    /// <summary>File size in bytes.</summary>
    public long FileSizeBytes { get; set; }
    /// <summary>Document title, if set.</summary>
    public string? Title { get; set; }
    /// <summary>Document author, if set.</summary>
    public string? Author { get; set; }
    /// <summary>Document subject, if set.</summary>
    public string? Subject { get; set; }
    /// <summary>Document description, if set.</summary>
    public string? Description { get; set; }
    /// <summary>When the document was created, if known.</summary>
    public DateTime? CreatedDate { get; set; }
    /// <summary>When the document was last modified, if known.</summary>
    public DateTime? ModifiedDate { get; set; }
    /// <summary>Whether the document is protected.</summary>
    public bool IsPasswordProtected { get; set; }
    /// <summary>Additional format-specific properties.</summary>
    public Dictionary<string, string> CustomProperties { get; set; } = new();
}

/// <summary>
/// Helper class for document type detection
/// </summary>
public static class DocumentTypeHelper
{
    private static readonly Dictionary<string, DocumentType> ExtensionMap = new(StringComparer.OrdinalIgnoreCase)
    {
        { ".docx", DocumentType.Docx },
        { ".docm", DocumentType.Docm },
        { ".xlsx", DocumentType.Xlsx },
        { ".xlsm", DocumentType.Xlsm },
        { ".pptx", DocumentType.Pptx },
        { ".pdf", DocumentType.Pdf },
        { ".csv", DocumentType.Csv },
        { ".tsv", DocumentType.Tsv }
    };

    /// <summary>
    /// Detect document type from file extension
    /// </summary>
    public static DocumentType FromExtension(string filePath)
    {
        var ext = Path.GetExtension(filePath);
        return ExtensionMap.TryGetValue(ext, out var type) ? type : DocumentType.Unknown;
    }

    /// <summary>
    /// Get all supported file extensions
    /// </summary>
    public static IReadOnlyList<string> SupportedExtensions => ExtensionMap.Keys.ToList().AsReadOnly();

    /// <summary>
    /// Check if a file extension is supported
    /// </summary>
    public static bool IsSupported(string filePath)
    {
        var ext = Path.GetExtension(filePath);
        return ExtensionMap.ContainsKey(ext);
    }
}
