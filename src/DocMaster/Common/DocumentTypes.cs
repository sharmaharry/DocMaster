namespace DocMaster.Common;

/// <summary>
/// Supported document types
/// </summary>
public enum DocumentType
{
    Unknown,
    Docx,
    Docm,
    Xlsx,
    Xlsm,
    Pptx,
    Pdf,
    Csv,
    Tsv
}

/// <summary>
/// Types of document protection
/// </summary>
public enum ProtectionType
{
    None,
    EditingRestriction,
    PasswordEncryption,
    StructureProtection,
    SheetProtection
}

/// <summary>
/// Result of a document operation
/// </summary>
public class DocumentResult
{
    public bool Success { get; set; }
    public string Message { get; set; } = string.Empty;
    public string? OutputPath { get; set; }

    public static DocumentResult Ok(string message, string? outputPath = null) =>
        new() { Success = true, Message = message, OutputPath = outputPath };

    public static DocumentResult Fail(string message) =>
        new() { Success = false, Message = message };
}

/// <summary>
/// Document metadata information
/// </summary>
public class DocumentMetadata
{
    public string FileName { get; set; } = string.Empty;
    public DocumentType DocumentType { get; set; }
    public long FileSizeBytes { get; set; }
    public string? Title { get; set; }
    public string? Author { get; set; }
    public string? Subject { get; set; }
    public string? Description { get; set; }
    public DateTime? CreatedDate { get; set; }
    public DateTime? ModifiedDate { get; set; }
    public bool IsPasswordProtected { get; set; }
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
