namespace DocMaster.Common;

/// <summary>
/// Interface for document handlers that can read and extract content
/// </summary>
public interface IDocumentHandler
{
    /// <summary>
    /// Document types this handler supports
    /// </summary>
    IReadOnlyList<DocumentType> SupportedTypes { get; }

    /// <summary>
    /// Check if this handler can process the given file
    /// </summary>
    bool CanHandle(string filePath);

    /// <summary>
    /// Get metadata from a document
    /// </summary>
    DocumentMetadata GetMetadata(string filePath);

    /// <summary>
    /// Extract all text content from a document
    /// </summary>
    string ExtractText(string filePath);
}

/// <summary>
/// Interface for password and protection removal
/// </summary>
public interface IPasswordRemover
{
    /// <summary>
    /// Check if a document has any protection
    /// </summary>
    bool IsProtected(string filePath);

    /// <summary>
    /// Remove full encryption/password protection (may require password)
    /// </summary>
    DocumentResult RemoveProtection(string inputPath, string outputPath, string? password = null);

    /// <summary>
    /// Remove editing restrictions without needing the password
    /// </summary>
    DocumentResult RemoveEditingRestrictions(string inputPath, string outputPath);
}

/// <summary>
/// Interface for creating new documents
/// </summary>
public interface IDocumentCreator
{
    /// <summary>
    /// Create an empty document
    /// </summary>
    DocumentResult CreateEmpty(string outputPath);
}
