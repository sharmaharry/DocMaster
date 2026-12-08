using DocMaster.Common;
using DocMaster.Word;
using DocMaster.Excel;
using DocMaster.PowerPoint;
using DocMaster.Pdf;

namespace DocMaster.Security;

/// <summary>
/// Information about a document's protection status
/// </summary>
public class ProtectionInfo
{
    /// <summary>Path of the inspected file.</summary>
    public string FilePath { get; set; } = string.Empty;
    /// <summary>Type of the document.</summary>
    public DocumentType DocumentType { get; set; }
    /// <summary>Whether any protection was detected.</summary>
    public bool IsProtected { get; set; }
    /// <summary>Whether the file is encrypted.</summary>
    public bool IsEncrypted { get; set; }
    /// <summary>Whether editing is restricted.</summary>
    public bool HasEditingRestrictions { get; set; }
    /// <summary>Whether the document structure is protected. Not currently set by <see cref="PasswordRemover"/>.</summary>
    public bool HasStructureProtection { get; set; }
    /// <summary>Whether the protection can be removed without a password.</summary>
    public bool CanRemoveWithoutPassword { get; set; }
    /// <summary>Human-readable descriptions of the detected protection.</summary>
    public List<string> ProtectionDetails { get; set; } = new();

    /// <summary>Returns a one-line summary of the protection status.</summary>
    public override string ToString()
    {
        if (!IsProtected) return $"[UNPROTECTED] {Path.GetFileName(FilePath)} ({DocumentType})";
        var details = IsEncrypted ? "Encrypted" : "Edit-Restricted";
        return $"[PROTECTED] {Path.GetFileName(FilePath)} ({DocumentType}) - {details}";
    }
}

/// <summary>
/// Unified service for detecting and removing document protection
/// </summary>
public class PasswordRemover
{
    private readonly WordHandler _wordHandler = new();
    private readonly ExcelHandler _excelHandler = new();
    private readonly PowerPointHandler _pptHandler = new();
    private readonly PdfHandler _pdfHandler = new();

    /// <summary>
    /// Check if a document is protected
    /// </summary>
    public bool IsProtected(string filePath)
    {
        var type = DocumentTypeHelper.FromExtension(filePath);
        return type switch
        {
            DocumentType.Docx or DocumentType.Docm => _wordHandler.IsProtected(filePath),
            DocumentType.Xlsx or DocumentType.Xlsm => _excelHandler.IsProtected(filePath),
            DocumentType.Pptx => _pptHandler.IsProtected(filePath),
            DocumentType.Pdf => _pdfHandler.IsProtected(filePath),
            DocumentType.Csv or DocumentType.Tsv => false, // CSV/TSV can't be protected
            _ => throw new NotSupportedException($"Unsupported document type: {Path.GetExtension(filePath)}")
        };
    }

    /// <summary>
    /// Get detailed protection information for a document
    /// </summary>
    public ProtectionInfo GetProtectionInfo(string filePath)
    {
        var info = new ProtectionInfo
        {
            FilePath = filePath,
            DocumentType = DocumentTypeHelper.FromExtension(filePath)
        };

        var isEncrypted = WordHandler.IsFileEncrypted(filePath);
        info.IsEncrypted = isEncrypted;

        if (isEncrypted)
        {
            info.IsProtected = true;
            info.CanRemoveWithoutPassword = false;
            info.ProtectionDetails.Add("File is encrypted (password-protected)");
            return info;
        }

        var type = info.DocumentType;
        switch (type)
        {
            case DocumentType.Docx or DocumentType.Docm:
                info.IsProtected = _wordHandler.IsProtected(filePath);
                info.HasEditingRestrictions = info.IsProtected;
                info.CanRemoveWithoutPassword = info.IsProtected;
                if (info.IsProtected)
                    info.ProtectionDetails.Add("Document has editing restrictions");
                break;

            case DocumentType.Xlsx or DocumentType.Xlsm:
                info.IsProtected = _excelHandler.IsProtected(filePath);
                info.HasEditingRestrictions = info.IsProtected;
                info.CanRemoveWithoutPassword = info.IsProtected;
                if (info.IsProtected)
                    info.ProtectionDetails.Add("Workbook has sheet/workbook protection");
                break;

            case DocumentType.Pptx:
                info.IsProtected = _pptHandler.IsProtected(filePath);
                info.HasEditingRestrictions = info.IsProtected;
                info.CanRemoveWithoutPassword = info.IsProtected;
                if (info.IsProtected)
                    info.ProtectionDetails.Add("Presentation has modification restrictions");
                break;

            case DocumentType.Pdf:
                info.IsProtected = _pdfHandler.IsProtected(filePath);
                info.HasEditingRestrictions = info.IsProtected;
                info.CanRemoveWithoutPassword = false;
                if (info.IsProtected)
                    info.ProtectionDetails.Add("PDF has password protection");
                break;
        }

        return info;
    }

    /// <summary>
    /// Remove all protection from a document
    /// </summary>
    public DocumentResult RemoveAllProtection(string inputPath, string outputPath, string? password = null)
    {
        var type = DocumentTypeHelper.FromExtension(inputPath);
        return type switch
        {
            DocumentType.Docx or DocumentType.Docm => _wordHandler.RemoveProtection(inputPath, outputPath, password),
            DocumentType.Xlsx or DocumentType.Xlsm => _excelHandler.RemoveProtection(inputPath, outputPath, password),
            DocumentType.Pptx => _pptHandler.RemoveProtection(inputPath, outputPath, password),
            DocumentType.Pdf => _pdfHandler.RemoveProtection(inputPath, outputPath, password),
            _ => DocumentResult.Fail($"Unsupported document type for protection removal: {type}")
        };
    }

    /// <summary>
    /// Remove editing restrictions only
    /// </summary>
    public DocumentResult RemoveEditingRestrictions(string inputPath, string outputPath)
    {
        var type = DocumentTypeHelper.FromExtension(inputPath);
        return type switch
        {
            DocumentType.Docx or DocumentType.Docm => _wordHandler.RemoveEditingRestrictions(inputPath, outputPath),
            DocumentType.Xlsx or DocumentType.Xlsm => _excelHandler.RemoveEditingRestrictions(inputPath, outputPath),
            DocumentType.Pptx => _pptHandler.RemoveEditingRestrictions(inputPath, outputPath),
            DocumentType.Pdf => _pdfHandler.RemoveProtection(inputPath, outputPath),
            _ => DocumentResult.Fail($"Unsupported document type: {type}")
        };
    }

    /// <summary>
    /// Remove protection from multiple files
    /// </summary>
    public List<DocumentResult> RemoveBatch(IEnumerable<(string Input, string Output)> files, string? password = null)
    {
        return files.Select(f => RemoveAllProtection(f.Input, f.Output, password)).ToList();
    }

    /// <summary>
    /// Scan a directory for protected files
    /// </summary>
    public List<ProtectionInfo> ScanDirectory(string directory, bool recursive = true)
    {
        var searchOption = recursive ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
        var extensions = DocumentTypeHelper.SupportedExtensions
            .Where(e => e != ".csv" && e != ".tsv"); // CSV/TSV can't be protected

        var results = new List<ProtectionInfo>();
        foreach (var ext in extensions)
        {
            foreach (var file in Directory.GetFiles(directory, $"*{ext}", searchOption))
            {
                try
                {
                    var info = GetProtectionInfo(file);
                    if (info.IsProtected)
                        results.Add(info);
                }
                catch
                {
                    // Skip files that can't be read
                }
            }
        }

        return results;
    }
}
