using DocMaster.Common;
using DocMaster.Word;
using DocMaster.Excel;
using DocMaster.PowerPoint;
using DocMaster.Pdf;
using DocMaster.Csv;
using DocMaster.Security;

namespace DocMaster;

/// <summary>
/// Unified API for all DocMaster document operations.
/// Auto-detects document type and delegates to the appropriate handler.
/// </summary>
public class DocMasterEngine
{
    /// <summary>Word document handler for DOCX/DOCM operations</summary>
    public WordHandler Word { get; } = new();

    /// <summary>Excel handler for XLSX/XLSM operations</summary>
    public ExcelHandler Excel { get; } = new();

    /// <summary>PowerPoint handler for PPTX operations</summary>
    public PowerPointHandler PowerPoint { get; } = new();

    /// <summary>PDF handler</summary>
    public PdfHandler Pdf { get; } = new();

    /// <summary>CSV/TSV handler</summary>
    public CsvHandler Csv { get; } = new();

    /// <summary>Unified security/protection service</summary>
    public PasswordRemover Security { get; } = new();

    /// <summary>
    /// Extract text from any supported document
    /// </summary>
    public string ExtractText(string filePath)
    {
        var type = DocumentTypeHelper.FromExtension(filePath);
        return type switch
        {
            DocumentType.Docx or DocumentType.Docm => Word.ExtractText(filePath),
            DocumentType.Xlsx or DocumentType.Xlsm => Excel.ExtractText(filePath),
            DocumentType.Pptx => PowerPoint.ExtractText(filePath),
            DocumentType.Pdf => Pdf.ExtractText(filePath),
            DocumentType.Csv or DocumentType.Tsv => Csv.ExtractText(filePath),
            _ => throw new NotSupportedException($"Unsupported file type: {Path.GetExtension(filePath)}")
        };
    }

    /// <summary>
    /// Get metadata from any supported document
    /// </summary>
    public DocumentMetadata GetMetadata(string filePath)
    {
        var type = DocumentTypeHelper.FromExtension(filePath);
        return type switch
        {
            DocumentType.Docx or DocumentType.Docm => Word.GetMetadata(filePath),
            DocumentType.Xlsx or DocumentType.Xlsm => Excel.GetMetadata(filePath),
            DocumentType.Pptx => PowerPoint.GetMetadata(filePath),
            DocumentType.Pdf => Pdf.GetMetadata(filePath),
            DocumentType.Csv or DocumentType.Tsv => Csv.GetMetadata(filePath),
            _ => throw new NotSupportedException($"Unsupported file type: {Path.GetExtension(filePath)}")
        };
    }

    /// <summary>
    /// Check if a document is protected
    /// </summary>
    public bool IsProtected(string filePath) => Security.IsProtected(filePath);

    /// <summary>
    /// Get detailed protection information
    /// </summary>
    public ProtectionInfo GetProtectionInfo(string filePath) => Security.GetProtectionInfo(filePath);

    /// <summary>
    /// Remove all protection from a document
    /// </summary>
    public DocumentResult RemoveProtection(string inputPath, string outputPath, string? password = null)
        => Security.RemoveAllProtection(inputPath, outputPath, password);

    /// <summary>
    /// Remove editing restrictions without needing the password
    /// </summary>
    public DocumentResult RemoveEditingRestrictions(string inputPath, string outputPath)
        => Security.RemoveEditingRestrictions(inputPath, outputPath);

    /// <summary>
    /// Create an empty document based on the file extension
    /// </summary>
    public DocumentResult CreateEmpty(string outputPath)
    {
        var type = DocumentTypeHelper.FromExtension(outputPath);
        return type switch
        {
            DocumentType.Docx or DocumentType.Docm => Word.CreateEmpty(outputPath),
            DocumentType.Xlsx or DocumentType.Xlsm => Excel.CreateEmpty(outputPath),
            DocumentType.Pptx => PowerPoint.CreateEmpty(outputPath),
            DocumentType.Pdf => Pdf.CreateEmpty(outputPath),
            DocumentType.Csv or DocumentType.Tsv => Csv.CreateEmpty(outputPath),
            _ => DocumentResult.Fail($"Unsupported file type: {Path.GetExtension(outputPath)}")
        };
    }

    // --- Batch Operations ---

    /// <summary>
    /// Remove protection from multiple files
    /// </summary>
    public List<DocumentResult> RemoveProtectionBatch(IEnumerable<(string Input, string Output)> files, string? password = null)
        => Security.RemoveBatch(files, password);

    /// <summary>
    /// Scan a directory for protected files
    /// </summary>
    public List<ProtectionInfo> ScanForProtectedFiles(string directory, bool recursive = true)
        => Security.ScanDirectory(directory, recursive);

    /// <summary>
    /// Extract text from all supported files in a directory
    /// </summary>
    public Dictionary<string, string> ExtractTextFromDirectory(string directory, bool recursive = true)
    {
        var searchOption = recursive ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
        var results = new Dictionary<string, string>();

        foreach (var ext in DocumentTypeHelper.SupportedExtensions)
        {
            foreach (var file in Directory.GetFiles(directory, $"*{ext}", searchOption))
            {
                try
                {
                    results[file] = ExtractText(file);
                }
                catch (Exception ex)
                {
                    results[file] = $"[Error: {ex.Message}]";
                }
            }
        }

        return results;
    }

    // --- Conversion ---

    /// <summary>
    /// Convert a CSV file to Excel format
    /// </summary>
    public DocumentResult ConvertCsvToExcel(string csvPath, string xlsxPath)
        => Csv.ConvertToExcel(csvPath, xlsxPath);

    /// <summary>
    /// Convert an Excel sheet to CSV format
    /// </summary>
    public DocumentResult ConvertExcelToCsv(string xlsxPath, string csvPath, string? sheetName = null)
    {
        try
        {
            sheetName ??= Excel.GetSheetNames(xlsxPath).FirstOrDefault()
                ?? throw new InvalidOperationException("No sheets found.");

            var data = Excel.ReadSheet(xlsxPath, sheetName);
            return Csv.CreateFromGrid(csvPath, data);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Conversion failed: {ex.Message}");
        }
    }

    // --- Static Helpers ---

    /// <summary>
    /// Get all supported file extensions
    /// </summary>
    public static IReadOnlyList<string> SupportedExtensions => DocumentTypeHelper.SupportedExtensions;

    /// <summary>
    /// Check if a file type is supported
    /// </summary>
    public static bool IsSupported(string filePath) => DocumentTypeHelper.IsSupported(filePath);
}
