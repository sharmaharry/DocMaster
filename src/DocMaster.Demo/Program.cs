using DocMaster;
using DocMaster.Word;

var engine = new DocMasterEngine();
var outputDir = Path.Combine(Directory.GetCurrentDirectory(), "demo-output");
Directory.CreateDirectory(outputDir);

Console.WriteLine("=== DocMaster Demo ===\n");

// --- Word Document Demo ---
Console.WriteLine("--- Word Document ---");
var wordPath = Path.Combine(outputDir, "sample.docx");
engine.Word.CreateWithContent(wordPath, "Hello from DocMaster!\nThis is a sample document.\nIt supports multiple paragraphs.", new WordDocumentOptions
{
    Title = "DocMaster Sample",
    Author = "DocMaster Demo",
    FontName = "Arial",
    FontSize = 12
});
Console.WriteLine($"Created: {wordPath}");

var wordMeta = engine.GetMetadata(wordPath);
Console.WriteLine($"Title: {wordMeta.Title}, Author: {wordMeta.Author}");

var wordText = engine.ExtractText(wordPath);
Console.WriteLine($"Extracted {wordText.Split('\n').Length} lines of text");

var wordCount = engine.Word.GetWordCount(wordPath);
Console.WriteLine($"Word count: {wordCount}");

// Find and Replace
var replacedPath = Path.Combine(outputDir, "replaced.docx");
engine.Word.FindAndReplace(wordPath, replacedPath, "DocMaster", "DocMaster Pro");
Console.WriteLine("Find & Replace completed");

// Merge
var doc2Path = Path.Combine(outputDir, "sample2.docx");
engine.Word.CreateWithContent(doc2Path, "This is a second document for merging.");
var mergedPath = Path.Combine(outputDir, "merged.docx");
engine.Word.MergeDocuments(new[] { wordPath, doc2Path }, mergedPath);
Console.WriteLine($"Merged 2 documents into: merged.docx\n");

// --- Excel Demo ---
Console.WriteLine("--- Excel Workbook ---");
var xlsxPath = Path.Combine(outputDir, "sample.xlsx");
var data = new List<List<string>>
{
    new() { "Name", "Department", "Score" },
    new() { "Alice", "Engineering", "95" },
    new() { "Bob", "Marketing", "87" },
    new() { "Charlie", "Sales", "92" }
};
engine.Excel.CreateFromData(xlsxPath, data, "Employees");
Console.WriteLine($"Created: {xlsxPath}");

var sheets = engine.Excel.GetSheetNames(xlsxPath);
Console.WriteLine($"Sheets: {string.Join(", ", sheets)}");

var cellValue = engine.Excel.GetCellValue(xlsxPath, "Employees", "C2");
Console.WriteLine($"Cell C2: {cellValue}");

var grid = engine.Excel.ReadSheet(xlsxPath, "Employees");
Console.WriteLine($"Read {grid.Count} rows from sheet\n");

// --- PowerPoint Demo ---
Console.WriteLine("--- PowerPoint Presentation ---");
var pptxPath = Path.Combine(outputDir, "sample.pptx");
var slides = new List<(string Title, string Content)>
{
    ("Welcome to DocMaster", "A powerful .NET document library"),
    ("Features", "DOCX, XLSX, PPTX, CSV support\nPassword removal\nText extraction"),
    ("Get Started", "Install via NuGet:\ndotnet add package DocMaster")
};
engine.PowerPoint.CreateWithSlides(pptxPath, slides);
Console.WriteLine($"Created: {pptxPath}");

var slideCount = engine.PowerPoint.GetSlideCount(pptxPath);
Console.WriteLine($"Slide count: {slideCount}");

var slideText = engine.PowerPoint.GetSlideText(pptxPath, 1);
Console.WriteLine($"Slide 1 text: {slideText}\n");

// --- CSV Demo ---
Console.WriteLine("--- CSV Operations ---");
var csvPath = Path.Combine(outputDir, "sample.csv");
var records = new List<Dictionary<string, string>>
{
    new() { { "Name", "Alice" }, { "Age", "30" }, { "City", "London" } },
    new() { { "Name", "Bob" }, { "Age", "25" }, { "City", "Paris" } },
    new() { { "Name", "Charlie" }, { "Age", "35" }, { "City", "Berlin" } }
};
engine.Csv.CreateFromRecords(csvPath, records);
Console.WriteLine($"Created: {csvPath}");

var headers = engine.Csv.GetHeaders(csvPath);
Console.WriteLine($"Headers: {string.Join(", ", headers)}");

var rowCount = engine.Csv.GetRowCount(csvPath);
Console.WriteLine($"Row count: {rowCount}");

// Filter
var filtered = engine.Csv.FilterRecords(csvPath, "Age", v => int.Parse(v) > 28);
Console.WriteLine($"Records with Age > 28: {filtered.Count}");

// Sort
var sorted = engine.Csv.SortRecords(csvPath, "Name");
Console.WriteLine($"Sorted by Name: {string.Join(", ", sorted.Select(r => r["Name"]))}");

// Convert CSV to Excel
var csvToXlsx = Path.Combine(outputDir, "from-csv.xlsx");
engine.ConvertCsvToExcel(csvPath, csvToXlsx);
Console.WriteLine($"Converted CSV to Excel: from-csv.xlsx");

// Convert delimiter
var tsvPath = Path.Combine(outputDir, "sample.tsv");
engine.Csv.ConvertDelimiter(csvPath, tsvPath, ",", "\t");
Console.WriteLine($"Converted CSV to TSV: sample.tsv\n");

// --- PDF Demo ---
Console.WriteLine("--- PDF Document ---");
var pdfPath = Path.Combine(outputDir, "sample.pdf");
engine.Pdf.CreateWithContent(pdfPath, "Hello from DocMaster PDF!\nThis is a sample PDF document.\nIt supports text content creation.", new DocMaster.Pdf.PdfHandler.PdfDocumentOptions
{
    Title = "DocMaster PDF Sample",
    Author = "DocMaster Demo",
    FontName = "Helvetica",
    FontSize = 14
});
Console.WriteLine($"Created: {pdfPath}");

var pdfMeta = engine.GetMetadata(pdfPath);
Console.WriteLine($"Title: {pdfMeta.Title}, Author: {pdfMeta.Author}");

var pageCount = engine.Pdf.GetPageCount(pdfPath);
Console.WriteLine($"Page count: {pageCount}");

// Merge PDFs
var pdf2Path = Path.Combine(outputDir, "sample2.pdf");
engine.Pdf.CreateWithContent(pdf2Path, "Second PDF for merging.");
var mergedPdfPath = Path.Combine(outputDir, "merged.pdf");
engine.Pdf.MergeDocuments(new[] { pdfPath, pdf2Path }, mergedPdfPath);
Console.WriteLine($"Merged 2 PDFs into: merged.pdf");

// Extract pages
var extractedPdfPath = Path.Combine(outputDir, "extracted.pdf");
engine.Pdf.ExtractPages(mergedPdfPath, extractedPdfPath, 1, 1);
Console.WriteLine($"Extracted page 1 into: extracted.pdf\n");

// --- Security Demo ---
Console.WriteLine("--- Security Scanner ---");
Console.WriteLine($"Word protected: {engine.IsProtected(wordPath)}");
Console.WriteLine($"Excel protected: {engine.IsProtected(xlsxPath)}");
Console.WriteLine($"PowerPoint protected: {engine.IsProtected(pptxPath)}");
Console.WriteLine($"PDF protected: {engine.IsProtected(pdfPath)}");

var protInfo = engine.GetProtectionInfo(wordPath);
Console.WriteLine($"Protection info: {protInfo}");

var protectedFiles = engine.ScanForProtectedFiles(outputDir);
Console.WriteLine($"Protected files found: {protectedFiles.Count}");

Console.WriteLine("\n=== Supported Extensions ===");
Console.WriteLine(string.Join(", ", DocMasterEngine.SupportedExtensions));

Console.WriteLine("\nDemo completed successfully!");
