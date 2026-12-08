# DocMaster

**A comprehensive .NET 10 library for handling Office and PDF documents —.**

DocMaster provides a unified, clean API for reading, creating, manipulating, and removing passwords from Word, Excel, PowerPoint, CSV, and PDF files.

---

## Features

| Feature | DOCX/DOCM | XLSX/XLSM | PPTX | CSV/TSV | PDF |
|---|:---:|:---:|:---:|:---:|:---:|
| Create documents | Yes | Yes | Yes | Yes | Yes |
| Extract text | Yes | Yes | Yes | Yes | Yes |
| Read metadata | Yes | Yes | Yes | Yes | Yes |
| Remove passwords | Edit restrictions only¹ | Edit restrictions only¹ | Edit restrictions only¹ | N/A | Yes² |
| Remove edit restrictions | Yes | Yes | Yes | N/A | N/A |
| Find & Replace | Yes | Yes | Yes | Yes | — |
| Merge documents | Yes | — | — | — | Yes |
| Extract pages | — | — | — | — | Yes |
| Read cell/sheet data | — | Yes | — | Yes | — |
| Convert formats | — | XLSX to CSV | — | CSV to XLSX | — |
| Batch operations | Protection removal | Protection removal | Protection removal | — | Protection removal |
| Directory scanning | Yes | Yes | Yes | Yes | Yes |

¹ Office files that need a password to open cannot be decrypted.  
² PDF protection removal needs the owner password.  
Find \& Replace leaves Excel table header cells unchanged, and CSV/TSV files must be UTF-8 or UTF-16.

---

## Quick Start

```csharp
using DocMaster;

var engine = new DocMasterEngine();

// Extract text from any supported document
string text = engine.ExtractText("report.docx");

// Get metadata
var meta = engine.GetMetadata("spreadsheet.xlsx");
Console.WriteLine($"Author: {meta.Author}, Protected: {meta.IsPasswordProtected}");

// Remove password/protection from any document
var result = engine.RemoveProtection("locked.xlsx", "unlocked.xlsx");
Console.WriteLine(result.Message);

// Work with PDFs
engine.Pdf.CreateWithContent("output.pdf", "Hello from DocMaster!");
engine.Pdf.MergeDocuments(new[] { "doc1.pdf", "doc2.pdf" }, "merged.pdf");
```

---

## API Reference

### DocMasterEngine (Main Entry Point)

The `DocMasterEngine` class is the unified API that auto-detects document types:

```csharp
var engine = new DocMasterEngine();

// These work on ANY supported file type:
engine.ExtractText(filePath);
engine.GetMetadata(filePath);
engine.IsProtected(filePath);
engine.GetProtectionInfo(filePath);
engine.RemoveProtection(inputPath, outputPath, password?);
engine.RemoveEditingRestrictions(inputPath, outputPath);
engine.CreateEmpty(outputPath);      // creates based on extension

// Batch operations:
engine.RemoveProtectionBatch(files);
engine.ScanForProtectedFiles(directory, recursive);
engine.ExtractTextFromDirectory(directory, recursive);

// Conversions:
engine.ConvertCsvToExcel(csvPath, xlsxPath);
engine.ConvertExcelToCsv(xlsxPath, csvPath);
```

### Specialized Handlers

Access format-specific features via `engine.Word`, `engine.Excel`, `engine.PowerPoint`, `engine.Csv`, `engine.Pdf`:

#### Word (DOCX/DOCM)

```csharp
engine.Word.CreateWithContent("doc.docx", "Hello World", new WordDocumentOptions
{
    Title = "My Document",
    Author = "John Doe",
    FontName = "Arial",
    FontSize = 12
});

engine.Word.FindAndReplace("in.docx", "out.docx", "old text", "new text");
engine.Word.MergeDocuments(new[] { "doc1.docx", "doc2.docx" }, "merged.docx");

List<string> paragraphs = engine.Word.GetParagraphs("doc.docx");
int words = engine.Word.GetWordCount("doc.docx");
```

#### Excel (XLSX/XLSM)

```csharp
var data = new List<List<string>> {
    new() { "Name", "Score" },
    new() { "Alice", "95" },
    new() { "Bob", "87" }
};
engine.Excel.CreateFromData("scores.xlsx", data, "Results");

List<List<string>> grid = engine.Excel.ReadSheet("file.xlsx", "Sheet1");
string val = engine.Excel.GetCellValue("file.xlsx", "Sheet1", "B2");
List<string> sheets = engine.Excel.GetSheetNames("file.xlsx");
```

#### PowerPoint (PPTX)

```csharp
var slides = new List<(string Title, string Content)> {
    ("Welcome", "Introduction to our product"),
    ("Features", "Fast, reliable, open-source")
};
engine.PowerPoint.CreateWithSlides("deck.pptx", slides);

int count = engine.PowerPoint.GetSlideCount("deck.pptx");
string slideText = engine.PowerPoint.GetSlideText("deck.pptx", 1);
```

#### PDF

```csharp
// Create PDFs
engine.Pdf.CreateEmpty("blank.pdf");
engine.Pdf.CreateWithContent("doc.pdf", "Hello World", new PdfHandler.PdfDocumentOptions
{
    Title = "My PDF",
    Author = "John Doe",
    FontSize = 14
});

// Read PDF info
int pages = engine.Pdf.GetPageCount("doc.pdf");
string text = engine.Pdf.ExtractText("doc.pdf");
string pageText = engine.Pdf.GetPageText("doc.pdf", 1);

// Merge and split
engine.Pdf.MergeDocuments(new[] { "p1.pdf", "p2.pdf" }, "merged.pdf");
engine.Pdf.ExtractPages("big.pdf", "section.pdf", startPage: 2, endPage: 5);

// Password protection
engine.Pdf.SetPassword("doc.pdf", "protected.pdf", "userPass", "ownerPass");
bool isProtected = engine.Pdf.IsProtected("doc.pdf");
engine.Pdf.RemoveProtection("protected.pdf", "unlocked.pdf", "userPass");
```

#### CSV/TSV

```csharp
var records = new List<Dictionary<string, string>> {
    new() { { "Name", "Alice" }, { "Age", "30" } },
    new() { { "Name", "Bob" }, { "Age", "25" } }
};
engine.Csv.CreateFromRecords("people.csv", records);

var data = engine.Csv.ReadAsRecords("people.csv");
var grid = engine.Csv.ReadAsGrid("people.csv");
var filtered = engine.Csv.FilterRecords("file.csv", "Age", v => int.Parse(v) > 25);

string delimiter = engine.Csv.DetectDelimiter("unknown.csv");
engine.Csv.ConvertDelimiter("file.csv", "file.tsv", ",", "\t");
```

---

## Password and Protection Removal

DocMaster handles two types of protection:

### 1. Editing Restrictions (No Password Required)
These are restrictions that prevent editing but don't encrypt the file:
- Word: Document protection, write protection, track-changes lock
- Excel: Workbook protection, sheet protection, file sharing locks
- PowerPoint: Modification verifier, mark-as-final

```csharp
engine.RemoveEditingRestrictions("restricted.docx", "unrestricted.docx");
```

### 2. File Encryption (Password Required)
When a file is fully encrypted (opens with a password dialog), the original password is needed:

```csharp
engine.RemoveProtection("encrypted.xlsx", "decrypted.xlsx", "the_password");
```

### Detection and Scanning

```csharp
var info = engine.GetProtectionInfo("document.docx");
Console.WriteLine(info.IsEncrypted);
Console.WriteLine(info.HasEditingRestrictions);
Console.WriteLine(info.CanRemoveWithoutPassword);

var protectedFiles = engine.ScanForProtectedFiles(@"C:\Documents", recursive: true);
```

---

## Dependencies

- **DocumentFormat.OpenXml 3.5.1** — Microsoft's OpenXML SDK for Office file manipulation
- **CsvHelper 31.0.2** — Robust CSV parsing library
- **PDFsharp 6.2.4** — PDF creation, manipulation, and text extraction

---

## Project Structure

```
DocMaster/
├── DocMaster.sln
├── src/
│   ├── DocMaster/                    # Main library
│   │   ├── DocMasterEngine.cs        # Unified API facade
│   │   ├── Common/
│   │   │   ├── DocumentTypes.cs      # Enums, types, metadata
│   │   │   └── Interfaces.cs         # IDocumentHandler, IPasswordRemover
│   │   ├── Word/
│   │   │   └── WordHandler.cs        # DOCX/DOCM operations
│   │   ├── Excel/
│   │   │   └── ExcelHandler.cs       # XLSX/XLSM operations
│   │   ├── PowerPoint/
│   │   │   └── PowerPointHandler.cs  # PPTX operations
│   │   ├── Csv/
│   │   │   └── CsvHandler.cs         # CSV/TSV operations
│   │   ├── Pdf/
│   │   │   └── PdfHandler.cs         # PDF operations
│   │   └── Security/
│   │       └── PasswordRemover.cs    # Unified protection removal
│   └── DocMaster.Demo/               # Demo console app
│       └── Program.cs
└── tests/
    └── DocMaster.Tests/              # Unit tests (xUnit)
        ├── WordHandlerTests.cs
        ├── ExcelHandlerTests.cs
        ├── PowerPointHandlerTests.cs
        ├── PdfHandlerTests.cs
        ├── CsvHandlerTests.cs
        ├── DocMasterEngineTests.cs
        ├── DocumentTypeHelperTests.cs
        └── PasswordRemoverTests.cs
```

---

## Building and Running

```bash
# Restore packages
dotnet restore

# Build the library
dotnet build

# Run the demo
dotnet run --project src/DocMaster.Demo

# Run all tests
dotnet test

# Create NuGet package
dotnet pack src/DocMaster -c Release
```

---

## How It Compares to Spire.Office

| Aspect | DocMaster | Spire.Office |
|---|---|---|
| License | Open source (MIT) | Commercial |
| Dependencies | OpenXML SDK + CsvHelper + PDFsharp | Proprietary |
| DOCX/DOCM | Yes | Yes |
| XLSX/XLSM | Yes | Yes |
| PPTX | Yes | Yes |
| CSV | Yes | Yes |
| PDF | Yes | Yes |
| Password Removal | Yes | Yes |
| .NET 10 | Yes | Yes |
| File size | Lightweight | Heavy |

---

## License

MIT — Use freely in commercial and personal projects.
