# DocMaster

**A comprehensive .NET 10 library for handling Office and PDF documents.**

DocMaster provides a unified, clean API for reading, creating, and manipulating Word, Excel, PowerPoint, CSV, and PDF files, and for removing editing restrictions and PDF passwords.

Created by **Heera Sharma**.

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
| Merge documents | Yes | Yes | Yes | Yes | Yes |
| Extract pages | — | By sheet | By slide | By row range | Yes |
| Read cell/sheet data | Tables | Yes | Tables | Yes | — |
| Convert formats | — | XLSX to CSV | — | CSV to XLSX | — |
| Batch operations | Protection removal | Protection removal | Protection removal | — | Protection removal |
| Directory scanning | Yes | Yes | Yes | Yes | Yes |

¹ Office files that need a password to open cannot be decrypted.  
² PDF protection removal needs the owner password.  
Find & Replace leaves Excel table header cells unchanged, and CSV/TSV files must be UTF-8 or UTF-16.  
Extraction is refused when removed content would stay in the new file, for example a chart or pivot table built on a removed sheet. It has not yet been checked against files opened in Microsoft Office.  
Reading tables from Word covers the document body (including text boxes in it), not headers or footers.  
Merging CSV files needs the same header row in every file. Merging Excel files keeps values, formulas, number formats, merged cells, column widths and hidden sheets, but not fonts, fills, borders, charts, images, tables, hyperlinks, comments or defined names of later files (the result message lists what was left out), and a sheet name that is already used gets a suffix such as `Sheet1 (2)`. It refuses later files with chart sheets, a different date system, or formulas that use tables, external links or defined names. Merging PowerPoint files needs the same slide size and does not copy speaker notes or sections. Merging is not yet checked against files saved by Microsoft Office.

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

// Remove editing restrictions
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

// Tables as rows of cell text. Merged cells keep their text in the first position
List<List<List<string>>> tables = engine.Word.ReadTables("doc.docx");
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

// Text cells only: formulas, numbers, dates and table headers are not changed
engine.Excel.FindAndReplace("in.xlsx", "out.xlsx", "old text", "new text");
engine.Excel.ExtractSheets("book.xlsx", "summary.xlsx", new[] { "Summary" });
engine.Excel.MergeDocuments(new[] { "a.xlsx", "b.xlsx" }, "all.xlsx"); // each sheet becomes a sheet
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
List<List<List<string>>> deckTables = engine.PowerPoint.ReadTables("deck.pptx");

// Slides and speaker notes
engine.PowerPoint.FindAndReplace("in.pptx", "out.pptx", "old text", "new text");
engine.PowerPoint.ExtractSlides("deck.pptx", "part.pptx", startSlide: 2, endSlide: 4);
engine.PowerPoint.MergeDocuments(new[] { "a.pptx", "b.pptx" }, "deck.pptx"); // slides keep their layouts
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
engine.Pdf.SetPassword("doc.pdf", "protected.pdf", "ownerPass", "userPass");
bool isProtected = engine.Pdf.IsProtected("protected.pdf");
engine.Pdf.RemoveProtection("protected.pdf", "unlocked.pdf", "ownerPass");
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
engine.Csv.MergeDocuments(new[] { "jan.csv", "feb.csv" }, "year.csv"); // same header in every file

// Every field, including the header. The file must be UTF-8 or UTF-16
engine.Csv.FindAndReplace("in.csv", "out.csv", "old text", "new text");
engine.Csv.ExtractRows("people.csv", "first100.csv", startRow: 1, endRow: 100);
```

Find and replace is case-sensitive, works the same way for Word, and never changes the input file: the output path must be different.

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

### 2. File Encryption
Encrypted Office files (those that ask for a password on opening) are detected, but DocMaster cannot decrypt them, even with the password.

Encrypted PDFs can be unlocked with the owner password:

```csharp
engine.RemoveProtection("protected.pdf", "unlocked.pdf", "owner_password");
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
│   │   │   ├── Interfaces.cs         # IDocumentHandler, IPasswordRemover
│   │   │   └── TextReplacer.cs       # Shared find and replace
│   │   ├── Word/
│   │   │   └── WordHandler.cs        # DOCX/DOCM operations
│   │   ├── Excel/
│   │   │   └── ExcelHandler.cs       # XLSX/XLSM operations
│   │   ├── PowerPoint/
│   │   │   └── PowerPointHandler.cs  # PPTX operations
│   │   ├── Csv/
│   │   │   └── CsvHandler.cs         # CSV/TSV operations
│   │   ├── Pdf/
│   │   │   ├── PdfHandler.cs         # PDF operations
│   │   │   └── SystemFontResolver.cs # Finds installed fonts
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
| Password Removal | Editing restrictions and PDF only | Yes |
| .NET 10 | Yes | Yes |
| File size | Lightweight | Heavy |

---

## Author

**Heera Sharma** ([@sharmaharry](https://github.com/sharmaharry))

---

## License

MIT — Use freely in commercial and personal projects. Copyright (c) 2024 Heera Sharma.
