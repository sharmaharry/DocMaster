using System.IO.Packaging;
using System.Text;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocMaster.Common;

namespace DocMaster.Excel;

/// <summary>
/// Handler for XLSX and XLSM documents
/// </summary>
public class ExcelHandler : IDocumentHandler, IPasswordRemover, IDocumentCreator
{
    /// <inheritdoc />
    public IReadOnlyList<DocumentType> SupportedTypes =>
        new[] { DocumentType.Xlsx, DocumentType.Xlsm }.ToList().AsReadOnly();

    /// <inheritdoc />
    public bool CanHandle(string filePath)
    {
        var ext = Path.GetExtension(filePath).ToLowerInvariant();
        return ext == ".xlsx" || ext == ".xlsm";
    }

    /// <summary>
    /// Get metadata from an Excel workbook
    /// </summary>
    public DocumentMetadata GetMetadata(string filePath)
    {
        var metadata = new DocumentMetadata
        {
            FileName = Path.GetFileName(filePath),
            DocumentType = DocumentTypeHelper.FromExtension(filePath),
            FileSizeBytes = new FileInfo(filePath).Length
        };

        if (Word.WordHandler.IsFileEncrypted(filePath))
        {
            metadata.IsPasswordProtected = true;
            return metadata;
        }

        try
        {
            using var doc = SpreadsheetDocument.Open(filePath, false);
            var props = doc.PackageProperties;
            metadata.Title = props.Title;
            metadata.Author = props.Creator;
            metadata.Subject = props.Subject;
            metadata.Description = props.Description;
            metadata.CreatedDate = props.Created;
            metadata.ModifiedDate = props.Modified;
            metadata.IsPasswordProtected = IsProtected(filePath);
        }
        catch
        {
            metadata.IsPasswordProtected = true;
        }

        return metadata;
    }

    /// <summary>
    /// Extract all text from all sheets
    /// </summary>
    public string ExtractText(string filePath)
    {
        if (Word.WordHandler.IsFileEncrypted(filePath))
            throw new InvalidOperationException("File is encrypted.");

        var sb = new StringBuilder();
        using var doc = SpreadsheetDocument.Open(filePath, false);
        var workbookPart = doc.WorkbookPart;
        if (workbookPart == null) return string.Empty;

        var sharedStrings = workbookPart.SharedStringTablePart?.SharedStringTable;

        foreach (var sheetPart in workbookPart.WorksheetParts)
        {
            var sheet = sheetPart.Worksheet!;
            var sheetData = sheet.GetFirstChild<SheetData>();
            if (sheetData == null) continue;

            foreach (var row in sheetData.Elements<Row>())
            {
                var cells = new List<string>();
                foreach (var cell in row.Elements<Cell>())
                {
                    cells.Add(GetCellValueInternal(cell, sharedStrings));
                }
                sb.AppendLine(string.Join("\t", cells));
            }
            sb.AppendLine();
        }

        return sb.ToString().Trim();
    }

    /// <summary>
    /// Get all sheet names
    /// </summary>
    public List<string> GetSheetNames(string filePath)
    {
        using var doc = SpreadsheetDocument.Open(filePath, false);
        return doc.WorkbookPart?.Workbook?.Sheets?
            .Elements<Sheet>()
            .Select(s => s.Name?.Value ?? "")
            .Where(n => !string.IsNullOrEmpty(n))
            .ToList() ?? new List<string>();
    }

    /// <summary>
    /// Read a specific sheet as a 2D grid
    /// </summary>
    public List<List<string>> ReadSheet(string filePath, string sheetName)
    {
        using var doc = SpreadsheetDocument.Open(filePath, false);
        var workbookPart = doc.WorkbookPart!;
        var sharedStrings = workbookPart.SharedStringTablePart?.SharedStringTable;

        var sheet = workbookPart.Workbook!.Sheets!
            .Elements<Sheet>()
            .FirstOrDefault(s => s.Name?.Value == sheetName);

        if (sheet?.Id?.Value == null)
            throw new ArgumentException($"Sheet '{sheetName}' not found.");

        var worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id.Value);
        var sheetData = worksheetPart.Worksheet!.GetFirstChild<SheetData>();

        var result = new List<List<string>>();
        if (sheetData == null) return result;

        foreach (var row in sheetData.Elements<Row>())
        {
            var rowData = new List<string>();
            foreach (var cell in row.Elements<Cell>())
            {
                rowData.Add(GetCellValueInternal(cell, sharedStrings));
            }
            result.Add(rowData);
        }

        return result;
    }

    /// <summary>
    /// Read a sheet by index (0-based)
    /// </summary>
    public List<List<string>> ReadSheet(string filePath, int sheetIndex)
    {
        var names = GetSheetNames(filePath);
        if (sheetIndex < 0 || sheetIndex >= names.Count)
            throw new ArgumentOutOfRangeException(nameof(sheetIndex));
        return ReadSheet(filePath, names[sheetIndex]);
    }

    /// <summary>
    /// Get a specific cell value (e.g., "B2")
    /// </summary>
    public string GetCellValue(string filePath, string sheetName, string cellReference)
    {
        using var doc = SpreadsheetDocument.Open(filePath, false);
        var workbookPart = doc.WorkbookPart!;
        var sharedStrings = workbookPart.SharedStringTablePart?.SharedStringTable;

        var sheet = workbookPart.Workbook!.Sheets!
            .Elements<Sheet>()
            .FirstOrDefault(s => s.Name?.Value == sheetName);

        if (sheet?.Id?.Value == null) return string.Empty;

        var worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id.Value);
        var sheetData = worksheetPart.Worksheet!.GetFirstChild<SheetData>();

        var cell = sheetData?.Descendants<Cell>()
            .FirstOrDefault(c => c.CellReference?.Value == cellReference);

        return cell != null ? GetCellValueInternal(cell, sharedStrings) : string.Empty;
    }

    /// <summary>
    /// Create an empty Excel workbook
    /// </summary>
    public DocumentResult CreateEmpty(string outputPath)
    {
        try
        {
            using var doc = SpreadsheetDocument.Create(outputPath, SpreadsheetDocumentType.Workbook);
            var workbookPart = doc.AddWorkbookPart();
            workbookPart.Workbook = new Workbook();

            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            worksheetPart.Worksheet = new Worksheet(new SheetData());

            var sheets = workbookPart.Workbook.AppendChild(new Sheets());
            sheets.Append(new Sheet
            {
                Id = workbookPart.GetIdOfPart(worksheetPart),
                SheetId = 1,
                Name = "Sheet1"
            });

            workbookPart.Workbook.Save();
            return DocumentResult.Ok("Empty Excel workbook created.", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to create workbook: {ex.Message}");
        }
    }

    /// <summary>
    /// Create an Excel workbook from a 2D data grid
    /// </summary>
    public DocumentResult CreateFromData(string outputPath, List<List<string>> data, string sheetName = "Sheet1")
    {
        try
        {
            using var doc = SpreadsheetDocument.Create(outputPath, SpreadsheetDocumentType.Workbook);
            var workbookPart = doc.AddWorkbookPart();
            workbookPart.Workbook = new Workbook();

            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            var sheetData = new SheetData();

            uint rowIndex = 1;
            foreach (var rowData in data)
            {
                var row = new Row { RowIndex = rowIndex };
                int colIndex = 0;
                foreach (var cellValue in rowData)
                {
                    var cellRef = GetColumnReference(colIndex) + rowIndex;
                    var cell = new Cell
                    {
                        CellReference = cellRef,
                        DataType = CellValues.String,
                        CellValue = new CellValue(cellValue ?? "")
                    };
                    row.Append(cell);
                    colIndex++;
                }
                sheetData.Append(row);
                rowIndex++;
            }

            worksheetPart.Worksheet = new Worksheet(sheetData);

            var sheets = workbookPart.Workbook.AppendChild(new Sheets());
            sheets.Append(new Sheet
            {
                Id = workbookPart.GetIdOfPart(worksheetPart),
                SheetId = 1,
                Name = sheetName
            });

            workbookPart.Workbook.Save();
            return DocumentResult.Ok($"Excel workbook created with {data.Count} rows.", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to create workbook: {ex.Message}");
        }
    }

    /// <summary>
    /// Replace text in text cells. Formulas, numbers, dates and table header cells are not changed.
    /// </summary>
    public DocumentResult FindAndReplace(string inputPath, string outputPath, string find, string replace)
    {
        var invalid = TextReplacer.Validate(inputPath, outputPath, find);
        if (invalid != null) return invalid;
        if (Word.WordHandler.IsFileEncrypted(inputPath)) return DocumentResult.Fail("File is encrypted.");

        try
        {
            File.Copy(inputPath, outputPath, true);
            using var doc = SpreadsheetDocument.Open(outputPath, true);
            var workbookPart = doc.WorkbookPart;
            if (workbookPart == null) return DocumentResult.Fail("Workbook not found.");

            // Shared strings are edited once each; remember the matches to count them per cell
            var table = workbookPart.SharedStringTablePart?.SharedStringTable;
            var headerCells = workbookPart.WorksheetParts.SelectMany(TableHeaderCells).ToHashSet();
            var originals = table?.Elements<SharedStringItem>()
                .Select(item => (SharedStringItem)item.CloneNode(true))
                .ToList() ?? new List<SharedStringItem>();
            var sharedCounts = table?.Elements<SharedStringItem>()
                .Select(item => ReplaceInStringItem(item, find, replace))
                .ToList() ?? new List<int>();
            var skipped = 0;

            var count = 0;
            var hasFormulas = false;
            foreach (var sheetPart in workbookPart.WorksheetParts)
            {
                foreach (var cell in sheetPart.Worksheet!.Descendants<Cell>())
                {
                    if (cell.CellFormula != null)
                    {
                        hasFormulas = true;
                        continue;
                    }

                    var type = cell.DataType?.Value;
                    if (headerCells.Contains(cell))
                    {
                        if (type == CellValues.SharedString)
                        {
                            if (int.TryParse(cell.CellValue?.Text, out var shared)
                                && shared < sharedCounts.Count && sharedCounts[shared] > 0)
                            {
                                // Point the header at an unchanged copy of its text
                                table!.AppendChild(originals[shared].CloneNode(true));
                                cell.CellValue = new CellValue(
                                    (table.Elements<SharedStringItem>().Count() - 1).ToString());
                                skipped++;
                            }
                        }
                        else if (cell.InnerText.Contains(find, StringComparison.Ordinal))
                        {
                            skipped++;
                        }
                    }
                    else if (type == CellValues.SharedString)
                    {
                        if (int.TryParse(cell.CellValue?.Text, out var index) && index < sharedCounts.Count)
                            count += sharedCounts[index];
                    }
                    else if (type == CellValues.InlineString && cell.InlineString != null)
                    {
                        count += ReplaceInStringItem(cell.InlineString, find, replace);
                    }
                    else if (type == CellValues.String && cell.CellValue != null)
                    {
                        count += TextReplacer.Replace(new OpenXmlLeafTextElement[] { cell.CellValue }, find, replace);
                    }
                }

                sheetPart.Worksheet.Save();
            }

            if (table?.UniqueCount != null)
                table.UniqueCount = (uint)table.Elements<SharedStringItem>().Count();
            table?.Save();

            if (count > 0 && hasFormulas)
            {
                var workbook = workbookPart.Workbook!;
                workbook.CalculationProperties ??= new CalculationProperties();
                workbook.CalculationProperties.FullCalculationOnLoad = true;
                workbook.Save();
            }

            var result = TextReplacer.Success(count, find, outputPath);
            if (skipped > 0)
                result.Message += $" Skipped {skipped} table header cell(s).";
            return result;
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Find and replace failed: {ex.Message}");
        }
    }

    private static IEnumerable<Cell> TableHeaderCells(WorksheetPart sheetPart)
    {
        foreach (var tablePart in sheetPart.TableDefinitionParts)
        {
            var definition = tablePart.Table;
            var headerRows = definition?.HeaderRowCount?.Value ?? 1;
            if (definition?.Reference?.Value is not { } range || headerRows == 0) continue;

            var corners = range.Split(':');
            var (firstColumn, firstRow) = ParseCellReference(corners[0]);
            var (lastColumn, _) = ParseCellReference(corners[^1]);

            foreach (var cell in sheetPart.Worksheet!.Descendants<Cell>())
            {
                if (cell.CellReference?.Value is not { } reference) continue;
                var (column, row) = ParseCellReference(reference);
                if (column >= firstColumn && column <= lastColumn && row >= firstRow && row < firstRow + headerRows)
                    yield return cell;
            }
        }
    }

    private static (int Column, uint Row) ParseCellReference(string reference)
    {
        var letters = reference.TakeWhile(char.IsLetter).ToList();
        var column = letters.Aggregate(0, (total, c) => total * 26 + (char.ToUpperInvariant(c) - 'A' + 1));
        return (column, uint.Parse(reference[letters.Count..]));
    }

    private static int ReplaceInStringItem(OpenXmlElement item, string find, string replace)
    {
        // Phonetic guides also contain text elements, so take only plain text and runs
        var segments = item.Elements()
            .SelectMany(e => e switch
            {
                Text text => new[] { text },
                Run run => run.Elements<Text>(),
                _ => Enumerable.Empty<Text>()
            })
            .Cast<OpenXmlLeafTextElement>()
            .ToList();
        return TextReplacer.Replace(segments, find, replace);
    }

    /// <summary>
    /// Check if the workbook has any protection
    /// </summary>
    public bool IsProtected(string filePath)
    {
        if (Word.WordHandler.IsFileEncrypted(filePath)) return true;
        try
        {
            using var doc = SpreadsheetDocument.Open(filePath, false);
            var workbook = doc.WorkbookPart?.Workbook;
            if (workbook == null) return false;

            // Check workbook protection
            var wbProtection = workbook.GetFirstChild<WorkbookProtection>();
            if (wbProtection != null) return true;

            // Check file sharing
            var fileSharing = workbook.GetFirstChild<FileSharing>();
            if (fileSharing != null) return true;

            // Check sheet protection
            foreach (var wsPart in doc.WorkbookPart!.WorksheetParts)
            {
                var sheetProtection = wsPart.Worksheet!.GetFirstChild<SheetProtection>();
                if (sheetProtection != null) return true;
            }

            return false;
        }
        catch
        {
            return true;
        }
    }

    /// <summary>
    /// Remove all protection from the workbook
    /// </summary>
    public DocumentResult RemoveProtection(string inputPath, string outputPath, string? password = null)
    {
        if (Word.WordHandler.IsFileEncrypted(inputPath))
        {
            return DocumentResult.Fail(
                "File is encrypted. Full encryption removal requires the original Office application.");
        }

        return RemoveEditingRestrictions(inputPath, outputPath);
    }

    /// <summary>
    /// Remove all editing restrictions
    /// </summary>
    public DocumentResult RemoveEditingRestrictions(string inputPath, string outputPath)
    {
        try
        {
            File.Copy(inputPath, outputPath, true);

            using (var doc = SpreadsheetDocument.Open(outputPath, true))
            {
                RemoveWorkbookProtection(doc);
                RemoveAllSheetProtections(doc);
                doc.WorkbookPart?.Workbook!.Save();
            }

            RemoveProtectionViaXml(outputPath);

            return DocumentResult.Ok("All Excel protections removed.", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to remove protection: {ex.Message}");
        }
    }

    /// <summary>
    /// Remove protection from a specific sheet
    /// </summary>
    public DocumentResult RemoveSheetProtection(string inputPath, string outputPath, string sheetName)
    {
        try
        {
            File.Copy(inputPath, outputPath, true);
            using var doc = SpreadsheetDocument.Open(outputPath, true);

            var sheet = doc.WorkbookPart?.Workbook!.Sheets?
                .Elements<Sheet>()
                .FirstOrDefault(s => s.Name?.Value == sheetName);

            if (sheet?.Id?.Value == null)
                return DocumentResult.Fail($"Sheet '{sheetName}' not found.");

            var wsPart = (WorksheetPart)doc.WorkbookPart!.GetPartById(sheet.Id.Value);
            var protection = wsPart.Worksheet!.GetFirstChild<SheetProtection>();
            protection?.Remove();
            wsPart.Worksheet.Save();

            return DocumentResult.Ok($"Protection removed from sheet '{sheetName}'.", outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed: {ex.Message}");
        }
    }

    private void RemoveWorkbookProtection(SpreadsheetDocument doc)
    {
        var workbook = doc.WorkbookPart?.Workbook;
        if (workbook == null) return;

        workbook.GetFirstChild<WorkbookProtection>()?.Remove();
        workbook.GetFirstChild<FileSharing>()?.Remove();
    }

    private void RemoveAllSheetProtections(SpreadsheetDocument doc)
    {
        if (doc.WorkbookPart == null) return;
        foreach (var wsPart in doc.WorkbookPart.WorksheetParts)
        {
            var protection = wsPart.Worksheet!.GetFirstChild<SheetProtection>();
            protection?.Remove();
            wsPart.Worksheet.Save();
        }
    }

    private void RemoveProtectionViaXml(string filePath)
    {
        try
        {
            using var package = Package.Open(filePath, FileMode.Open, FileAccess.ReadWrite);

            foreach (var part in package.GetParts())
            {
                var uri = part.Uri.ToString();
                if (!uri.Contains("sheet") && !uri.Contains("workbook")) continue;
                if (!uri.EndsWith(".xml")) continue;

                var xmlDoc = new XmlDocument();
                using (var stream = part.GetStream(FileMode.Open, FileAccess.Read))
                {
                    xmlDoc.Load(stream);
                }

                var nsMgr = new XmlNamespaceManager(xmlDoc.NameTable);
                nsMgr.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");

                bool modified = false;
                foreach (var xpath in new[] { "//x:sheetProtection", "//x:workbookProtection", "//x:fileSharing" })
                {
                    var nodes = xmlDoc.SelectNodes(xpath, nsMgr);
                    if (nodes != null)
                    {
                        foreach (XmlNode node in nodes)
                        {
                            node.ParentNode?.RemoveChild(node);
                            modified = true;
                        }
                    }
                }

                if (modified)
                {
                    using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
                    xmlDoc.Save(stream);
                }
            }
        }
        catch
        {
            // Silent fail
        }
    }

    private string GetCellValueInternal(Cell cell, SharedStringTable? sharedStrings)
    {
        var value = cell.CellValue?.Text ?? "";
        if (cell.DataType?.Value == CellValues.SharedString && sharedStrings != null)
        {
            if (int.TryParse(value, out int index))
            {
                var item = sharedStrings.ElementAt(index);
                return item.InnerText;
            }
        }
        return value;
    }

    /// <summary>
    /// Convert column index to letter reference (0=A, 1=B, ..., 26=AA)
    /// </summary>
    public static string GetColumnReference(int index)
    {
        var result = new StringBuilder();
        index++;
        while (index > 0)
        {
            index--;
            result.Insert(0, (char)('A' + index % 26));
            index /= 26;
        }
        return result.ToString();
    }
}
