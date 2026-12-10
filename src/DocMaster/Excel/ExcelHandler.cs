using System.IO.Packaging;
using System.Text;
using System.Text.RegularExpressions;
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
    /// Copy the named sheets into a new workbook. Formulas that refer to a removed sheet will break.
    /// </summary>
    public DocumentResult ExtractSheets(string inputPath, string outputPath, IEnumerable<string> sheetNames)
    {
        var copied = false;
        var invalid = PathGuard.Check(inputPath, outputPath);
        if (invalid != null) return invalid;
        if (Word.WordHandler.IsFileEncrypted(inputPath)) return DocumentResult.Fail("File is encrypted.");

        var wanted = sheetNames?.ToHashSet() ?? new HashSet<string>();
        if (wanted.Count == 0) return DocumentResult.Fail("Name at least one sheet.");

        try
        {
            var existing = GetSheetNames(inputPath);
            var unknown = wanted.Except(existing).ToList();
            if (unknown.Count > 0)
                return DocumentResult.Fail($"Sheet not found: {string.Join(", ", unknown)}");

            var removedNames = existing.Except(wanted).ToList();
            using (var source = SpreadsheetDocument.Open(inputPath, false))
            {
                // A pivot cache keeps its own copy of the source data
                var leaks = removedNames.Count > 0 && source.WorkbookPart!.PivotTableCacheDefinitionParts.Any(p =>
                {
                    var sheet = p.PivotCacheDefinition?.CacheSource?.WorksheetSource?.Sheet?.Value;
                    return sheet == null || removedNames.Contains(sheet);
                });
                if (leaks)
                    return DocumentResult.Fail(
                        "A pivot table cache may hold data from a removed sheet. Remove the pivot table first.");

                var blocker = removedNames.Count > 0 ? FindRetainedData(source.WorkbookPart!, wanted, removedNames) : null;
                if (blocker != null)
                    return DocumentResult.Fail(blocker);
            }

            File.Copy(inputPath, outputPath, true);
            copied = true;
            using var doc = SpreadsheetDocument.Open(outputPath, true);
            var workbookPart = doc.WorkbookPart!;
            var workbook = workbookPart.Workbook!;
            var sheets = workbook.Sheets!.Elements<Sheet>().ToList();
            var kept = sheets.Where(s => wanted.Contains(s.Name!.Value!)).ToList();

            RemoveDefinedNames(workbook, sheets, kept, removedNames);

            foreach (var sheet in sheets.Except(kept))
            {
                var part = workbookPart.GetPartById(sheet.Id!.Value!);
                sheet.Remove();
                workbookPart.DeletePart(part);
            }

            // The calculation chain lists cells by sheet; Excel rebuilds it when missing
            if (workbookPart.CalculationChainPart != null)
                workbookPart.DeletePart(workbookPart.CalculationChainPart);

            if (removedNames.Count > 0)
            {
                // The preview picture and the list of sheet names would still show what was removed
                if (doc.ThumbnailPart != null) doc.DeletePart(doc.ThumbnailPart);
                if (doc.ExtendedFilePropertiesPart != null) doc.DeletePart(doc.ExtendedFilePropertiesPart);

                // Cached values from other workbooks are re-read from the source file when needed
                foreach (var link in workbookPart.ExternalWorkbookParts)
                {
                    link.ExternalLink?.Descendants<SheetDataSet>().ToList().ForEach(cache => cache.Remove());
                    link.ExternalLink?.Save();
                }
            }

            SelectFirstVisibleSheet(workbookPart, kept);
            PruneSharedStrings(workbookPart);

            var broken = workbookPart.WorksheetParts
                .SelectMany(p => p.Worksheet!.Descendants<CellFormula>())
                .Count(f => removedNames.Any(name => RefersToSheet(f.Text, name)));

            workbook.Save();
            var message = $"Extracted {kept.Count} sheet(s).";
            if (broken > 0)
                message += $" {broken} formula(s) refer to removed sheets and will break.";
            return DocumentResult.Ok(message, outputPath);
        }
        catch (Exception ex)
        {
            // Do not leave a partial result. Before the copy, an existing file is left alone
            if (copied && File.Exists(outputPath)) File.Delete(outputPath);
            return DocumentResult.Fail($"Failed to extract sheets: {ex.Message}");
        }
    }

    /// <summary>
    /// Add the sheets of every later workbook to a copy of the first. Values, formulas, number formats and
    /// merged cells are copied. Other formatting, defined names, tables, charts and images of later files are not.
    /// </summary>
    public DocumentResult MergeDocuments(IEnumerable<string> inputPaths, string outputPath)
    {
        var paths = inputPaths?.ToList() ?? new List<string>();
        if (paths.Count == 0) return DocumentResult.Fail("No input files provided.");

        foreach (var path in paths)
        {
            var invalid = PathGuard.Check(path, outputPath);
            if (invalid != null) return invalid;
            if (!File.Exists(path)) return DocumentResult.Fail($"File not found: {path}");
            if (Word.WordHandler.IsFileEncrypted(path))
                return DocumentResult.Fail($"{Path.GetFileName(path)} is encrypted.");
        }

        if (!Path.GetExtension(outputPath).Equals(Path.GetExtension(paths[0]), StringComparison.OrdinalIgnoreCase))
            return DocumentResult.Fail("The output must have the same extension as the first input.");

        var temp = $"{outputPath}.{Guid.NewGuid():N}.tmp";
        try
        {
            var firstDateSystem = ReadsDate1904(paths[0]);
            foreach (var path in paths.Skip(1))
            {
                var blocker = FindMergeBlocker(path, firstDateSystem);
                if (blocker != null) return DocumentResult.Fail($"{Path.GetFileName(path)}: {blocker}");
            }

            // Decide every sheet name and check formulas before anything is written
            var taken = new HashSet<string>(GetSheetNames(paths[0]), StringComparer.OrdinalIgnoreCase);
            var plan = new List<(string Path, List<(string Source, string Target)> Sheets)>();
            foreach (var path in paths.Skip(1))
            {
                var sheets = new List<(string Source, string Target)>();
                foreach (var name in GetSheetNames(path))
                {
                    var target = UniqueSheetName(name, taken);
                    taken.Add(target);
                    sheets.Add((name, target));
                }

                if (sheets.Any(s => s.Source != s.Target) && HasCrossSheetFormula(path))
                    return DocumentResult.Fail(
                        $"{Path.GetFileName(path)} has a sheet whose name is already used, and its formulas refer to " +
                        "sheets by name. Rename the sheet first, otherwise a formula could point at the wrong sheet.");
                plan.Add((path, sheets));
            }

            // Work on a temporary copy, so a failure never touches a file that is already at the output path
            File.Copy(paths[0], temp, true);
            var dropped = new SortedSet<string>();
            using (var target = SpreadsheetDocument.Open(temp, true))
            {
                var targetBook = target.WorkbookPart!;
                var styles = new NumberFormatCopier(targetBook);
                foreach (var (path, sheets) in plan)
                {
                    using var source = SpreadsheetDocument.Open(path, false);
                    CopySheets(source.WorkbookPart!, targetBook, sheets, styles, dropped);
                }

                if (targetBook.CalculationChainPart != null) targetBook.DeletePart(targetBook.CalculationChainPart);
                if (target.ThumbnailPart != null) target.DeletePart(target.ThumbnailPart);
                if (target.ExtendedFilePropertiesPart != null) target.DeletePart(target.ExtendedFilePropertiesPart);
                targetBook.Workbook!.CalculationProperties ??= new CalculationProperties();
                targetBook.Workbook.CalculationProperties.FullCalculationOnLoad = true;
                targetBook.Workbook.Save();
            }

            var message = $"Merged {paths.Count} workbooks into {GetSheetNames(temp).Count} sheets.";
            if (dropped.Count > 0)
                message += $" Not copied from later files: {string.Join(", ", dropped)}.";
            File.Move(temp, outputPath, true);
            return DocumentResult.Ok(message, outputPath);
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Failed to merge workbooks: {ex.Message}");
        }
        finally
        {
            if (File.Exists(temp)) File.Delete(temp);
        }
    }

    private static bool ReadsDate1904(string path)
    {
        using var doc = SpreadsheetDocument.Open(path, false);
        return doc.WorkbookPart!.Workbook!.WorkbookProperties?.Date1904?.Value == true;
    }

    // Things in a later workbook that cannot be copied without changing what it means
    private static string? FindMergeBlocker(string path, bool firstDateSystem)
    {
        using var doc = SpreadsheetDocument.Open(path, false);
        var book = doc.WorkbookPart!;
        if (book.Workbook!.Sheets!.Elements<Sheet>().Any(s => book.GetPartById(s.Id!.Value!) is not WorksheetPart))
            return "it has a chart sheet or macro sheet, which cannot be merged. Move the chart onto a worksheet first.";
        if ((book.Workbook.WorkbookProperties?.Date1904?.Value == true) != firstDateSystem)
            return "it uses a different date system than the first workbook (1900 against 1904), so its dates would shift by four years.";

        var names = book.Workbook.DefinedNames?.Elements<DefinedName>().Select(n => n.Name?.Value)
            .Where(n => !string.IsNullOrEmpty(n) && !n!.StartsWith("_xlnm", StringComparison.Ordinal)).ToList()
            ?? new List<string?>();
        foreach (var formula in book.WorksheetParts.SelectMany(p => p.Worksheet!.Descendants<CellFormula>())
                     .Select(f => f.Text))
        {
            if (formula.Contains('['))
                return "a formula uses a table or an external link, which would point at the wrong data after merging.";
            var name = names.FirstOrDefault(n => Regex.IsMatch(formula, $@"(?<![w.]){Regex.Escape(n!)}(?![w.(])"));
            if (name != null)
                return $"a formula uses the defined name '{name}', which is not copied.";
        }

        return null;
    }

    // The text of a string item. Its InnerText would also include phonetic guides (furigana).
    private static string ReadText(OpenXmlElement item) => string.Concat(item.Elements().SelectMany(e => e switch
    {
        Text text => new[] { text.Text },
        Run run => new[] { run.Text?.Text ?? string.Empty },
        _ => Array.Empty<string>()
    }));

    private static string UniqueSheetName(string name, HashSet<string> taken)
    {
        if (!taken.Contains(name)) return name;
        for (var n = 2; ; n++)
        {
            var suffix = $" ({n})";
            var candidate = (name.Length + suffix.Length > 31 ? name[..(31 - suffix.Length)] : name) + suffix;
            if (!taken.Contains(candidate)) return candidate;
        }
    }

    private static bool HasCrossSheetFormula(string path)
    {
        using var doc = SpreadsheetDocument.Open(path, false);
        return doc.WorkbookPart!.WorksheetParts.Any(p => p.Worksheet!.Descendants<CellFormula>()
            .Any(f => f.Text.Contains('!')));
    }

    private static void CopySheets(WorkbookPart source, WorkbookPart target, List<(string Source, string Target)> names,
        NumberFormatCopier styles, SortedSet<string> dropped)
    {
        var sourceStrings = source.SharedStringTablePart?.SharedStringTable
            ?.Elements<SharedStringItem>().ToList() ?? new List<SharedStringItem>();
        var sourceFormats = source.WorkbookStylesPart?.Stylesheet;
        var targetSheets = target.Workbook!.Sheets!;
        var nextId = targetSheets.Elements<Sheet>().Max(s => s.SheetId!.Value) + 1;

        if (source.Workbook!.DefinedNames?.HasChildren == true) dropped.Add("defined names");

        foreach (var sourceSheet in source.Workbook.Sheets!.Elements<Sheet>())
        {
            var targetName = names.First(n => n.Source == sourceSheet.Name!.Value).Target;
            var sourcePart = (WorksheetPart)source.GetPartById(sourceSheet.Id!.Value!);
            var worksheet = sourcePart.Worksheet!;

            if (sourcePart.DrawingsPart != null) dropped.Add("charts and images");
            if (sourcePart.TableDefinitionParts.Any()) dropped.Add("tables");
            if (worksheet.Elements<ConditionalFormatting>().Any()) dropped.Add("conditional formatting");
            if (worksheet.Elements<DataValidations>().Any()) dropped.Add("data validation");
            if (worksheet.Elements<Hyperlinks>().Any()) dropped.Add("hyperlinks");
            if (sourcePart.WorksheetCommentsPart != null) dropped.Add("comments");
            if (worksheet.Elements<SheetProtection>().Any()) dropped.Add("sheet protection");
            if (worksheet.Elements<AutoFilter>().Any()) dropped.Add("filters");
            if (worksheet.Elements<WorksheetExtensionList>().Any()) dropped.Add("extended formatting such as sparklines");

            var data = (SheetData)worksheet.GetFirstChild<SheetData>()!.CloneNode(true);
            foreach (var row in data.Elements<Row>())
            {
                row.StyleIndex = null;
                row.CustomFormat = null;
                foreach (var cell in row.Elements<Cell>())
                    ConvertCell(cell, sourceStrings, sourceFormats, styles);
            }

            var part = target.AddNewPart<WorksheetPart>();
            part.Worksheet = new Worksheet();
            var columns = worksheet.GetFirstChild<Columns>();
            if (columns != null)
            {
                var copy = (Columns)columns.CloneNode(true);
                foreach (var column in copy.Elements<Column>()) column.Style = null;
                part.Worksheet.Append(copy);
            }

            part.Worksheet.Append(data);
            var merges = worksheet.GetFirstChild<MergeCells>();
            if (merges != null) part.Worksheet.Append(merges.CloneNode(true));
            part.Worksheet.Save();

            targetSheets.Append(new Sheet
            {
                Id = target.GetIdOfPart(part),
                SheetId = nextId++,
                Name = targetName,
                State = sourceSheet.State?.Value
            });
        }

        if (source.PivotTableCacheDefinitionParts.Any()) dropped.Add("pivot tables");
        if (source.GetPartsOfType<VbaProjectPart>().Any()) dropped.Add("macros");
    }

    private static void ConvertCell(Cell cell, List<SharedStringItem> strings, Stylesheet? sourceStyles,
        NumberFormatCopier styles)
    {
        if (cell.DataType?.Value == CellValues.SharedString)
        {
            var text = int.TryParse(cell.CellValue?.Text, out var index) && index >= 0 && index < strings.Count
                ? ReadText(strings[index])
                : string.Empty;
            cell.DataType = CellValues.InlineString;
            cell.CellValue = null;
            cell.InlineString = new InlineString(new Text(text) { Space = SpaceProcessingModeValues.Preserve });
        }

        cell.StyleIndex = cell.StyleIndex?.Value is > 0 && sourceStyles != null
            ? styles.Map(sourceStyles, cell.StyleIndex.Value)
            : null;
    }

    // Copies only the number format of a source cell style, so dates and percentages still look right
    private sealed class NumberFormatCopier
    {
        private readonly Stylesheet _target;
        private readonly Dictionary<(uint Id, string Code), uint> _formatIds = new();
        private readonly Dictionary<uint, uint> _styleForFormat = new();

        public NumberFormatCopier(WorkbookPart book)
        {
            var part = book.WorkbookStylesPart ?? book.AddNewPart<WorkbookStylesPart>();
            part.Stylesheet ??= new Stylesheet(
                new Fonts(new Font()),
                new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }),
                    new Fill(new PatternFill { PatternType = PatternValues.Gray125 })),
                new Borders(new Border()),
                new CellStyleFormats(new CellFormat()),
                new CellFormats(new CellFormat()));
            _target = part.Stylesheet;
            _target.CellFormats ??= new CellFormats(new CellFormat());
        }

        public uint? Map(Stylesheet source, uint sourceStyle)
        {
            var formats = source.CellFormats?.Elements<CellFormat>().ToList();
            if (formats == null || sourceStyle >= formats.Count) return null;

            var sourceId = formats[(int)sourceStyle].NumberFormatId?.Value ?? 0;
            if (sourceId == 0) return null;

            var targetId = sourceId;
            if (sourceId >= 164)
            {
                var code = source.NumberingFormats?.Elements<NumberingFormat>()
                    .FirstOrDefault(n => n.NumberFormatId?.Value == sourceId)?.FormatCode?.Value;
                if (code == null) return null;

                if (!_formatIds.TryGetValue((sourceId, code), out targetId))
                {
                    _target.NumberingFormats ??= new NumberingFormats();
                    var existing = _target.NumberingFormats.Elements<NumberingFormat>()
                        .FirstOrDefault(n => n.FormatCode?.Value == code);
                    targetId = existing?.NumberFormatId?.Value ?? Math.Max(164,
                        _target.NumberingFormats.Elements<NumberingFormat>()
                            .Select(n => n.NumberFormatId!.Value + 1).DefaultIfEmpty(164u).Max());
                    if (existing == null)
                        _target.NumberingFormats.Append(new NumberingFormat { NumberFormatId = targetId, FormatCode = code });
                    _formatIds[(sourceId, code)] = targetId;
                }
            }

            if (!_styleForFormat.TryGetValue(targetId, out var style))
            {
                _target.CellFormats!.Append(new CellFormat { NumberFormatId = targetId, ApplyNumberFormat = true });
                style = (uint)_target.CellFormats.Elements<CellFormat>().Count() - 1;
                _styleForFormat[targetId] = style;
            }

            return style;
        }
    }

    // Data that stays in the file after its sheet is gone, and cannot be safely cut out
    private static string? FindRetainedData(WorkbookPart workbookPart, HashSet<string> wanted,
        List<string> removedNames)
    {
        if (workbookPart.GetPartsOfType<SlicerCachePart>().Any()
            || workbookPart.GetPartsOfType<TimeLineCachePart>().Any())
            return "A slicer or timeline may hold data from a removed sheet. Remove it first.";

        if (workbookPart.Parts.Any(p => p.OpenXmlPart.ContentType.Contains("model+data")))
            return "The workbook data model may hold data from a removed sheet. Remove it first.";

        var sheets = workbookPart.Workbook!.Sheets!.Elements<Sheet>().ToList();
        bool IsRemoved(Sheet sheet) => !wanted.Contains(sheet.Name!.Value!);

        var lostNames = workbookPart.Workbook.DefinedNames?.Elements<DefinedName>()
            .Where(n => (n.LocalSheetId?.Value is { } position && IsRemoved(sheets[(int)position]))
                        || removedNames.Any(removed => RefersToSheet(n.Text, removed)))
            .Select(n => n.Name!.Value!)
            .ToList() ?? new List<string>();

        var charts = sheets.Where(s => !IsRemoved(s))
            .SelectMany(s => DescendantParts(workbookPart.GetPartById(s.Id!.Value!)))
            .Where(p => p is ChartPart or ExtendedChartPart);

        var usesRemovedData = charts.Any(chart => chart.RootElement!.Descendants()
            .Where(e => e.LocalName == "f")
            .Any(e => removedNames.Any(removed => RefersToSheet(e.InnerText, removed))
                      || lostNames.Any(name => Regex.IsMatch(e.InnerText, $@"!{Regex.Escape(name)}$"))));

        return usesRemovedData
            ? "A chart on a kept sheet uses data from a removed sheet, and would carry a copy of it. " +
              "Keep that sheet or remove the chart first."
            : null;
    }

    private static IEnumerable<OpenXmlPart> DescendantParts(OpenXmlPart part) =>
        part.Parts.SelectMany(child => DescendantParts(child.OpenXmlPart).Prepend(child.OpenXmlPart));

    private static bool RefersToSheet(string formula, string sheet) =>
        formula.Contains($"'{sheet.Replace("'", "''")}'!", StringComparison.OrdinalIgnoreCase)
        || Regex.IsMatch(formula, $@"(?<![\w'.]){Regex.Escape(sheet)}!", RegexOptions.IgnoreCase);

    private static void RemoveDefinedNames(Workbook workbook, List<Sheet> sheets, List<Sheet> kept,
        List<string> removedNames)
    {
        if (workbook.DefinedNames == null) return;

        foreach (var name in workbook.DefinedNames.Elements<DefinedName>().ToList())
        {
            // A sheet-level name identifies its sheet by position
            if (name.LocalSheetId?.Value is { } position)
            {
                var index = kept.IndexOf(sheets[(int)position]);
                if (index < 0)
                {
                    name.Remove();
                    continue;
                }

                name.LocalSheetId = (uint)index;
            }

            if (removedNames.Any(removed => RefersToSheet(name.Text, removed)))
                name.Remove();
        }

        if (!workbook.DefinedNames.HasChildren) workbook.DefinedNames.Remove();
    }

    private static void SelectFirstVisibleSheet(WorkbookPart workbookPart, List<Sheet> kept)
    {
        var active = kept.FindIndex(s => s.State == null || s.State.Value == SheetStateValues.Visible);
        if (active < 0)
        {
            // A workbook must show at least one sheet
            kept[0].State = null;
            active = 0;
        }

        foreach (var view in workbookPart.Workbook!.BookViews?.Elements<WorkbookView>()
                     ?? Enumerable.Empty<WorkbookView>())
        {
            view.ActiveTab = (uint)active;
            view.FirstSheet = null;
        }

        for (var i = 0; i < kept.Count; i++)
        {
            if (workbookPart.GetPartById(kept[i].Id!.Value!) is not WorksheetPart part) continue;
            foreach (var view in part.Worksheet!.Descendants<SheetView>())
                view.TabSelected = i == active ? true : null;
        }
    }

    private static void PruneSharedStrings(WorkbookPart workbookPart)
    {
        var table = workbookPart.SharedStringTablePart?.SharedStringTable;
        if (table == null) return;

        var items = table.Elements<SharedStringItem>().ToList();
        var used = new List<SharedStringItem>();
        var newIndex = new Dictionary<int, int>();
        var cells = workbookPart.WorksheetParts
            .SelectMany(p => p.Worksheet!.Descendants<Cell>())
            .Where(c => c.DataType?.Value == CellValues.SharedString);

        foreach (var cell in cells)
        {
            if (!int.TryParse(cell.CellValue?.Text, out var old) || old < 0 || old >= items.Count) continue;
            if (!newIndex.TryGetValue(old, out var index))
            {
                index = used.Count;
                newIndex[old] = index;
                used.Add(items[old]);
            }

            cell.CellValue = new CellValue(index.ToString());
        }

        table.RemoveAllChildren<SharedStringItem>();
        table.Append(used);
        table.Count = null;
        table.UniqueCount = null;
        table.Save();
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
        if (cell.DataType?.Value == CellValues.InlineString && cell.InlineString != null)
            return ReadText(cell.InlineString);

        var value = cell.CellValue?.Text ?? "";
        if (cell.DataType?.Value == CellValues.SharedString && sharedStrings != null)
        {
            if (int.TryParse(value, out int index))
            {
                var item = sharedStrings.ElementAt(index);
                return ReadText(item);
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
