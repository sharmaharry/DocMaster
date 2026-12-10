using DocMaster.Common;
using DocMaster.Excel;

namespace DocMaster.Tests;

public class ExcelHandlerTests : IDisposable
{
    private readonly ExcelHandler _handler = new();
    private readonly string _testDir;

    public ExcelHandlerTests()
    {
        _testDir = Path.Combine(Path.GetTempPath(), $"DocMasterTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_testDir);
    }

    public void Dispose()
    {
        if (Directory.Exists(_testDir))
            Directory.Delete(_testDir, true);
    }

    [Fact]
    public void SupportedTypes_ContainsXlsxAndXlsm()
    {
        Assert.Contains(DocumentType.Xlsx, _handler.SupportedTypes);
        Assert.Contains(DocumentType.Xlsm, _handler.SupportedTypes);
    }

    [Theory]
    [InlineData("test.xlsx", true)]
    [InlineData("test.xlsm", true)]
    [InlineData("test.docx", false)]
    public void CanHandle_ReturnsExpected(string file, bool expected)
    {
        Assert.Equal(expected, _handler.CanHandle(file));
    }

    [Fact]
    public void CreateEmpty_CreatesValidXlsx()
    {
        var path = Path.Combine(_testDir, "empty.xlsx");
        var result = _handler.CreateEmpty(path);

        Assert.True(result.Success);
        Assert.True(File.Exists(path));
        Assert.True(new FileInfo(path).Length > 0);
    }

    [Fact]
    public void CreateFromData_CreatesWorkbookWithData()
    {
        var path = Path.Combine(_testDir, "data.xlsx");
        var data = new List<List<string>>
        {
            new() { "Name", "Age", "City" },
            new() { "Alice", "30", "NYC" },
            new() { "Bob", "25", "LA" }
        };

        var result = _handler.CreateFromData(path, data);

        Assert.True(result.Success);
        Assert.True(File.Exists(path));
    }

    [Fact]
    public void GetSheetNames_ReturnsSheets()
    {
        var path = Path.Combine(_testDir, "sheets.xlsx");
        _handler.CreateEmpty(path);

        var sheets = _handler.GetSheetNames(path);

        Assert.NotEmpty(sheets);
    }

    [Fact]
    public void ReadSheet_ReturnsData()
    {
        var path = Path.Combine(_testDir, "read.xlsx");
        var data = new List<List<string>>
        {
            new() { "Col1", "Col2" },
            new() { "A", "B" }
        };
        _handler.CreateFromData(path, data);

        var sheets = _handler.GetSheetNames(path);
        var readData = _handler.ReadSheet(path, sheets[0]);

        Assert.NotEmpty(readData);
    }

    [Fact]
    public void GetMetadata_ReturnsCorrectType()
    {
        var path = Path.Combine(_testDir, "meta.xlsx");
        _handler.CreateEmpty(path);

        var metadata = _handler.GetMetadata(path);

        Assert.Equal(DocumentType.Xlsx, metadata.DocumentType);
    }

    [Fact]
    public void ExtractText_ReturnsContent()
    {
        var path = Path.Combine(_testDir, "extract.xlsx");
        var data = new List<List<string>>
        {
            new() { "Name" },
            new() { "TestValue" }
        };
        _handler.CreateFromData(path, data);

        var text = _handler.ExtractText(path);

        Assert.Contains("TestValue", text);
    }

    [Fact]
    public void IsProtected_ReturnsFalseForUnprotected()
    {
        var path = Path.Combine(_testDir, "unprotected.xlsx");
        _handler.CreateEmpty(path);

        Assert.False(_handler.IsProtected(path));
    }

    [Fact]
    public void FindAndReplace_ReplacesTextCells()
    {
        var input = Path.Combine(_testDir, "in.xlsx");
        var output = Path.Combine(_testDir, "out.xlsx");
        _handler.CreateFromData(input, new() { new() { "old name", "keep" }, new() { "old", "OLD" } });

        var result = _handler.FindAndReplace(input, output, "old", "new");

        Assert.True(result.Success, result.Message);
        Assert.Equal("Replaced 2 occurrence(s) of 'old'.", result.Message);
        Assert.Equal("new name", _handler.GetCellValue(output, "Sheet1", "A1"));
        Assert.Equal("OLD", _handler.GetCellValue(output, "Sheet1", "B2"));
        Assert.Equal("old name", _handler.GetCellValue(input, "Sheet1", "A1"));
    }

    [Fact]
    public void FindAndReplace_SharedRichText_CountsEveryCellThatUsesIt()
    {
        var input = Path.Combine(_testDir, "shared.xlsx");
        var output = Path.Combine(_testDir, "shared-out.xlsx");
        _handler.CreateFromData(input, new() { new() { "x", "x" } });
        using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(input, true))
        {
            var table = doc.WorkbookPart!.AddNewPart<DocumentFormat.OpenXml.Packaging.SharedStringTablePart>();
            table.SharedStringTable = new DocumentFormat.OpenXml.Spreadsheet.SharedStringTable(
                new DocumentFormat.OpenXml.Spreadsheet.SharedStringItem(
                    new DocumentFormat.OpenXml.Spreadsheet.Run(new DocumentFormat.OpenXml.Spreadsheet.Text("Hel")),
                    new DocumentFormat.OpenXml.Spreadsheet.Run(new DocumentFormat.OpenXml.Spreadsheet.Text("lo"))));
            foreach (var cell in doc.WorkbookPart.WorksheetParts.First().Worksheet!
                         .Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>())
            {
                cell.DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.SharedString;
                cell.CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue("0");
            }
        }

        var result = _handler.FindAndReplace(input, output, "Hello", "Bye");

        Assert.Equal("Replaced 2 occurrence(s) of 'Hello'.", result.Message);
        Assert.Equal("Bye", _handler.GetCellValue(output, "Sheet1", "B1"));
    }

    [Fact]
    public void FindAndReplace_LeavesFormulaAndRequestsRecalculation()
    {
        var input = Path.Combine(_testDir, "formula.xlsx");
        var output = Path.Combine(_testDir, "formula-out.xlsx");
        _handler.CreateFromData(input, new() { new() { "old", "cached old" } });
        using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(input, true))
        {
            var cell = doc.WorkbookPart!.WorksheetParts.First().Worksheet!
                .Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Last();
            cell.CellFormula = new DocumentFormat.OpenXml.Spreadsheet.CellFormula("\"old \"&A1");
        }

        var result = _handler.FindAndReplace(input, output, "old", "new");

        Assert.Equal("Replaced 1 occurrence(s) of 'old'.", result.Message);
        using var saved = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(output, false);
        var formula = saved.WorkbookPart!.WorksheetParts.First().Worksheet!
            .Descendants<DocumentFormat.OpenXml.Spreadsheet.CellFormula>().Single();
        Assert.Equal("\"old \"&A1", formula.Text);
        Assert.True(saved.WorkbookPart.Workbook!.CalculationProperties!.FullCalculationOnLoad!.Value);
    }

    [Fact]
    public void FindAndReplace_EmptyFind_Fails()
    {
        var input = Path.Combine(_testDir, "e.xlsx");
        _handler.CreateEmpty(input);

        var result = _handler.FindAndReplace(input, Path.Combine(_testDir, "e-out.xlsx"), "", "x");

        Assert.False(result.Success);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FindAndReplace_LeavesTableHeadersUnchanged(bool sharedStrings)
    {
        var input = Path.Combine(_testDir, "table.xlsx");
        var output = Path.Combine(_testDir, "table-out.xlsx");
        _handler.CreateFromData(input, new() { new() { "Old Name" }, new() { "Old Name" } });
        using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(input, true))
        {
            var sheetPart = doc.WorkbookPart!.WorksheetParts.First();
            var tablePart = sheetPart.AddNewPart<DocumentFormat.OpenXml.Packaging.TableDefinitionPart>();
            tablePart.Table = new DocumentFormat.OpenXml.Spreadsheet.Table(
                new DocumentFormat.OpenXml.Spreadsheet.TableColumns(
                    new DocumentFormat.OpenXml.Spreadsheet.TableColumn { Id = 1, Name = "Old Name" }) { Count = 1 })
            { Id = 1, Name = "Table1", DisplayName = "Table1", Reference = "A1:A2" };
            sheetPart.Worksheet!.AppendChild(new DocumentFormat.OpenXml.Spreadsheet.TableParts(
                new DocumentFormat.OpenXml.Spreadsheet.TablePart { Id = sheetPart.GetIdOfPart(tablePart) }) { Count = 1 });

            if (sharedStrings)
            {
                // Header and data cell point at the same shared string, as Excel saves them
                var strings = doc.WorkbookPart.AddNewPart<DocumentFormat.OpenXml.Packaging.SharedStringTablePart>();
                strings.SharedStringTable = new DocumentFormat.OpenXml.Spreadsheet.SharedStringTable(
                    new DocumentFormat.OpenXml.Spreadsheet.SharedStringItem(
                        new DocumentFormat.OpenXml.Spreadsheet.Text("Old Name")));
                foreach (var cell in sheetPart.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>())
                {
                    cell.DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.SharedString;
                    cell.CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue("0");
                }
            }
        }

        var result = _handler.FindAndReplace(input, output, "Old", "New");

        Assert.Equal("Replaced 1 occurrence(s) of 'Old'. Skipped 1 table header cell(s).", result.Message);
        Assert.Equal("Old Name", _handler.GetCellValue(output, "Sheet1", "A1"));
        Assert.Equal("New Name", _handler.GetCellValue(output, "Sheet1", "A2"));
    }

    // Three sheets. "Secret" comes first so that kept sheets change position.
    private string CreateThreeSheets(string name,
        Action<DocumentFormat.OpenXml.Packaging.WorkbookPart>? customize = null)
    {
        var path = Path.Combine(_testDir, name);
        _handler.CreateFromData(path, new() { new() { "x" } }, "Secret");
        using var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(path, true);
        var workbookPart = doc.WorkbookPart!;
        var strings = workbookPart.AddNewPart<DocumentFormat.OpenXml.Packaging.SharedStringTablePart>();
        strings.SharedStringTable = new DocumentFormat.OpenXml.Spreadsheet.SharedStringTable(
            new[] { "salary-data", "public-data", "other-data" }.Select(text =>
                new DocumentFormat.OpenXml.Spreadsheet.SharedStringItem(
                    new DocumentFormat.OpenXml.Spreadsheet.Text(text))));

        var sheets = workbookPart.Workbook!.Sheets!;
        var first = workbookPart.WorksheetParts.First();
        SetSharedCell(first, 0);
        foreach (var (sheetName, id) in new[] { ("Public", 2u), ("Other", 3u) })
        {
            var part = workbookPart.AddNewPart<DocumentFormat.OpenXml.Packaging.WorksheetPart>();
            part.Worksheet = new DocumentFormat.OpenXml.Spreadsheet.Worksheet(
                new DocumentFormat.OpenXml.Spreadsheet.SheetData(
                    new DocumentFormat.OpenXml.Spreadsheet.Row(
                        new DocumentFormat.OpenXml.Spreadsheet.Cell { CellReference = "A1" }) { RowIndex = 1 }));
            SetSharedCell(part, (int)id - 1);
            sheets.Append(new DocumentFormat.OpenXml.Spreadsheet.Sheet
            {
                Id = workbookPart.GetIdOfPart(part), SheetId = id, Name = sheetName
            });
        }

        customize?.Invoke(workbookPart);
        return path;
    }

    private static void SetSharedCell(DocumentFormat.OpenXml.Packaging.WorksheetPart part, int index)
    {
        var cell = part.Worksheet!.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().First();
        cell.DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.SharedString;
        cell.CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue(index.ToString());
    }

    private static void AssertValid(string path)
    {
        using var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(path, false);
        var errors = new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(doc);
        Assert.Equal(Array.Empty<string>(), errors.Select(e => e.Description).ToArray());
    }

    private static string AllXml(string path)
    {
        using var zip = System.IO.Compression.ZipFile.OpenRead(path);
        return string.Concat(zip.Entries.Select(e =>
        {
            using var reader = new StreamReader(e.Open());
            return reader.ReadToEnd();
        }));
    }

    [Fact]
    public void ExtractSheets_KeepsNamedSheetsInWorkbookOrder()
    {
        var input = CreateThreeSheets("three.xlsx");
        var output = Path.Combine(_testDir, "two.xlsx");

        var result = _handler.ExtractSheets(input, output, new[] { "Other", "Public" });

        Assert.True(result.Success, result.Message);
        Assert.Equal(new[] { "Public", "Other" }, _handler.GetSheetNames(output));
        Assert.Equal("public-data", _handler.GetCellValue(output, "Public", "A1"));
        Assert.Equal("other-data", _handler.GetCellValue(output, "Other", "A1"));
        Assert.Equal(3, _handler.GetSheetNames(input).Count);
        AssertValid(output);
    }

    [Fact]
    public void ExtractSheets_LeavesNoTraceOfRemovedData()
    {
        var input = CreateThreeSheets("trace.xlsx");
        var output = Path.Combine(_testDir, "trace-out.xlsx");

        _handler.ExtractSheets(input, output, new[] { "Public" });

        var xml = AllXml(output);
        Assert.Contains("public-data", xml);
        Assert.DoesNotContain("salary-data", xml);
        Assert.DoesNotContain("Secret", xml);
    }

    [Fact]
    public void ExtractSheets_RenumbersAndRemovesDefinedNames()
    {
        var input = CreateThreeSheets("names.xlsx", wb => wb.Workbook!.DefinedNames =
            new DocumentFormat.OpenXml.Spreadsheet.DefinedNames(
                new DocumentFormat.OpenXml.Spreadsheet.DefinedName("Public!$A$1") { Name = "Local", LocalSheetId = 1 },
                new DocumentFormat.OpenXml.Spreadsheet.DefinedName("Secret!$A$1") { Name = "Gone" }));
        var output = Path.Combine(_testDir, "names-out.xlsx");

        _handler.ExtractSheets(input, output, new[] { "Public" });

        using var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(output, false);
        var name = doc.WorkbookPart!.Workbook!.DefinedNames!
            .Elements<DocumentFormat.OpenXml.Spreadsheet.DefinedName>().Single();
        Assert.Equal("Local", name.Name!.Value);
        Assert.Equal(0u, name.LocalSheetId!.Value);
    }

    [Fact]
    public void ExtractSheets_ReportsFormulasThatPointToRemovedSheets()
    {
        var input = CreateThreeSheets("refs.xlsx", wb =>
        {
            var cell = wb.WorksheetParts.Last().Worksheet!
                .Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().First();
            cell.DataType = null;
            cell.CellValue = null;
            cell.CellFormula = new DocumentFormat.OpenXml.Spreadsheet.CellFormula("Secret!A1");
        });

        var result = _handler.ExtractSheets(input, Path.Combine(_testDir, "refs-out.xlsx"),
            new[] { "Public", "Other" });

        Assert.Equal("Extracted 2 sheet(s). 1 formula(s) refer to removed sheets and will break.", result.Message);
    }

    [Theory]
    [InlineData("Nope")]
    [InlineData(null)]
    public void ExtractSheets_UnknownOrNoSheet_Fails(string? name)
    {
        var input = CreateThreeSheets("bad.xlsx");
        var output = Path.Combine(_testDir, "bad-out.xlsx");

        var result = _handler.ExtractSheets(input, output,
            name == null ? Array.Empty<string>() : new[] { name });

        Assert.False(result.Success);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void ExtractSheets_PivotCacheOfRemovedSheet_Fails()
    {
        var input = CreateThreeSheets("pivot.xlsx", wb =>
        {
            var cache = wb.AddNewPart<DocumentFormat.OpenXml.Packaging.PivotTableCacheDefinitionPart>();
            cache.PivotCacheDefinition = new DocumentFormat.OpenXml.Spreadsheet.PivotCacheDefinition(
                new DocumentFormat.OpenXml.Spreadsheet.CacheSource(
                    new DocumentFormat.OpenXml.Spreadsheet.WorksheetSource { Sheet = "Secret", Reference = "A1" })
                { Type = DocumentFormat.OpenXml.Spreadsheet.SourceValues.Worksheet });
        });
        var output = Path.Combine(_testDir, "pivot-out.xlsx");

        var result = _handler.ExtractSheets(input, output, new[] { "Public" });

        Assert.False(result.Success);
        Assert.Contains("pivot", result.Message);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void ExtractSheets_ChartOverRemovedSheet_Fails()
    {
        var input = CreateThreeSheets("chart.xlsx", wb =>
        {
            var sheet = wb.WorksheetParts.Last();
            var chart = sheet.AddNewPart<DocumentFormat.OpenXml.Packaging.DrawingsPart>()
                .AddNewPart<DocumentFormat.OpenXml.Packaging.ChartPart>();
            chart.ChartSpace = new DocumentFormat.OpenXml.Drawing.Charts.ChartSpace(
                new DocumentFormat.OpenXml.Drawing.Charts.Chart(
                    new DocumentFormat.OpenXml.Drawing.Charts.PlotArea(
                        new DocumentFormat.OpenXml.Drawing.Charts.BarChart(
                            new DocumentFormat.OpenXml.Drawing.Charts.BarChartSeries(
                                new DocumentFormat.OpenXml.Drawing.Charts.Values(
                                    new DocumentFormat.OpenXml.Drawing.Charts.NumberReference(
                                        new DocumentFormat.OpenXml.Drawing.Charts.Formula("Secret!$A$1"))))))));
        });
        var output = Path.Combine(_testDir, "chart-out.xlsx");

        var result = _handler.ExtractSheets(input, output, new[] { "Public", "Other" });

        Assert.False(result.Success);
        Assert.Contains("chart", result.Message);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void ExtractSheets_DropsThumbnailAndDocumentPartList()
    {
        var input = CreateThreeSheets("props.xlsx");
        using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(input, true))
        {
            doc.AddNewPart<DocumentFormat.OpenXml.Packaging.ThumbnailPart>("image/jpeg", "rIdThumb")
                .FeedData(new MemoryStream(new byte[] { 1, 2, 3 }));
            doc.AddExtendedFilePropertiesPart().Properties = new DocumentFormat.OpenXml.ExtendedProperties.Properties(
                new DocumentFormat.OpenXml.ExtendedProperties.Application("Secret"));
        }
        var output = Path.Combine(_testDir, "props-out.xlsx");

        _handler.ExtractSheets(input, output, new[] { "Public" });

        using var saved = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(output, false);
        Assert.Null(saved.ThumbnailPart);
        Assert.Null(saved.ExtendedFilePropertiesPart);
    }

    [Fact]
    public void ExtractSheets_ClearsCachedValuesOfExternalLinks()
    {
        var input = CreateThreeSheets("extern.xlsx", wb =>
            wb.AddNewPart<DocumentFormat.OpenXml.Packaging.ExternalWorkbookPart>().ExternalLink =
                new DocumentFormat.OpenXml.Spreadsheet.ExternalLink(
                    new DocumentFormat.OpenXml.Spreadsheet.ExternalBook(
                        new DocumentFormat.OpenXml.Spreadsheet.SheetDataSet())));
        var output = Path.Combine(_testDir, "extern-out.xlsx");

        _handler.ExtractSheets(input, output, new[] { "Public" });

        using var saved = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(output, false);
        var link = saved.WorkbookPart!.ExternalWorkbookParts.Single().ExternalLink!;
        Assert.Empty(link.Descendants<DocumentFormat.OpenXml.Spreadsheet.SheetDataSet>());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ExtractSheets_CachesThatCannotBeChecked_Fail(bool slicer)
    {
        var input = CreateThreeSheets("cache.xlsx", wb =>
        {
            if (slicer)
            {
                wb.AddNewPart<DocumentFormat.OpenXml.Packaging.SlicerCachePart>();
            }
            else
            {
                wb.AddExtendedPart(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/powerPivotData",
                    "application/vnd.openxmlformats-officedocument.model+data", "data")
                    .FeedData(new MemoryStream(new byte[] { 1 }));
            }
        });
        var output = Path.Combine(_testDir, "cache-out.xlsx");

        var result = _handler.ExtractSheets(input, output, new[] { "Public" });

        Assert.False(result.Success);
        Assert.False(File.Exists(output));
    }

    private string MakeBook(string name, params (string Sheet, string[][] Rows)[] sheets)
    {
        var path = Path.Combine(_testDir, name);
        _handler.CreateFromData(path,
            sheets[0].Rows.Select(r => r.ToList()).ToList(), sheets[0].Sheet);
        if (sheets.Length > 1)
        {
            using var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(path, true);
            var workbookPart = doc.WorkbookPart!;
            uint id = 2;
            foreach (var (sheet, rows) in sheets.Skip(1))
            {
                var part = workbookPart.AddNewPart<DocumentFormat.OpenXml.Packaging.WorksheetPart>();
                part.Worksheet = new DocumentFormat.OpenXml.Spreadsheet.Worksheet(
                    new DocumentFormat.OpenXml.Spreadsheet.SheetData(rows.Select((r, i) =>
                        new DocumentFormat.OpenXml.Spreadsheet.Row(r.Select((v, c) =>
                            new DocumentFormat.OpenXml.Spreadsheet.Cell
                            {
                                CellReference = ExcelHandler.GetColumnReference(c) + (i + 1),
                                DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.String,
                                CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue(v)
                            })) { RowIndex = (uint)(i + 1) })));
                workbookPart.Workbook!.Sheets!.Append(new DocumentFormat.OpenXml.Spreadsheet.Sheet
                {
                    Id = workbookPart.GetIdOfPart(part), SheetId = id++, Name = sheet
                });
            }
        }

        return path;
    }

    [Fact]
    public void MergeDocuments_AddsTheSheetsOfEveryFileInOrder()
    {
        var a = MakeBook("a.xlsx", ("First", new[] { new[] { "a1" } }));
        var b = MakeBook("b.xlsx", ("Second", new[] { new[] { "b1", "b2" } }), ("Third", new[] { new[] { "c1" } }));
        var output = Path.Combine(_testDir, "merged.xlsx");

        var result = _handler.MergeDocuments(new[] { a, b }, output);

        Assert.True(result.Success, result.Message);
        Assert.Equal(new[] { "First", "Second", "Third" }, _handler.GetSheetNames(output));
        Assert.Equal("b2", _handler.GetCellValue(output, "Second", "B1"));
        Assert.Equal("c1", _handler.GetCellValue(output, "Third", "A1"));
        AssertValid(output);
    }

    [Fact]
    public void MergeDocuments_RepeatedNamesGetASuffix_AndLongNamesStillFit()
    {
        var longName = new string('x', 31);
        var a = MakeBook("a.xlsx", ("Data", new[] { new[] { "1" } }), (longName, new[] { new[] { "1" } }));
        var b = MakeBook("b.xlsx", ("data", new[] { new[] { "2" } }), (longName, new[] { new[] { "2" } }));
        var c = MakeBook("c.xlsx", ("Data", new[] { new[] { "3" } }), ("Data (2)", new[] { new[] { "3" } }));
        var output = Path.Combine(_testDir, "merged.xlsx");

        var result = _handler.MergeDocuments(new[] { a, b, c }, output);

        Assert.True(result.Success, result.Message);
        var names = _handler.GetSheetNames(output);
        Assert.Equal(names.Count, names.Select(n => n.ToLowerInvariant()).Distinct().Count());
        Assert.All(names, n => Assert.True(n.Length <= 31, n));
        Assert.Contains("data (2)", names.Select(n => n.ToLowerInvariant()));
        Assert.Equal(6, names.Count);
        AssertValid(output);
    }

    [Fact]
    public void MergeDocuments_KeepsFormulasSpacesAndNumberFormats()
    {
        var a = MakeBook("a.xlsx", ("One", new[] { new[] { "x" } }));
        var b = MakeBook("b.xlsx", ("Two", new[] { new[] { "  padded  " } }));
        using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(b, true))
        {
            var workbookPart = doc.WorkbookPart!;
            var styles = workbookPart.AddNewPart<DocumentFormat.OpenXml.Packaging.WorkbookStylesPart>();
            styles.Stylesheet = new DocumentFormat.OpenXml.Spreadsheet.Stylesheet(
                new DocumentFormat.OpenXml.Spreadsheet.Fonts(new DocumentFormat.OpenXml.Spreadsheet.Font()),
                new DocumentFormat.OpenXml.Spreadsheet.Fills(new DocumentFormat.OpenXml.Spreadsheet.Fill(
                    new DocumentFormat.OpenXml.Spreadsheet.PatternFill { PatternType = DocumentFormat.OpenXml.Spreadsheet.PatternValues.None })),
                new DocumentFormat.OpenXml.Spreadsheet.Borders(new DocumentFormat.OpenXml.Spreadsheet.Border()),
                new DocumentFormat.OpenXml.Spreadsheet.CellStyleFormats(new DocumentFormat.OpenXml.Spreadsheet.CellFormat()),
                new DocumentFormat.OpenXml.Spreadsheet.CellFormats(
                    new DocumentFormat.OpenXml.Spreadsheet.CellFormat(),
                    new DocumentFormat.OpenXml.Spreadsheet.CellFormat { NumberFormatId = 14, ApplyNumberFormat = true }));
            var data = workbookPart.WorksheetParts.First().Worksheet!.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetData>()!;
            var row = data.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Row>()!;
            row.Append(new DocumentFormat.OpenXml.Spreadsheet.Cell
            {
                CellReference = "B1", StyleIndex = 1, CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue("45000")
            });
            row.Append(new DocumentFormat.OpenXml.Spreadsheet.Cell
            {
                CellReference = "C1",
                CellFormula = new DocumentFormat.OpenXml.Spreadsheet.CellFormula("B1+1"),
                CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue("45001")
            });
        }

        var output = Path.Combine(_testDir, "merged.xlsx");
        var result = _handler.MergeDocuments(new[] { a, b }, output);

        Assert.True(result.Success, result.Message);
        Assert.Equal("  padded  ", _handler.GetCellValue(output, "Two", "A1"));
        using var merged = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(output, false);
        var workbookPart2 = merged.WorkbookPart!;
        var sheetId = workbookPart2.Workbook!.Sheets!.Elements<DocumentFormat.OpenXml.Spreadsheet.Sheet>()
            .Single(s => s.Name == "Two").Id!.Value!;
        var cells = ((DocumentFormat.OpenXml.Packaging.WorksheetPart)workbookPart2.GetPartById(sheetId))
            .Worksheet!.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().ToList();
        var date = cells.Single(c => c.CellReference == "B1");
        var format = workbookPart2.WorkbookStylesPart!.Stylesheet!.CellFormats!
            .Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().ElementAt((int)date.StyleIndex!.Value);
        Assert.Equal(14u, format.NumberFormatId!.Value);
        Assert.Equal("B1+1", cells.Single(c => c.CellReference == "C1").CellFormula!.Text);
    }

    [Fact]
    public void MergeDocuments_RenamedSheetWithCrossSheetFormula_Fails()
    {
        var a = MakeBook("a.xlsx", ("Data", new[] { new[] { "1" } }));
        var b = MakeBook("b.xlsx", ("Data", new[] { new[] { "2" } }), ("Summary", new[] { new[] { "x" } }));
        using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(b, true))
        {
            var summary = doc.WorkbookPart!.WorksheetParts.Last();
            summary.Worksheet!.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().First().CellFormula =
                new DocumentFormat.OpenXml.Spreadsheet.CellFormula("Data!A1");
        }

        var output = Path.Combine(_testDir, "merged.xlsx");
        var result = _handler.MergeDocuments(new[] { a, b }, output);

        Assert.False(result.Success);
        Assert.Contains("formula", result.Message, StringComparison.OrdinalIgnoreCase);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void MergeDocuments_SharedStringsOfLaterFilesAreCopied()
    {
        var a = CreateThreeSheets("a.xlsx");
        var b = CreateThreeSheets("b.xlsx");
        var output = Path.Combine(_testDir, "merged.xlsx");

        var result = _handler.MergeDocuments(new[] { a, b }, output);

        Assert.True(result.Success, result.Message);
        Assert.Equal(6, _handler.GetSheetNames(output).Count);
        Assert.Equal("public-data", _handler.GetCellValue(output, "Public (2)", "A1"));
        AssertValid(output);
    }

    [Fact]
    public void MergeDocuments_InvalidArguments_FailAndLeaveNoOutput()
    {
        var a = MakeBook("a.xlsx", ("One", new[] { new[] { "1" } }));
        var output = Path.Combine(_testDir, "merged.xlsx");

        Assert.False(_handler.MergeDocuments(Array.Empty<string>(), output).Success);
        Assert.False(_handler.MergeDocuments(new[] { a, Path.Combine(_testDir, "missing.xlsx") }, output).Success);
        Assert.False(_handler.MergeDocuments(new[] { a }, a).Success);
        Assert.False(_handler.MergeDocuments(new[] { a }, Path.Combine(_testDir, "other.xlsm")).Success);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void MergeDocuments_EncryptedInput_Fails()
    {
        var a = MakeBook("a.xlsx", ("One", new[] { new[] { "1" } }));
        var locked = Path.Combine(_testDir, "locked.xlsx");
        File.WriteAllBytes(locked, new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 });

        var result = _handler.MergeDocuments(new[] { a, locked }, Path.Combine(_testDir, "merged.xlsx"));

        Assert.False(result.Success);
        Assert.Contains("encrypted", result.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void MergeDocuments_PhoneticGuideTextIsNotWrittenIntoTheValue()
    {
        var a = MakeBook("a.xlsx", ("One", new[] { new[] { "1" } }));
        var b = MakeBook("b.xlsx", ("Two", new[] { new[] { "x" } }));
        using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(b, true))
        {
            var workbookPart = doc.WorkbookPart!;
            var strings = workbookPart.AddNewPart<DocumentFormat.OpenXml.Packaging.SharedStringTablePart>();
            strings.SharedStringTable = new DocumentFormat.OpenXml.Spreadsheet.SharedStringTable(
                new DocumentFormat.OpenXml.Spreadsheet.SharedStringItem(
                    new DocumentFormat.OpenXml.Spreadsheet.Text("東京"),
                    new DocumentFormat.OpenXml.Spreadsheet.PhoneticRun(
                        new DocumentFormat.OpenXml.Spreadsheet.Text("トウキョウ"))
                    { BaseTextStartIndex = 0, EndingBaseIndex = 2 }));
            var cell = workbookPart.WorksheetParts.First().Worksheet!
                .Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().First();
            cell.DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.SharedString;
            cell.CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue("0");
        }

        Assert.Equal("東京", _handler.GetCellValue(b, "Two", "A1"));
        var output = Path.Combine(_testDir, "merged.xlsx");
        Assert.True(_handler.MergeDocuments(new[] { a, b }, output).Success);
        Assert.Equal("東京", _handler.GetCellValue(output, "Two", "A1"));
    }

    [Fact]
    public void MergeDocuments_ChartSheet_FailsAndKeepsAnExistingOutputFile()
    {
        var a = MakeBook("a.xlsx", ("One", new[] { new[] { "1" } }));
        var b = MakeBook("b.xlsx", ("Two", new[] { new[] { "2" } }));
        using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(b, true))
        {
            var workbookPart = doc.WorkbookPart!;
            var chartSheet = workbookPart.AddNewPart<DocumentFormat.OpenXml.Packaging.ChartsheetPart>();
            chartSheet.Chartsheet = new DocumentFormat.OpenXml.Spreadsheet.Chartsheet();
            workbookPart.Workbook!.Sheets!.Append(new DocumentFormat.OpenXml.Spreadsheet.Sheet
            {
                Id = workbookPart.GetIdOfPart(chartSheet), SheetId = 9, Name = "Chart"
            });
        }

        var output = Path.Combine(_testDir, "merged.xlsx");
        File.WriteAllText(output, "precious");
        var result = _handler.MergeDocuments(new[] { a, b }, output);

        Assert.False(result.Success);
        Assert.Contains("chart", result.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal("precious", File.ReadAllText(output));
    }

    [Fact]
    public void MergeDocuments_ReplacesAnExistingOutputAndLeavesNoTemporaryFiles()
    {
        var a = MakeBook("a.xlsx", ("One", new[] { new[] { "1" } }));
        var b = MakeBook("b.xlsx", ("Two", new[] { new[] { "2" } }));
        var output = Path.Combine(_testDir, "merged.xlsx");
        File.WriteAllText(output, "old");

        Assert.True(_handler.MergeDocuments(new[] { a, b }, output).Success);

        Assert.Equal(2, _handler.GetSheetNames(output).Count);
        Assert.Equal(new[] { "a.xlsx", "b.xlsx", "merged.xlsx" },
            Directory.GetFiles(_testDir).Select(Path.GetFileName).OrderBy(n => n).ToArray());
    }

    [Fact]
    public void MergeDocuments_DifferentDateSystems_Fails()
    {
        var a = MakeBook("a.xlsx", ("One", new[] { new[] { "1" } }));
        var b = MakeBook("b.xlsx", ("Two", new[] { new[] { "2" } }));
        using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(b, true))
            doc.WorkbookPart!.Workbook!.WorkbookProperties =
                new DocumentFormat.OpenXml.Spreadsheet.WorkbookProperties { Date1904 = true };
        // WorkbookProperties must come before Sheets
        using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(b, true))
        {
            var workbook = doc.WorkbookPart!.Workbook!;
            var properties = workbook.WorkbookProperties!;
            properties.Remove();
            workbook.InsertAt(properties, 0);
        }

        var output = Path.Combine(_testDir, "merged.xlsx");
        var result = _handler.MergeDocuments(new[] { a, b }, output);

        Assert.False(result.Success);
        Assert.Contains("date", result.Message, StringComparison.OrdinalIgnoreCase);
        Assert.False(File.Exists(output));
    }

    [Theory]
    [InlineData("SUM(Table1[Amount])")]
    [InlineData("'[1]Sheet1'!A1")]
    [InlineData("TaxRate*2")]
    public void MergeDocuments_FormulaThatNeedsTablesNamesOrExternalLinks_Fails(string formula)
    {
        var a = MakeBook("a.xlsx", ("One", new[] { new[] { "1" } }));
        var b = MakeBook("b.xlsx", ("Two", new[] { new[] { "2" } }));
        using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(b, true))
        {
            var workbook = doc.WorkbookPart!.Workbook!;
            workbook.Append(new DocumentFormat.OpenXml.Spreadsheet.DefinedNames(
                new DocumentFormat.OpenXml.Spreadsheet.DefinedName("0.2") { Name = "TaxRate" }));
            doc.WorkbookPart.WorksheetParts.First().Worksheet!
                .Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().First().CellFormula =
                new DocumentFormat.OpenXml.Spreadsheet.CellFormula(formula);
        }

        var output = Path.Combine(_testDir, "merged.xlsx");
        var result = _handler.MergeDocuments(new[] { a, b }, output);

        Assert.False(result.Success);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void MergeDocuments_KeepsHiddenSheetsHiddenAndColumnWidths()
    {
        var a = MakeBook("a.xlsx", ("One", new[] { new[] { "1" } }));
        var b = MakeBook("b.xlsx", ("Two", new[] { new[] { "2" } }));
        using (var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(b, true))
        {
            var workbookPart = doc.WorkbookPart!;
            workbookPart.Workbook!.Sheets!.Elements<DocumentFormat.OpenXml.Spreadsheet.Sheet>().Single().State =
                DocumentFormat.OpenXml.Spreadsheet.SheetStateValues.Hidden;
            var worksheet = workbookPart.WorksheetParts.First().Worksheet!;
            worksheet.InsertAt(new DocumentFormat.OpenXml.Spreadsheet.Columns(
                new DocumentFormat.OpenXml.Spreadsheet.Column
                {
                    Min = 1, Max = 1, Width = 40, CustomWidth = true, Style = 3
                }), 0);
        }

        var output = Path.Combine(_testDir, "merged.xlsx");
        Assert.True(_handler.MergeDocuments(new[] { a, b }, output).Success);

        using var merged = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(output, false);
        var two = merged.WorkbookPart!.Workbook!.Sheets!.Elements<DocumentFormat.OpenXml.Spreadsheet.Sheet>()
            .Single(s => s.Name == "Two");
        Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.SheetStateValues.Hidden, two.State!.Value);
        var column = ((DocumentFormat.OpenXml.Packaging.WorksheetPart)merged.WorkbookPart.GetPartById(two.Id!.Value!))
            .Worksheet!.Descendants<DocumentFormat.OpenXml.Spreadsheet.Column>().Single();
        Assert.Equal(40d, column.Width!.Value);
        Assert.Null(column.Style);
        AssertValid(output);
    }
}
