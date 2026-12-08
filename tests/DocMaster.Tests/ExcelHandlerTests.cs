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
}
