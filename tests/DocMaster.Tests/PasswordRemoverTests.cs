using DocMaster.Common;
using DocMaster.Security;

namespace DocMaster.Tests;

public class PasswordRemoverTests : IDisposable
{
    private readonly PasswordRemover _remover = new();
    private readonly string _testDir;

    public PasswordRemoverTests()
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
    public void IsProtected_ReturnsFalseForUnprotectedDocx()
    {
        var path = Path.Combine(_testDir, "unprotected.docx");
        new DocMaster.Word.WordHandler().CreateEmpty(path);

        Assert.False(_remover.IsProtected(path));
    }

    [Fact]
    public void IsProtected_ReturnsFalseForUnprotectedXlsx()
    {
        var path = Path.Combine(_testDir, "unprotected.xlsx");
        new DocMaster.Excel.ExcelHandler().CreateEmpty(path);

        Assert.False(_remover.IsProtected(path));
    }

    [Fact]
    public void IsProtected_ReturnsFalseForUnprotectedPptx()
    {
        var path = Path.Combine(_testDir, "unprotected.pptx");
        new DocMaster.PowerPoint.PowerPointHandler().CreateEmpty(path);

        Assert.False(_remover.IsProtected(path));
    }

    [Fact]
    public void IsProtected_ReturnsFalseForUnprotectedPdf()
    {
        var path = Path.Combine(_testDir, "unprotected.pdf");
        new DocMaster.Pdf.PdfHandler().CreateEmpty(path);

        Assert.False(_remover.IsProtected(path));
    }

    [Fact]
    public void GetProtectionInfo_ReturnsInfoForDocx()
    {
        var path = Path.Combine(_testDir, "info.docx");
        new DocMaster.Word.WordHandler().CreateEmpty(path);

        var info = _remover.GetProtectionInfo(path);

        Assert.Equal(DocumentType.Docx, info.DocumentType);
        Assert.False(info.IsProtected);
    }

    [Fact]
    public void GetProtectionInfo_ReturnsInfoForXlsx()
    {
        var path = Path.Combine(_testDir, "info.xlsx");
        new DocMaster.Excel.ExcelHandler().CreateEmpty(path);

        var info = _remover.GetProtectionInfo(path);

        Assert.Equal(DocumentType.Xlsx, info.DocumentType);
        Assert.False(info.IsProtected);
    }

    [Fact]
    public void GetProtectionInfo_ReturnsInfoForPptx()
    {
        var path = Path.Combine(_testDir, "info.pptx");
        new DocMaster.PowerPoint.PowerPointHandler().CreateEmpty(path);

        var info = _remover.GetProtectionInfo(path);

        Assert.Equal(DocumentType.Pptx, info.DocumentType);
        Assert.False(info.IsProtected);
    }

    [Fact]
    public void GetProtectionInfo_ReturnsInfoForPdf()
    {
        var path = Path.Combine(_testDir, "info.pdf");
        new DocMaster.Pdf.PdfHandler().CreateEmpty(path);

        var info = _remover.GetProtectionInfo(path);

        Assert.Equal(DocumentType.Pdf, info.DocumentType);
        Assert.False(info.IsProtected);
    }

    [Fact]
    public void RemoveEditingRestrictions_WorksForUnprotectedDocx()
    {
        var inputPath = Path.Combine(_testDir, "input.docx");
        var outputPath = Path.Combine(_testDir, "output.docx");
        new DocMaster.Word.WordHandler().CreateWithContent(inputPath, "Content", new DocMaster.Word.WordDocumentOptions { Title = "Title" });

        var result = _remover.RemoveEditingRestrictions(inputPath, outputPath);

        Assert.True(result.Success);
        Assert.True(File.Exists(outputPath));
    }

    [Fact]
    public void RemoveEditingRestrictions_WorksForUnprotectedXlsx()
    {
        var inputPath = Path.Combine(_testDir, "input.xlsx");
        var outputPath = Path.Combine(_testDir, "output.xlsx");
        new DocMaster.Excel.ExcelHandler().CreateEmpty(inputPath);

        var result = _remover.RemoveEditingRestrictions(inputPath, outputPath);

        Assert.True(result.Success);
        Assert.True(File.Exists(outputPath));
    }

    [Fact]
    public void RemoveEditingRestrictions_WorksForUnprotectedPptx()
    {
        var inputPath = Path.Combine(_testDir, "input.pptx");
        var outputPath = Path.Combine(_testDir, "output.pptx");
        new DocMaster.PowerPoint.PowerPointHandler().CreateEmpty(inputPath);

        var result = _remover.RemoveEditingRestrictions(inputPath, outputPath);

        Assert.True(result.Success);
        Assert.True(File.Exists(outputPath));
    }

    [Fact]
    public void ScanDirectory_ReturnsOnlyProtectedDocuments()
    {
        var docxPath = Path.Combine(_testDir, "scan.docx");
        var xlsxPath = Path.Combine(_testDir, "scan.xlsx");
        new DocMaster.Word.WordHandler().CreateEmpty(docxPath);
        new DocMaster.Excel.ExcelHandler().CreateEmpty(xlsxPath);

        using (var doc = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(docxPath, true))
        {
            var main = doc.MainDocumentPart!;
            var part = main.DocumentSettingsPart
                ?? main.AddNewPart<DocumentFormat.OpenXml.Packaging.DocumentSettingsPart>();
            part.Settings ??= new DocumentFormat.OpenXml.Wordprocessing.Settings();
            part.Settings.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.DocumentProtection());
            part.Settings.Save();
        }

        var results = _remover.ScanDirectory(_testDir);

        var result = Assert.Single(results);
        Assert.Equal(docxPath, result.FilePath);
    }

    [Fact]
    public void IsProtected_ThrowsForUnsupportedType()
    {
        var path = Path.Combine(_testDir, "unsupported.xyz");
        File.WriteAllText(path, "data");

        Assert.Throws<NotSupportedException>(() => _remover.IsProtected(path));
    }
}
