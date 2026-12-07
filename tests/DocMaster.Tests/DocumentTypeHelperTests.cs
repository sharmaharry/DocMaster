using DocMaster.Common;

namespace DocMaster.Tests;

public class DocumentTypeHelperTests
{
    [Theory]
    [InlineData("file.docx", DocumentType.Docx)]
    [InlineData("file.docm", DocumentType.Docm)]
    [InlineData("file.xlsx", DocumentType.Xlsx)]
    [InlineData("file.xlsm", DocumentType.Xlsm)]
    [InlineData("file.pptx", DocumentType.Pptx)]
    [InlineData("file.csv", DocumentType.Csv)]
    [InlineData("file.tsv", DocumentType.Tsv)]
    [InlineData("file.pdf", DocumentType.Pdf)]
    [InlineData("file.unknown", DocumentType.Unknown)]
    [InlineData("file", DocumentType.Unknown)]
    public void FromExtension_ReturnsCorrectType(string filePath, DocumentType expected)
    {
        Assert.Equal(expected, DocumentTypeHelper.FromExtension(filePath));
    }

    [Theory]
    [InlineData("FILE.DOCX", DocumentType.Docx)]
    [InlineData("FILE.PDF", DocumentType.Pdf)]
    [InlineData("file.Xlsx", DocumentType.Xlsx)]
    public void FromExtension_IsCaseInsensitive(string filePath, DocumentType expected)
    {
        Assert.Equal(expected, DocumentTypeHelper.FromExtension(filePath));
    }

    [Theory]
    [InlineData("file.docx", true)]
    [InlineData("file.pdf", true)]
    [InlineData("file.xlsx", true)]
    [InlineData("file.xyz", false)]
    [InlineData("file", false)]
    public void IsSupported_ReturnsCorrectValue(string filePath, bool expected)
    {
        Assert.Equal(expected, DocumentTypeHelper.IsSupported(filePath));
    }

    [Fact]
    public void SupportedExtensions_ContainsAllTypes()
    {
        var extensions = DocumentTypeHelper.SupportedExtensions;

        Assert.Contains(".docx", extensions);
        Assert.Contains(".xlsx", extensions);
        Assert.Contains(".pptx", extensions);
        Assert.Contains(".csv", extensions);
        Assert.Contains(".pdf", extensions);
    }
}
