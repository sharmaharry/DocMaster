namespace DocMaster.Common;

/// <summary>
/// Checks shared by operations that read one file and write another.
/// </summary>
internal static class PathGuard
{
    public static DocumentResult? Check(string inputPath, string outputPath)
    {
        if (string.IsNullOrWhiteSpace(inputPath) || string.IsNullOrWhiteSpace(outputPath))
            return DocumentResult.Fail("Both an input and an output path are required.");

        var comparison = OperatingSystem.IsWindows()
            ? StringComparison.OrdinalIgnoreCase
            : StringComparison.Ordinal;
        try
        {
            if (string.Equals(Path.GetFullPath(inputPath), Path.GetFullPath(outputPath), comparison))
                return DocumentResult.Fail("The output path must differ from the input path.");
        }
        catch (Exception ex)
        {
            return DocumentResult.Fail($"Invalid path: {ex.Message}");
        }

        return null;
    }
}
