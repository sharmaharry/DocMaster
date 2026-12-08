using DocumentFormat.OpenXml;
using S = DocumentFormat.OpenXml.Spreadsheet;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace DocMaster.Common;

/// <summary>
/// Shared find and replace logic.
/// </summary>
internal static class TextReplacer
{
    public static DocumentResult? Validate(string inputPath, string outputPath, string find)
    {
        if (string.IsNullOrEmpty(find))
            return DocumentResult.Fail("The text to find cannot be empty.");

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

    public static DocumentResult Success(int count, string find, string outputPath) =>
        DocumentResult.Ok($"Replaced {count} occurrence(s) of '{find}'.", outputPath);

    /// <summary>
    /// Replace matches in a paragraph, never matching across a boundary such as a tab or line break.
    /// </summary>
    public static int ReplaceInParagraph(
        IEnumerable<OpenXmlElement> content,
        Func<OpenXmlElement, bool> isText,
        Func<OpenXmlElement, bool> isBoundary,
        string find,
        string replace)
    {
        var count = 0;
        var segments = new List<OpenXmlLeafTextElement>();
        foreach (var element in content)
        {
            if (isBoundary(element))
            {
                count += Replace(segments, find, replace);
                segments.Clear();
            }
            else if (isText(element))
            {
                segments.Add((OpenXmlLeafTextElement)element);
            }
        }

        return count + Replace(segments, find, replace);
    }

    /// <summary>
    /// Replace matches in the combined text of the segments. A match that spans segments
    /// is written into the first one, so it takes that segment's formatting.
    /// </summary>
    public static int Replace(IReadOnlyList<OpenXmlLeafTextElement> segments, string find, string replace)
    {
        var starts = new int[segments.Count];
        var length = 0;
        for (var i = 0; i < segments.Count; i++)
        {
            starts[i] = length;
            length += segments[i].Text.Length;
        }

        var text = string.Concat(segments.Select(s => s.Text));
        var matches = new List<int>();
        for (var at = text.IndexOf(find, StringComparison.Ordinal);
             at >= 0;
             at = text.IndexOf(find, at + find.Length, StringComparison.Ordinal))
        {
            matches.Add(at);
        }

        // Last match first, so the offsets of earlier matches stay valid
        for (var m = matches.Count - 1; m >= 0; m--)
        {
            var start = matches[m];
            var end = start + find.Length;
            var first = Array.FindLastIndex(starts, s => s <= start);
            var last = Array.FindLastIndex(starts, s => s < end);
            var head = segments[first].Text[..(start - starts[first])];

            if (first == last)
            {
                Set(segments[first], head + replace + segments[first].Text[(end - starts[first])..]);
                continue;
            }

            Set(segments[first], head + replace);
            for (var i = first + 1; i < last; i++)
                Set(segments[i], string.Empty);
            Set(segments[last], segments[last].Text[(end - starts[last])..]);
        }

        return matches.Count;
    }

    private static void Set(OpenXmlLeafTextElement element, string value)
    {
        element.Text = value;

        // Without this, leading and trailing spaces are dropped
        if (element is W.Text word) word.Space = SpaceProcessingModeValues.Preserve;
        if (element is S.Text cell) cell.Space = SpaceProcessingModeValues.Preserve;
    }
}
