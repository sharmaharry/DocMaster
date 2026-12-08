using PdfSharp.Fonts;

namespace DocMaster.Pdf;

/// <summary>
/// Finds installed TrueType fonts for PDFsharp. A requested family is matched by file name;
/// otherwise a common sans-serif, serif or monospace font is used instead.
/// </summary>
internal sealed class SystemFontResolver : IFontResolver
{
    private static readonly string[] Sans = { "arial", "liberationsans-regular", "dejavusans" };
    private static readonly string[] Serif = { "times", "times new roman", "liberationserif-regular", "dejavuserif" };
    private static readonly string[] Mono = { "cour", "courier new", "liberationmono-regular", "dejavusansmono" };

    private static readonly Lazy<Dictionary<string, string>> Fonts = new(FindFonts);

    /// <summary>
    /// Register as the fallback resolver, leaving any resolver set by the application in charge.
    /// </summary>
    public static void Register() => GlobalFontSettings.FallbackFontResolver ??= new SystemFontResolver();

    public FontResolverInfo? ResolveTypeface(string familyName, bool isBold, bool isItalic)
    {
        var name = familyName.ToLowerInvariant();
        var substitutes = name.StartsWith("courier") ? Mono : name.StartsWith("times") ? Serif : Sans;
        var face = new[] { name, name.Replace(" ", "") }
            .Concat(substitutes)
            .Concat(Sans)
            .FirstOrDefault(Fonts.Value.ContainsKey);

        // Only regular faces are looked up, so bold and italic are simulated
        return face == null ? null : new FontResolverInfo(face, isBold, isItalic);
    }

    public byte[]? GetFont(string faceName) =>
        Fonts.Value.TryGetValue(faceName, out var path) ? File.ReadAllBytes(path) : null;

    private static Dictionary<string, string> FindFonts()
    {
        var home = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        var directories = new[]
        {
            Environment.GetFolderPath(Environment.SpecialFolder.Fonts),
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "Microsoft", "Windows", "Fonts"),
            "/usr/share/fonts",
            "/usr/local/share/fonts",
            Path.Combine(home, ".fonts"),
            "/System/Library/Fonts",
            "/Library/Fonts"
        };

        var options = new EnumerationOptions { RecurseSubdirectories = true, IgnoreInaccessible = true };
        var fonts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var directory in directories.Where(Directory.Exists))
        {
            foreach (var file in Directory.EnumerateFiles(directory, "*", options))
            {
                if (Path.GetExtension(file).Equals(".ttf", StringComparison.OrdinalIgnoreCase))
                    fonts.TryAdd(Path.GetFileNameWithoutExtension(file), file);
            }
        }

        return fonts;
    }
}
