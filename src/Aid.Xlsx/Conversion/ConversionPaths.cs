using System.Text;

namespace Aid.Xlsx.Conversion;

/// <summary>
/// File-system helpers shared by the text converters.
/// </summary>
internal static class ConversionPaths
{
    internal static void EnsureDifferentFiles(string sourcePath, string destinationPath)
    {
        StringComparison comparison = OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        if (string.Equals(Path.GetFullPath(sourcePath), Path.GetFullPath(destinationPath), comparison))
            throw new ArgumentException("The source and destination must be different files.", nameof(destinationPath));
    }

    /// <summary>
    /// Derives a sheet name from a file name: removes characters Excel forbids, trims
    /// apostrophes and spaces, limits the length to 31 characters, and falls back to
    /// <c>Sheet1</c>.
    /// </summary>
    internal static string GetSheetName(string sourcePath)
    {
        var name = Path.GetFileNameWithoutExtension(sourcePath);
        var builder = new StringBuilder(name.Length);
        foreach (var ch in name)
        {
            if (ch is '[' or ']' or ':' or '*' or '?' or '/' or '\\' or '\'')
                continue;
            builder.Append(ch);
        }

        var sanitized = builder.ToString().Trim('\'', ' ');
        if (sanitized.Length == 0)
            return "Sheet1";
        return sanitized.Length <= 31 ? sanitized : sanitized[..31];
    }
}
