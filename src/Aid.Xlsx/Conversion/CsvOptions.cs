using System.Globalization;
using System.Text;

namespace Aid.Xlsx.Conversion;

/// <summary>
/// Options for reading delimited text files into a workbook and for writing a worksheet as
/// delimited text.
/// </summary>
public sealed class CsvOptions
{
    /// <summary>
    /// Field separator. The default is a comma; use <c>'\t'</c> for tab-separated files.
    /// </summary>
    public char Delimiter { get; set; } = ',';

    /// <summary>
    /// Character used to quote fields that contain the delimiter, the quote character, or a
    /// line break. The default is a double quote.
    /// </summary>
    public char Quote { get; set; } = '"';

    /// <summary>
    /// Treat the first record as a header row. Header cells are always written as text and can
    /// be styled with <see cref="StyleHeaderRow"/>. The default is <see langword="true"/>.
    /// </summary>
    public bool HasHeaderRow { get; set; } = true;

    /// <summary>
    /// Recognize numbers and <c>true</c>/<c>false</c> values when reading. Values with leading
    /// zeros stay text so identifiers are not damaged. The default is <see langword="true"/>.
    /// </summary>
    public bool DetectTypes { get; set; } = true;

    /// <summary>
    /// Recognize dates with <see cref="Culture"/> when reading. The default is
    /// <see langword="false"/> because date-like identifiers are common in delimited files.
    /// </summary>
    public bool ParseDateTimes { get; set; }

    /// <summary>
    /// Remove leading and trailing whitespace from every field when reading. The default is
    /// <see langword="true"/>.
    /// </summary>
    public bool TrimValues { get; set; } = true;

    /// <summary>
    /// Make header cells bold when reading. The default is <see langword="true"/>.
    /// </summary>
    public bool StyleHeaderRow { get; set; } = true;

    /// <summary>
    /// Write the display text of every cell, applying its number format, instead of the typed
    /// value. The default is <see langword="false"/>.
    /// </summary>
    public bool UseFormattedValues { get; set; }

    /// <summary>
    /// Culture used to parse and format values. The default is
    /// <see cref="CultureInfo.InvariantCulture"/>.
    /// </summary>
    public CultureInfo Culture { get; set; } = CultureInfo.InvariantCulture;

    /// <summary>
    /// Encoding used by the file-based overloads. The default is UTF-8 without a byte order
    /// mark. The reader also accepts a byte order mark at the start of a file.
    /// </summary>
    public Encoding Encoding { get; set; } = new UTF8Encoding(false);

    /// <summary>
    /// Format used when writing a <see cref="DateTime"/> value. The default is
    /// <c>yyyy-MM-dd HH:mm:ss</c>; when the time is midnight, the date alone is written.
    /// </summary>
    public string DateTimeFormat { get; set; } = "yyyy-MM-dd HH:mm:ss";
}
