using System.Globalization;
using System.Text;

namespace Aid.Xlsx.Conversion;

/// <summary>
/// Options for reading a JSON array of objects into a worksheet and for writing a worksheet
/// as JSON.
/// </summary>
public sealed class JsonSheetOptions
{
    /// <summary>
    /// Indent the generated JSON. The default is <see langword="true"/>.
    /// </summary>
    public bool WriteIndented { get; set; } = true;

    /// <summary>
    /// When writing, use the first row of the used range as property names. When
    /// <see langword="false"/>, properties are named <c>Column1</c>, <c>Column2</c>, and so
    /// on, and the first row is data. The default is <see langword="true"/>.
    /// </summary>
    public bool HasHeaderRow { get; set; } = true;

    /// <summary>
    /// Write blank cells as JSON <c>null</c>. When <see langword="false"/>, the property is
    /// omitted. The default is <see langword="true"/>.
    /// </summary>
    public bool WriteNulls { get; set; } = true;

    /// <summary>
    /// Resolve duplicate property names by appending <c>_2</c>, <c>_3</c>, and so on. The
    /// default is <see langword="true"/>.
    /// </summary>
    public bool UniquePropertyNames { get; set; } = true;

    /// <summary>
    /// Parse date and time strings with <see cref="Culture"/> when reading. The default is
    /// <see langword="false"/>; strings stay text.
    /// </summary>
    public bool ParseDateTimes { get; set; }

    /// <summary>
    /// Make the generated property-name row bold when reading. The default is
    /// <see langword="true"/>.
    /// </summary>
    public bool StyleHeaderRow { get; set; } = true;

    /// <summary>
    /// Culture used to parse date and time strings and to format error cells. The default is
    /// <see cref="CultureInfo.InvariantCulture"/>.
    /// </summary>
    public CultureInfo Culture { get; set; } = CultureInfo.InvariantCulture;

    /// <summary>
    /// Encoding used by the file-based overloads. The default is UTF-8 without a byte order
    /// mark.
    /// </summary>
    public Encoding Encoding { get; set; } = new UTF8Encoding(false);
}
