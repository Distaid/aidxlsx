using System.Globalization;
using System.Text;
using System.Text.Json;
using Aid.Xlsx.Calculation;
using Aid.Xlsx.Infrastructure.Utilities;
using Aid.Xlsx.Model.Grid.Cells;
using Aid.Xlsx.Model.Grid.Ranges;
using Aid.Xlsx.Model.Workbooks;
using Aid.Xlsx.Model.Worksheets;

namespace Aid.Xlsx.Conversion;

/// <summary>
/// Reads a JSON array of objects into a worksheet and writes a worksheet as an array of
/// objects with one property per column.
/// </summary>
/// <remarks>
/// <para>
/// Reading expects a document whose root is an array. Every element must be a JSON object.
/// The union of the property names becomes the header row, in order of first appearance. A
/// property that is absent from an element leaves a blank cell, and a later element may add a
/// new column.
/// </para>
/// <para>
/// Object and array values are written as their raw JSON text. The whole document is parsed
/// with <see cref="JsonDocument"/>, so the input must fit in memory.
/// </para>
/// </remarks>
public static class JsonSheetConverter
{
    /// <summary>
    /// Reads a JSON array of objects from a reader into a new workbook with one worksheet.
    /// </summary>
    /// <param name="source">JSON text to read. The reader is not disposed.</param>
    /// <param name="sheetName">Name of the created worksheet.</param>
    /// <param name="options">Parsing and header options.</param>
    /// <returns>A new workbook that the caller disposes.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="source"/> is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException"><paramref name="sheetName"/> is empty or invalid, or the options are invalid.</exception>
    /// <exception cref="InvalidDataException">The JSON is malformed, its root is not an array, an element is not an object, or the data exceeds worksheet limits.</exception>
    public static XlsxWorkbook ToXlsx(TextReader source, string sheetName, JsonSheetOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        JsonSheetOptions validated = Validate(options);

        return ReadWorkbook(source.ReadToEnd(), sheetName, validated);
    }

    /// <summary>
    /// Converts a JSON stream to an XLSX stream.
    /// </summary>
    /// <remarks>Both streams remain open and the destination is not rewound.</remarks>
    /// <exception cref="ArgumentNullException">A stream is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException">A stream cannot be read or written, both arguments are the same stream, or the options are invalid.</exception>
    /// <exception cref="InvalidDataException">The JSON is malformed or the data exceeds worksheet limits.</exception>
    public static void ToXlsx(Stream source, Stream destination, JsonSheetOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(destination);
        if (!source.CanRead)
            throw new ArgumentException("The source stream must be readable.", nameof(source));
        if (!destination.CanWrite || ReferenceEquals(source, destination))
            throw new ArgumentException("The destination must be a different writable stream.", nameof(destination));

        JsonSheetOptions validated = Validate(options);
        using var reader = new StreamReader(source, validated.Encoding, detectEncodingFromByteOrderMarks: true, bufferSize: 1024, leaveOpen: true);
        using XlsxWorkbook workbook = ReadWorkbook(reader.ReadToEnd(), "Sheet1", validated);
        using var buffer = new MemoryStream();
        workbook.SaveAs(buffer);
        buffer.Position = 0;
        buffer.CopyTo(destination);
        if (destination.CanSeek)
            destination.SetLength(destination.Position);
    }

    /// <summary>
    /// Converts a JSON file to an XLSX file with the same base name in the same directory.
    /// </summary>
    /// <remarks>Replaces an existing destination after the conversion succeeds.</remarks>
    /// <exception cref="ArgumentException">The path is empty.</exception>
    /// <exception cref="FileNotFoundException">The source file does not exist.</exception>
    /// <exception cref="InvalidDataException">The JSON is malformed or the data exceeds worksheet limits.</exception>
    public static void ToXlsx(string sourcePath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourcePath);
        ToXlsx(sourcePath, Path.ChangeExtension(sourcePath, ".xlsx"), options: null);
    }

    /// <summary>
    /// Converts a JSON file to an XLSX file. The sheet is named after the source file.
    /// </summary>
    /// <remarks>Replaces an existing destination after the conversion succeeds.</remarks>
    /// <exception cref="ArgumentException">A path is empty or both paths point to the same file.</exception>
    /// <exception cref="FileNotFoundException">The source file does not exist.</exception>
    /// <exception cref="InvalidDataException">The JSON is malformed or the data exceeds worksheet limits.</exception>
    public static void ToXlsx(string sourcePath, string destinationPath, JsonSheetOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourcePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        ConversionPaths.EnsureDifferentFiles(sourcePath, destinationPath);

        JsonSheetOptions validated = Validate(options);
        var json = File.ReadAllText(sourcePath, validated.Encoding);
        using XlsxWorkbook workbook = ReadWorkbook(json, ConversionPaths.GetSheetName(sourcePath), validated);
        using var buffer = new MemoryStream();
        workbook.SaveAs(buffer);
        buffer.Position = 0;
        using FileStream destination = File.Create(destinationPath);
        buffer.CopyTo(destination);
    }

    /// <summary>
    /// Writes the used cells of a worksheet as a JSON array of objects.
    /// </summary>
    /// <param name="worksheet">Worksheet to write.</param>
    /// <param name="destination">Text destination. The writer is not disposed.</param>
    /// <param name="options">Header, null, and formatting options.</param>
    /// <exception cref="ArgumentNullException">An argument is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException">The options are invalid.</exception>
    public static void ToJson(IXlsxWorksheet worksheet, TextWriter destination, JsonSheetOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(worksheet);
        ArgumentNullException.ThrowIfNull(destination);
        JsonSheetOptions validated = Validate(options);

        WriteWorksheet(worksheet, destination, validated);
    }

    /// <summary>
    /// Writes the used cells of a worksheet to a JSON file.
    /// </summary>
    /// <exception cref="ArgumentNullException">An argument is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException">A path is empty or the options are invalid.</exception>
    public static void ToJson(IXlsxWorksheet worksheet, string destinationPath, JsonSheetOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(worksheet);
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        JsonSheetOptions validated = Validate(options);

        using var writer = new StreamWriter(destinationPath, append: false, validated.Encoding);
        WriteWorksheet(worksheet, writer, validated);
    }

    /// <summary>
    /// Reads an XLSX file and writes one worksheet as a JSON file.
    /// </summary>
    /// <param name="sourcePath">Workbook to read.</param>
    /// <param name="destinationPath">JSON file to write.</param>
    /// <param name="sheetName">Worksheet name; when <see langword="null"/>, the first worksheet is used.</param>
    /// <param name="options">Header, null, and formatting options.</param>
    /// <exception cref="ArgumentException">A path is empty, both paths point to the same file, or the options are invalid.</exception>
    /// <exception cref="FileNotFoundException">The source file does not exist.</exception>
    public static void ToJson(string sourcePath, string destinationPath, string? sheetName = null, JsonSheetOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourcePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        ConversionPaths.EnsureDifferentFiles(sourcePath, destinationPath);
        JsonSheetOptions validated = Validate(options);

        using var workbook = new XlsxWorkbook(sourcePath);
        IXlsxWorksheet worksheet = sheetName is null ? workbook.Worksheet(1) : workbook.Worksheet(sheetName);
        using var writer = new StreamWriter(destinationPath, append: false, validated.Encoding);
        WriteWorksheet(worksheet, writer, validated);
    }

    private static JsonSheetOptions Validate(JsonSheetOptions? options)
    {
        JsonSheetOptions validated = options ?? new JsonSheetOptions();
        if (validated.Culture is null)
            throw new ArgumentException("The culture cannot be null.", nameof(options));
        if (validated.Encoding is null)
            throw new ArgumentException("The encoding cannot be null.", nameof(options));

        return validated;
    }

    private static XlsxWorkbook ReadWorkbook(string json, string sheetName, JsonSheetOptions options)
    {
        JsonDocument document;
        try
        {
            document = JsonDocument.Parse(json, new JsonDocumentOptions
            {
                AllowTrailingCommas = true,
                CommentHandling = JsonCommentHandling.Skip,
            });
        }
        catch (JsonException ex)
        {
            throw new InvalidDataException("The JSON is malformed.", ex);
        }

        using (document)
        {
            JsonElement root = document.RootElement;
            if (root.ValueKind != JsonValueKind.Array)
                throw new InvalidDataException("The JSON root must be an array of objects.");

            var propertyIndexes = new Dictionary<string, int>(StringComparer.Ordinal);
            var propertyNames = new List<string>();
            var elementCount = 0;
            foreach (JsonElement element in root.EnumerateArray())
            {
                elementCount++;
                if (element.ValueKind != JsonValueKind.Object)
                    throw new InvalidDataException("Every element of the JSON array must be an object.");
                foreach (JsonProperty property in element.EnumerateObject())
                {
                    if (propertyIndexes.ContainsKey(property.Name))
                        continue;
                    propertyIndexes.Add(property.Name, propertyNames.Count);
                    propertyNames.Add(property.Name);
                }
            }

            if (propertyNames.Count > XlsxHelper.MaxColumnNumber)
                throw new InvalidDataException($"The JSON has more than {XlsxHelper.MaxColumnNumber} properties.");
            if (elementCount >= XlsxHelper.MaxRowNumber)
                throw new InvalidDataException($"The JSON has more than {XlsxHelper.MaxRowNumber - 1} elements.");

            var workbook = new XlsxWorkbook();
            try
            {
                IXlsxWorksheet worksheet = workbook.Worksheets.Add(sheetName);
                for (var index = 0; index < propertyNames.Count; index++)
                    worksheet.Cell(1, index + 1).Value = propertyNames[index];
                if (options.StyleHeaderRow && propertyNames.Count > 0)
                    worksheet.Range(1, 1, 1, propertyNames.Count).Style.Font.Bold = true;

                var row = 2;
                foreach (JsonElement element in root.EnumerateArray())
                {
                    foreach (JsonProperty property in element.EnumerateObject())
                    {
                        var column = propertyIndexes[property.Name] + 1;
                        worksheet.Cell(row, column).Value = ParseElement(property.Value, options);
                    }

                    row++;
                }

                return workbook;
            }
            catch
            {
                workbook.Dispose();
                throw;
            }
        }
    }

    private static XlsxCellValue ParseElement(JsonElement element, JsonSheetOptions options)
    {
        switch (element.ValueKind)
        {
            case JsonValueKind.String:
                var text = element.GetString() ?? string.Empty;
                if (options.ParseDateTimes
                    && DateTime.TryParse(text, options.Culture, DateTimeStyles.None, out DateTime dateTime))
                    return dateTime;
                return text;
            case JsonValueKind.Number:
                return element.TryGetDouble(out var number) ? number : element.GetRawText();
            case JsonValueKind.True:
                return true;
            case JsonValueKind.False:
                return false;
            case JsonValueKind.Null:
            case JsonValueKind.Undefined:
                return Blank.Value;
            default:
                return element.GetRawText();
        }
    }

    private static void WriteWorksheet(IXlsxWorksheet worksheet, TextWriter destination, JsonSheetOptions options)
    {
        IXlsxRange? usedRange = worksheet.RangeUsed();
        if (usedRange is null)
        {
            destination.Write("[]");
            return;
        }

        var firstRow = usedRange.FirstCell().Address.RowNumber;
        var lastRow = usedRange.LastCell().Address.RowNumber;
        var firstColumn = usedRange.FirstCell().Address.ColumnNumber;
        var lastColumn = usedRange.LastCell().Address.ColumnNumber;
        var columnCount = lastColumn - firstColumn + 1;

        var propertyNames = new string[columnCount];
        for (var index = 0; index < columnCount; index++)
        {
            var header = options.HasHeaderRow
                ? worksheet.Cell(firstRow, firstColumn + index).GetText()
                : string.Empty;
            propertyNames[index] = string.IsNullOrWhiteSpace(header)
                ? "Column" + (index + 1).ToString(CultureInfo.InvariantCulture)
                : header;
        }

        if (options.UniquePropertyNames)
            MakePropertyNamesUnique(propertyNames);

        var firstDataRow = options.HasHeaderRow ? firstRow + 1 : firstRow;

        using var buffer = new MemoryStream();
        using (var writer = new Utf8JsonWriter(buffer, new JsonWriterOptions { Indented = options.WriteIndented }))
        {
            writer.WriteStartArray();
            for (var row = firstDataRow; row <= lastRow; row++)
            {
                writer.WriteStartObject();
                for (var index = 0; index < columnCount; index++)
                {
                    IXlsxCell cell = worksheet.Cell(row, firstColumn + index);
                    if (cell.DataType == XlsxDataType.Blank && !options.WriteNulls)
                        continue;

                    writer.WritePropertyName(propertyNames[index]);
                    WriteCellValue(writer, cell, options);
                }

                writer.WriteEndObject();
            }

            writer.WriteEndArray();
        }

        destination.Write(Encoding.UTF8.GetString(buffer.GetBuffer(), 0, (int)buffer.Length));
    }

    private static void WriteCellValue(Utf8JsonWriter writer, IXlsxCell cell, JsonSheetOptions options)
    {
        XlsxCellValue value = cell.Value;
        switch (cell.DataType)
        {
            case XlsxDataType.Blank:
                writer.WriteNullValue();
                break;
            case XlsxDataType.Boolean:
                writer.WriteBooleanValue(value.GetBoolean());
                break;
            case XlsxDataType.Number:
                writer.WriteNumberValue(value.GetNumber());
                break;
            case XlsxDataType.DateTime:
                writer.WriteStringValue(FormatDateTime(value.GetDateTime()));
                break;
            case XlsxDataType.TimeSpan:
                writer.WriteStringValue(value.GetTimeSpan().ToString("c", CultureInfo.InvariantCulture));
                break;
            case XlsxDataType.Error:
                writer.WriteStringValue(cell.GetFormattedString(options.Culture));
                break;
            default:
                writer.WriteStringValue(value.GetText());
                break;
        }
    }

    private static string FormatDateTime(DateTime dateTime)
    {
        return dateTime.TimeOfDay == TimeSpan.Zero
            ? dateTime.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
            : dateTime.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);
    }

    private static void MakePropertyNamesUnique(string[] propertyNames)
    {
        var counts = new Dictionary<string, int>(StringComparer.Ordinal);
        for (var index = 0; index < propertyNames.Length; index++)
        {
            var name = propertyNames[index];
            if (!counts.TryGetValue(name, out var count))
            {
                counts.Add(name, 1);
                continue;
            }

            count++;
            counts[name] = count;
            var candidate = name + "_" + count.ToString(CultureInfo.InvariantCulture);
            while (counts.ContainsKey(candidate))
            {
                count++;
                counts[name] = count;
                candidate = name + "_" + count.ToString(CultureInfo.InvariantCulture);
            }

            counts.Add(candidate, 1);
            propertyNames[index] = candidate;
        }
    }
}
