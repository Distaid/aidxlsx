using System.Globalization;
using System.Text;
using Aid.Xlsx.Calculation;
using Aid.Xlsx.Conversion.Csv;
using Aid.Xlsx.Infrastructure.Utilities;
using Aid.Xlsx.Model.Grid.Cells;
using Aid.Xlsx.Model.Grid.Ranges;
using Aid.Xlsx.Model.Workbooks;
using Aid.Xlsx.Model.Worksheets;

namespace Aid.Xlsx.Conversion;

/// <summary>
/// Reads delimited text (CSV, TSV, or any single-character delimiter) into a workbook and
/// writes a worksheet as delimited text.
/// </summary>
/// <remarks>
/// <para>
/// Reading is streaming: each record is written to the worksheet as soon as it is parsed, so
/// large files do not have to fit in memory twice.
/// </para>
/// <para>
/// Quoted fields may contain the delimiter, the quote character (written twice), and line
/// breaks. The reader accepts both <c>\r\n</c> and <c>\n</c> record separators.
/// </para>
/// </remarks>
public static class CsvConverter
{
    /// <summary>
    /// Reads delimited text from a reader into a new workbook with one worksheet.
    /// </summary>
    /// <param name="source">Text to read. The reader is not disposed.</param>
    /// <param name="sheetName">Name of the created worksheet.</param>
    /// <param name="options">Delimiter, type detection, and formatting options.</param>
    /// <returns>A new workbook that the caller disposes.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="source"/> is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException"><paramref name="sheetName"/> is empty or invalid, or the options are invalid.</exception>
    /// <exception cref="InvalidDataException">The text is malformed or exceeds worksheet limits.</exception>
    public static XlsxWorkbook ToXlsx(TextReader source, string sheetName, CsvOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        CsvOptions validated = Validate(options);

        var workbook = new XlsxWorkbook();
        try
        {
            ReadIntoWorkbook(source, workbook, sheetName, validated);
            return workbook;
        }
        catch
        {
            workbook.Dispose();
            throw;
        }
    }

    /// <summary>
    /// Converts a delimited text stream to an XLSX stream.
    /// </summary>
    /// <remarks>Both streams remain open and the destination is not rewound.</remarks>
    /// <exception cref="ArgumentNullException">A stream is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException">A stream cannot be read or written, both arguments are the same stream, or the options are invalid.</exception>
    /// <exception cref="InvalidDataException">The text is malformed or exceeds worksheet limits.</exception>
    public static void ToXlsx(Stream source, Stream destination, CsvOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(destination);
        if (!source.CanRead)
            throw new ArgumentException("The source stream must be readable.", nameof(source));
        if (!destination.CanWrite || ReferenceEquals(source, destination))
            throw new ArgumentException("The destination must be a different writable stream.", nameof(destination));

        CsvOptions validated = Validate(options);
        using var reader = new StreamReader(source, validated.Encoding, detectEncodingFromByteOrderMarks: true, bufferSize: 1024, leaveOpen: true);
        using XlsxWorkbook workbook = ToXlsx(reader, "Sheet1", validated);
        using var buffer = new MemoryStream();
        workbook.SaveAs(buffer);
        buffer.Position = 0;
        buffer.CopyTo(destination);
        if (destination.CanSeek)
            destination.SetLength(destination.Position);
    }

    /// <summary>
    /// Converts a delimited text file to an XLSX file with the same base name in the same
    /// directory. A comma delimiter is used.
    /// </summary>
    /// <remarks>Replaces an existing destination after the conversion succeeds.</remarks>
    /// <exception cref="ArgumentException">The path is empty or the source and destination are the same file.</exception>
    /// <exception cref="FileNotFoundException">The source file does not exist.</exception>
    /// <exception cref="InvalidDataException">The text is malformed or exceeds worksheet limits.</exception>
    public static void ToXlsx(string sourcePath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourcePath);
        ToXlsx(sourcePath, Path.ChangeExtension(sourcePath, ".xlsx"), options: null);
    }

    /// <summary>
    /// Converts a delimited text file to an XLSX file. The sheet is named after the source file.
    /// </summary>
    /// <remarks>Replaces an existing destination after the conversion succeeds.</remarks>
    /// <exception cref="ArgumentException">A path is empty or both paths point to the same file.</exception>
    /// <exception cref="FileNotFoundException">The source file does not exist.</exception>
    /// <exception cref="InvalidDataException">The text is malformed or exceeds worksheet limits.</exception>
    public static void ToXlsx(string sourcePath, string destinationPath, CsvOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourcePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        EnsureDifferentFiles(sourcePath, destinationPath);

        CsvOptions validated = Validate(options);
        using var reader = new StreamReader(sourcePath, validated.Encoding, detectEncodingFromByteOrderMarks: true);
        using XlsxWorkbook workbook = ToXlsx(reader, GetSheetName(sourcePath), validated);
        SavePackage(workbook, destinationPath);
    }

    /// <summary>
    /// Writes the used cells of a worksheet as delimited text.
    /// </summary>
    /// <param name="worksheet">Worksheet to write.</param>
    /// <param name="destination">Text destination. The writer is not disposed.</param>
    /// <param name="options">Delimiter and formatting options.</param>
    /// <remarks>
    /// Blank cells are written as empty fields. Records end with <c>\n</c>. A formula cell is
    /// written with the value it currently returns.
    /// </remarks>
    /// <exception cref="ArgumentNullException">An argument is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException">The options are invalid or the writer cannot accept text.</exception>
    public static void ToCsv(IXlsxWorksheet worksheet, TextWriter destination, CsvOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(worksheet);
        ArgumentNullException.ThrowIfNull(destination);
        CsvOptions validated = Validate(options);

        WriteWorksheet(worksheet, destination, validated);
    }

    /// <summary>
    /// Writes the used cells of a worksheet to a delimited text file.
    /// </summary>
    /// <exception cref="ArgumentNullException">An argument is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException">A path is empty or the options are invalid.</exception>
    public static void ToCsv(IXlsxWorksheet worksheet, string destinationPath, CsvOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(worksheet);
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        CsvOptions validated = Validate(options);

        using var writer = new StreamWriter(destinationPath, append: false, validated.Encoding);
        WriteWorksheet(worksheet, writer, validated);
    }

    /// <summary>
    /// Reads an XLSX file and writes one worksheet to a delimited text file.
    /// </summary>
    /// <param name="sourcePath">Workbook to read.</param>
    /// <param name="destinationPath">Delimited text file to write.</param>
    /// <param name="sheetName">Worksheet name; when <see langword="null"/>, the first worksheet is used.</param>
    /// <param name="options">Delimiter and formatting options.</param>
    /// <exception cref="ArgumentException">A path is empty, both paths point to the same file, or the options are invalid.</exception>
    /// <exception cref="FileNotFoundException">The source file does not exist.</exception>
    public static void ToCsv(string sourcePath, string destinationPath, string? sheetName = null, CsvOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourcePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        EnsureDifferentFiles(sourcePath, destinationPath);
        CsvOptions validated = Validate(options);

        using var workbook = new XlsxWorkbook(sourcePath);
        IXlsxWorksheet worksheet = sheetName is null ? workbook.Worksheet(1) : workbook.Worksheet(sheetName);
        using var writer = new StreamWriter(destinationPath, append: false, validated.Encoding);
        WriteWorksheet(worksheet, writer, validated);
    }

    private static CsvOptions Validate(CsvOptions? options)
    {
        CsvOptions validated = options ?? new CsvOptions();
        if (validated.Delimiter is '\r' or '\n' or '\0')
            throw new ArgumentException("The delimiter cannot be a line break or a null character.", nameof(options));
        if (validated.Quote is '\r' or '\n' or '\0')
            throw new ArgumentException("The quote character cannot be a line break or a null character.", nameof(options));
        if (validated.Delimiter == validated.Quote)
            throw new ArgumentException("The delimiter and the quote character must differ.", nameof(options));
        if (validated.Culture is null)
            throw new ArgumentException("The culture cannot be null.", nameof(options));
        if (validated.Encoding is null)
            throw new ArgumentException("The encoding cannot be null.", nameof(options));
        if (string.IsNullOrEmpty(validated.DateTimeFormat))
            throw new ArgumentException("The date and time format cannot be empty.", nameof(options));

        return validated;
    }

    private static void ReadIntoWorkbook(TextReader source, XlsxWorkbook workbook, string sheetName, CsvOptions options)
    {
        IXlsxWorksheet worksheet = workbook.Worksheets.Add(sheetName);
        var rowCount = 0;
        var columnCount = 0;

        CsvParser.Read(source, options.Delimiter, options.Quote, fields =>
        {
            rowCount++;
            if (rowCount > XlsxHelper.MaxRowNumber)
                throw new InvalidDataException($"The file has more than {XlsxHelper.MaxRowNumber} records.");
            if (fields.Length > XlsxHelper.MaxColumnNumber)
                throw new InvalidDataException($"A record has more than {XlsxHelper.MaxColumnNumber} fields.");

            if (fields.Length > columnCount)
                columnCount = fields.Length;

            var isHeader = options.HasHeaderRow && rowCount == 1;
            for (var index = 0; index < fields.Length; index++)
            {
                var field = options.TrimValues ? fields[index].Trim() : fields[index];
                worksheet.Cell(rowCount, index + 1).Value = isHeader
                    ? XlsxCellValue.FromObject(field)
                    : ParseField(field, options);
            }
        });

        if (options.HasHeaderRow && options.StyleHeaderRow && rowCount > 0 && columnCount > 0)
            worksheet.Range(1, 1, 1, columnCount).Style.Font.Bold = true;
    }

    private static XlsxCellValue ParseField(string field, CsvOptions options)
    {
        if (field.Length == 0)
            return Blank.Value;

        if (!options.DetectTypes)
            return field;

        if (bool.TryParse(field, out var flag))
            return flag;

        if (TryParseNumber(field, options.Culture, out var number))
            return number;

        if (options.ParseDateTimes
            && DateTime.TryParse(field, options.Culture, DateTimeStyles.None, out DateTime dateTime))
            return dateTime;

        return field;
    }

    private static bool TryParseNumber(string field, CultureInfo culture, out double number)
    {
        number = 0;

        // Leading zeros usually mean an identifier or a code, not a quantity.
        if (field.Length > 1 && field[0] == '0' && char.IsDigit(field[1]))
            return false;

        if (!double.TryParse(field, NumberStyles.Float, culture, out var parsed))
            return false;
        if (double.IsNaN(parsed) || double.IsInfinity(parsed))
            return false;

        number = parsed;
        return true;
    }

    private static void WriteWorksheet(IXlsxWorksheet worksheet, TextWriter destination, CsvOptions options)
    {
        IXlsxRange? usedRange = worksheet.RangeUsed();
        if (usedRange is null)
            return;

        var firstRow = usedRange.FirstCell().Address.RowNumber;
        var lastRow = usedRange.LastCell().Address.RowNumber;
        var firstColumn = usedRange.FirstCell().Address.ColumnNumber;
        var lastColumn = usedRange.LastCell().Address.ColumnNumber;

        for (var row = firstRow; row <= lastRow; row++)
        {
            for (var column = firstColumn; column <= lastColumn; column++)
            {
                if (column > firstColumn)
                    destination.Write(options.Delimiter);

                WriteField(destination, GetCellText(worksheet.Cell(row, column), options), options);
            }

            destination.Write('\n');
        }
    }

    private static string GetCellText(IXlsxCell cell, CsvOptions options)
    {
        XlsxCellValue value = cell.Value;
        if (cell.DataType == XlsxDataType.Blank)
            return string.Empty;

        if (options.UseFormattedValues)
            return cell.GetFormattedString(options.Culture);

        return cell.DataType switch
        {
            XlsxDataType.Boolean => value.GetBoolean() ? "TRUE" : "FALSE",
            XlsxDataType.Number => value.GetNumber().ToString("R", CultureInfo.InvariantCulture),
            XlsxDataType.DateTime => value.GetDateTime().TimeOfDay == TimeSpan.Zero
                ? value.GetDateTime().ToString("yyyy-MM-dd", options.Culture)
                : value.GetDateTime().ToString(options.DateTimeFormat, options.Culture),
            XlsxDataType.TimeSpan => value.GetTimeSpan().ToString("c", CultureInfo.InvariantCulture),
            XlsxDataType.Error => cell.GetFormattedString(options.Culture),
            _ => value.GetText(),
        };
    }

    private static void WriteField(TextWriter destination, string field, CsvOptions options)
    {
        if (!NeedsQuoting(field, options))
        {
            destination.Write(field);
            return;
        }

        destination.Write(options.Quote);
        foreach (var ch in field)
        {
            if (ch == options.Quote)
                destination.Write(options.Quote);
            destination.Write(ch);
        }

        destination.Write(options.Quote);
    }

    private static bool NeedsQuoting(string field, CsvOptions options)
    {
        if (field.Length == 0)
            return false;
        if (field[0] == ' ' || field[^1] == ' ')
            return true;

        foreach (var ch in field)
        {
            if (ch == options.Delimiter || ch == options.Quote || ch is '\r' or '\n')
                return true;
        }

        return false;
    }

    private static void SavePackage(XlsxWorkbook workbook, string destinationPath)
    {
        using var buffer = new MemoryStream();
        workbook.SaveAs(buffer);
        buffer.Position = 0;
        using FileStream destination = File.Create(destinationPath);
        buffer.CopyTo(destination);
    }

    private static void EnsureDifferentFiles(string sourcePath, string destinationPath)
    {
        StringComparison comparison = OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        if (string.Equals(Path.GetFullPath(sourcePath), Path.GetFullPath(destinationPath), comparison))
            throw new ArgumentException("The source and destination must be different files.", nameof(destinationPath));
    }

    private static string GetSheetName(string sourcePath)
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
