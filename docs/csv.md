# CSV and TSV files

`CsvConverter` reads delimited text into a workbook and writes a worksheet as delimited
text. CSV, TSV, and any other single-character delimiter are supported through
`CsvOptions.Delimiter`.

```csharp
using Aid.Xlsx.Conversion;
using Aid.Xlsx.Model.Workbooks;

using var workbook = CsvConverter.ToXlsx(new StringReader("Item,Units\nPears,12\n"), "Stock");
workbook.SaveAs("stock.xlsx");
```

The reader is streaming: each record is written to the worksheet as soon as it is parsed,
so a large file is not materialized as a list of rows. Quoted fields may contain the
delimiter, line breaks, and doubled quote characters.

## Read a file

`ToXlsx(path)` writes an `.xlsx` file with the same base name next to the source.
`ToXlsx(sourcePath, destinationPath)` writes to an explicit path. Both replace an existing
destination only after the workbook has been created successfully.

```csharp
CsvConverter.ToXlsx("sales.csv");
CsvConverter.ToXlsx("sales.csv", "sales.xlsx");

// The sheet is named after the file. Characters that Excel forbids in sheet names are
// removed, and the name is limited to 31 characters.
```

The file helpers use `CsvOptions.Encoding` (UTF-8 without a byte order mark by default) and
accept a byte order mark when one is present.

## Read a stream or a reader

Use the `TextReader` overload to choose the encoding and the sheet name yourself. The
returned workbook is owned by the caller; the reader is not disposed.

```csharp
using var reader = new StreamReader("sales.csv");
using var workbook = CsvConverter.ToXlsx(reader, "Sales");
```

Use the stream overload to convert between streams. Both streams remain open and the
destination is not rewound.

```csharp
using var source = File.OpenRead("sales.csv");
using var destination = File.Create("sales.xlsx");
CsvConverter.ToXlsx(source, destination);
```

## Options

| Option | Default | Effect |
| --- | --- | --- |
| `Delimiter` | `,` | Field separator. Use `'\t'` for TSV. |
| `Quote` | `"` | Quote character. A doubled character inside a quoted field means the character itself. |
| `HasHeaderRow` | `true` | The first record is a header: its cells are always text and can be styled. |
| `DetectTypes` | `true` | Recognize numbers and `true`/`false`. Values with leading zeros stay text. |
| `ParseDateTimes` | `false` | Recognize dates with `Culture`. Off by default because date-like identifiers are common. |
| `TrimValues` | `true` | Trim leading and trailing whitespace of each field. |
| `StyleHeaderRow` | `true` | Make the header row bold when `HasHeaderRow` is `true`. |
| `Culture` | invariant | Culture for number, date, and display parsing. |
| `Encoding` | UTF-8, no BOM | Encoding used by the file-based overloads. |
| `DateTimeFormat` | `yyyy-MM-dd HH:mm:ss` | Format used when writing a `DateTime`; the date alone is written when the time is midnight. |
| `UseFormattedValues` | `false` | Write the display text of every cell instead of the typed value. |

A comma-separated file with decimal commas needs a different delimiter and a culture:

```csharp
var options = new CsvOptions
{
    Delimiter = ';',
    Culture = new CultureInfo("ru-RU"),
    ParseDateTimes = true,
};

using var workbook = CsvConverter.ToXlsx("report.csv", "report.xlsx", options);
```

Type inference is deliberately conservative:

- an empty field becomes a blank cell, not an empty string;
- `true`/`false` (case-insensitive) become booleans;
- numbers use `Culture`; `NaN` and infinities stay text;
- dates are parsed only when `ParseDateTimes` is enabled;
- everything else stays text.

## Write a worksheet

`ToCsv` writes the used range of a worksheet. Blank cells become empty fields, records end
with `\n`, and values that contain the delimiter, the quote character, a line break, or a
leading or trailing space are quoted.

```csharp
using var workbook = new XlsxWorkbook("sales.xlsx");
using var writer = new StringWriter();
CsvConverter.ToCsv(workbook.Worksheet(1), writer);
```

`ToCsv(worksheet, path)` writes a file. `ToCsv(sourcePath, destinationPath, sheetName)`
loads an XLSX and writes one worksheet, using the first worksheet when `sheetName` is
`null`.

Values are written as follows:

| Cell type | Text |
| --- | --- |
| Blank | Empty field |
| Text | The text of the cell, including rich text as plain text |
| Number | Invariant representation, for example `12.5` |
| Boolean | `TRUE` or `FALSE` |
| Date and time | `DateTimeFormat`, or `yyyy-MM-dd` when the time is midnight |
| Time span | Invariant round-trip format, for example `01:30:00` |
| Error | The displayed error, for example `#DIV/0!` |

A formula cell is written with the value it currently returns. Enable
`UseFormattedValues` to write the display text that applies the cell's number format.

## Limits and errors

- A file with more than 1,048,576 records or more than 16,384 fields in one record throws
  `InvalidDataException`.
- An unterminated quoted field throws `InvalidDataException`.
- Invalid options (for example, the delimiter equal to the quote character) throw
  `ArgumentException`.
- The same source and destination path is rejected.
- Use a sheet name that Excel accepts when you call the `TextReader` overload; the file
  helpers sanitize the file name for you.

The converter uses no reflection, so it is compatible with trimming and NativeAOT.

## See also

- [JSON files](json.md)
- [Tables and data import](tables-and-data-import.md)
- [Workbook files and streams](workbook-files.md)
