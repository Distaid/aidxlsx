# JSON files

`JsonSheetConverter` reads a JSON array of objects into a worksheet and writes a
worksheet as an array of objects with one property per column. It uses
`System.Text.Json` without reflection, so it is compatible with trimming and NativeAOT.

```csharp
using Aid.Xlsx.Conversion;
using Aid.Xlsx.Model.Workbooks;

const string json = """
    [
      { "Item": "Pears", "Units": 12, "Active": true },
      { "Item": "Kiwi", "Units": 7,  "Active": false }
    ]
    """;

using var workbook = JsonSheetConverter.ToXlsx(new StringReader(json), "Stock");
workbook.SaveAs("stock.xlsx");
```

The first row receives the property names. The union of all property names is used, in
order of first appearance: an element that adds a property later in the document appends a
column, and elements that lack the property leave blank cells.

## Read a file or a stream

`ToXlsx(path)` writes an `.xlsx` file with the same base name next to the source;
`ToXlsx(sourcePath, destinationPath)` writes to an explicit path. The sheet is named after
the file, with characters Excel forbids removed and the name limited to 31 characters.

```csharp
JsonSheetConverter.ToXlsx("records.json");
JsonSheetConverter.ToXlsx("records.json", "records.xlsx");
```

The stream overload converts between streams and leaves both open:

```csharp
using var source = File.OpenRead("records.json");
using var destination = File.Create("records.xlsx");
JsonSheetConverter.ToXlsx(source, destination);
```

## Value mapping

| JSON value | Cell |
| --- | --- |
| String | Text |
| Number | Number (`double`) |
| `true` / `false` | Boolean |
| `null` | Blank |
| Object or array | Text with the raw JSON of the value |

A string is parsed as a date only when `ParseDateTimes` is enabled. This keeps
date-like identifiers such as `"2024-01"` as text by default.

## Options

| Option | Default | Effect |
| --- | --- | --- |
| `WriteIndented` | `true` | Indent the generated JSON. |
| `HasHeaderRow` | `true` | When writing, use the first row as property names. When `false`, properties are `Column1`, `Column2`, and so on. |
| `WriteNulls` | `true` | Write blank cells as `null`; when `false`, the property is omitted. |
| `UniquePropertyNames` | `true` | Resolve duplicate headers with `_2`, `_3`, and so on. |
| `ParseDateTimes` | `false` | Parse date and time strings with `Culture` when reading. |
| `StyleHeaderRow` | `true` | Make the property-name row bold when reading. |
| `Culture` | invariant | Culture for date parsing and error display. |
| `Encoding` | UTF-8, no BOM | Encoding used by the file-based overloads. |

## Write a worksheet

`ToJson` writes the used range as an array of objects. Header cells become property names;
empty or duplicate names are handled according to the options. Dates are written as ISO 8601
(`yyyy-MM-dd` or `yyyy-MM-ddTHH:mm:ss`), times as invariant round-trip text, errors as their
displayed text, and numbers as JSON numbers.

```csharp
using var workbook = new XlsxWorkbook("records.xlsx");
using var writer = new StringWriter();
JsonSheetConverter.ToJson(workbook.Worksheet(1), writer);
```

`ToJson(worksheet, path)` writes a file, and `ToJson(sourcePath, destinationPath,
sheetName)` loads an XLSX and writes one worksheet (the first worksheet when `sheetName`
is `null`).

```csharp
using var workbook = new XlsxWorkbook();
var sheet = workbook.Worksheets.Add("Rows");
sheet.Cell("A1").Value = "Item";
sheet.Cell("B1").Value = "Units";
sheet.Cell("A2").Value = "Pears";
sheet.Cell("B2").Value = 12;
JsonSheetConverter.ToJson(sheet, "rows.json");
```

```json
[
  {
    "Item": "Pears",
    "Units": 12
  }
]
```

An empty worksheet produces `[]`.

## Limits and errors

- The root must be a JSON array and every element must be an object; otherwise
  `InvalidDataException` is thrown.
- Malformed JSON throws `InvalidDataException` with the parser error as the inner
  exception.
- More than 16,384 properties or 1,048,575 elements exceeds worksheet limits and throws
  `InvalidDataException`.
- Reading parses the whole document with `JsonDocument`, so the input must fit in memory.
  Use the CSV converter for very large flat data sets.
- The same source and destination path is rejected.

## See also

- [CSV and TSV files](csv.md)
- [Tables and data import](tables-and-data-import.md)
- [Workbook files and streams](workbook-files.md)
