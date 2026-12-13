# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [2.1.0] - 2026-12-13

### Added

- Add `CsvConverter` for reading CSV and TSV files into a workbook and writing a worksheet
  as delimited text. The reader is streaming, supports quoted fields with embedded line
  breaks, and infers numbers, booleans, and (optionally) dates without damaging values
  with leading zeros.
- Add `JsonSheetConverter` for reading a JSON array of objects into a worksheet and
  writing a worksheet as JSON. It uses `System.Text.Json` without reflection, unions the
  object properties across elements, and supports duplicate-name handling and optional
  null properties.
- Add asynchronous `XlsxWorkbook.LoadAsync` and `SaveAsync` overloads for paths and
  streams. File and stream I/O is asynchronous while parsing and package creation run on a
  thread-pool thread; both accept a cancellation token.
- Add a write-reservation password to `IXlsxFileSharing`
  (`SetWriteReservationPassword`, `HasWriteReservationPassword`,
  `ClearWriteReservationPassword`). The workbook writes and preserves the legacy hash in the
  `fileSharing` element; the password itself is never stored.
- Allow `IXlsxTable.Resize` on tables without a header row: rows can be added or removed,
  fields keep their names and indexes, and shrinking the range removes the fields outside
  the new columns.
- Add above-average and below-average conditional formatting rules
  (`WhenIsAboveAverage`, `WhenIsBelowAverage`) and a public `Priority` property that controls
  rule order; the `aboveAverage` and `equalAverage` attributes are read and written.
- Add movable split panes: `IXlsxSheetView.Split(rows, columns)` writes `state="split"` with
  offsets derived from the current column widths and row heights, and `HasSplitPanes`
  reports the mode. Frozen panes keep the previous behavior.
- Expose gradient fills: `IXlsxFill.SetLinearGradient` and `SetPathGradient` with
  `XlsxGradientStop` lists, plus `HasGradient` and `Gradient` for reading. Cell styles and
  conditional-format differential formats both support gradients.
- Implement header and footer images: `IXlsxHFItem.AddImage` stores the picture in the
  package, writes the `&G` marker, and generates the legacy VML drawing and relationships
  Excel needs to render it. One image is allowed per header or footer section.

### Fixed

- `SaveAsync(Stream)` now writes a seekable destination from position 0 and truncates the
  bytes left after the new package, instead of appending the package after existing content.

### Added

- Add a complete set of user guides: data types and conversions, conditional formatting,
  data validation, comments and rich text, hyperlinks and sparklines, images and drawings,
  pivot tables, protection, troubleshooting, and a cookbook. Every page is cross-linked
  from the documentation index and verified against the public API baseline.

### Changed

- Expand the existing guides for cells and ranges, formulas, formatting and worksheet
  features, tables and data import, workbook files and streams, NativeAOT, and migration
  from the upstream API, and turn the compatibility page into a feature matrix.

## [2.0.1] - 2026-11-23

### Changed

- Apply a single code style across `src/` and enforce it in the build: predefined type
  keywords, explicit types where the type is not apparent, collection expressions,
  primary constructors, `readonly` struct members, and generated regexes. The public API
  is unchanged.
- Enable `EnforceCodeStyleInBuild` and record the analyzer policy in `.editorconfig`, so
  a new style or analyzer violation fails the build instead of accumulating silently.
- Make stateless internal helpers static and compile the internal regular expressions at
  build time (`GeneratedRegex`), and prefer char and span overloads over temporary strings
  on the cell, style, and formula paths.
- Group the solution projects into `src/` and `tests/` solution folders.

### Fixed

- Name the offending parameter when throwing `ArgumentException` and
  `ArgumentOutOfRangeException` instead of creating them without a message; the switch
  fallbacks now include the received value.
- Resolve the nullability mismatch in `Reference.RangeOp`, where a list of nullable
  worksheets was assigned to a non-nullable collection.
- Call `GC.SuppressFinalize` from `MceXmlReader.Dispose`.
- Remove the unused `defaultStyle` constructor parameter of the internal `XlsxRange`.

## [2.0.0] - 2026-11-23

### Changed

- Raise the minimum runtime to .NET 11 for Aid.Xlsx 2.0.0. Aid.Xlsx 1.x supports .NET 10.
- Build with the .NET 11 SDK and C# 15. The source generator still targets .NET Standard 2.0 for Roslyn.
- Use .NET 11's correctly rounded `decimal`-to-`double` conversion for numeric cells.

### Added

- Show the package icon, target .NET version, release and NuGet versions, download count, CI status, and license in the README.
- Document migration API replacements and regression coverage for template exports.

### Fixed

- Preserve workbook formula midpoint rounding across the .NET upgrade.
- Download release assets from the release packaging job and verify their checksums before creating a GitHub Release.
- Honor workbook defaults when setting `workbook.Style` before adding worksheets and retain the style after saving.

## [1.0.0]

First stable release of Aid.Xlsx for .NET 10.

### Changed

- Use checked-in compatibility baselines and isolate the optional comparison benchmark from the main solution.
- Generate built-in table theme and protection algorithm lookups at compile time.
- Resolve and write workbook parts and relationships through the OPC container.
- Remove the runtime Open XML SDK dependency. `SaveOptions.ValidatePackage` checks
  workbook relationships and supported XML parts. The tests validate output against the SDK schemas.
- Rename `XL*` and `IXL*` types to `Xlsx*` and `IXlsx*`. Public types now live in
  directory-based namespaces such as `Aid.Xlsx.Model.Workbooks`, `Aid.Xlsx.Model.Worksheets`,
  and `Aid.Xlsx.Model.Grid.Cells`.
  Existing consumers must update their imports and type names.
- Write formula calculation chains, styles, shared strings, comments and pivot cache records through XML streams.
- Read and write core, custom and extended workbook properties directly through OPC, retaining metadata outside the workbook model.
- Read theme colors and generate default themes from XML. The streaming worksheet data reader uses its own cell and formula types.
- Stream worksheet cells directly through XML readers and writers without SDK reflection.
- Read and write worksheet layout, print settings, hyperlinks, validations, and sparklines directly through XML.
- Read and write table definitions and auto-filters directly through XML.
- Read and write pivot table and cache definitions directly through XML.
- Read and write worksheet conditional formatting rules and data bar settings directly through XML.
- Read comment text with the same XML parser as rich text in cells.
- Write legacy comment shapes directly through XML while preserving the drawing's other shapes.
- Read and write picture anchors directly through DrawingML and preserve unrelated drawing elements when deleting pictures.
- Read and write workbook settings, sheets, views, and defined names directly through SpreadsheetML.
- Open and save workbook ZIP containers with the built-in OPC layer, preserving untouched parts and their relationships.
- Resolve workbook and worksheet parts directly through OPC relationships when loading Strict and Transitional files.
- Build the formula parser from repository sources and ship it inside `Aid.Xlsx`.
- Organize the five source projects by responsibility and document each in its own README.
  The workbook model, SpreadsheetML codecs, calculation engine, and BIFF8 reader have separate directories.
- Use C# 14 extension blocks for internal helpers and reduce work in cell traversal, formula rewriting,
  and XML encoding checks.
- Index saved style IDs to reduce save time and allocations in workbooks with many distinct formats.

### Added

- Add user guides for workbook creation, cells, formatting, formulas, tables, data import, and file handling.
- Compare workbook I/O for ClosedXML on JIT and Aid.Xlsx on JIT and NativeAOT using the same inputs and measurement code.
- Include a CycloneDX dependency SBOM and SHA-256 checksums in the release artifacts.
- Convert Excel 97–2003 BIFF8 worksheet data to `.xlsx` from paths or streams without Office automation.
- Convert an `.xls` file to `.xlsx` in the same directory by passing only the source path.
- Convert supported BIFF8 formulas to XLSX while retaining their cached results.
- Preserve BIFF8 formula references to individual sheets in the same workbook.
- Preserve BIFF8 cell fonts, alignment, borders, fills, protection flags, and palette colors during conversion.
- Generate reflection-free row mappers for `InsertMappedTable` and `InsertMappedData` from `[XlsxTable]` models.
- Round-trip a workbook in fully trimmed and NativeAOT smoke applications.
- Add an OPC ZIP container with content types, internal and external relationships, and byte-preserving copies of unchanged parts.
- Initial repository files: `.gitignore`, the solution file `Aid.Xlsx.slnx` with the
  imported projects and the project documentation (`README.md`, this changelog).

### Fixed

- Preserve an existing pivot cache's refresh-on-open setting when saving a workbook.
- Install `Aid.Xlsx` without resolving a separate `Aid.Xlsx.Opc` package.
- `InsertData`/`InsertTable` pass the row type to the readers explicitly instead of
  inferring it from the materialized row collection, which returned `object` and
  produced empty ranges. Rows of different runtime types are no longer mixed in one
  grouped snapshot.

[Unreleased]: https://github.com/Distaid/aidxlsx/compare/v2.1.0...main
[2.1.0]: https://github.com/Distaid/aidxlsx/releases/tag/v2.1.0
[2.0.1]: https://github.com/Distaid/aidxlsx/releases/tag/v2.0.1
[2.0.0]: https://github.com/Distaid/aidxlsx/releases/tag/v2.0.0
[1.0.0]: https://github.com/Distaid/aidxlsx/releases/tag/v1.0.0