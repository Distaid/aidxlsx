using System.Text;
using NUnit.Framework;
using Aid.Xlsx.Conversion;
using Aid.Xlsx.Model.Grid.Cells;
using Aid.Xlsx.Model.Workbooks;

namespace Aid.Xlsx.Tests.Conversion.Json;

[TestFixture]
public class JsonSheetConverterTests
{
    [Test]
    public void ReadsArrayOfObjectsAndUnionsProperties()
    {
        const string json = """
            [
              { "Item": "Pears", "Units": 12, "Active": true },
              { "Item": "Apples", "Units": 0, "Notes": null, "Extra": { "a": 1 } },
              { "Item": "Kiwi", "New": "later" }
            ]
            """;

        using var workbook = JsonSheetConverter.ToXlsx(new StringReader(json), "Data");
        var sheet = workbook.Worksheet("Data");

        Assert.Multiple(() =>
        {
            Assert.That(sheet.Cell("A1").GetText(), Is.EqualTo("Item"));
            Assert.That(sheet.Cell("B1").GetText(), Is.EqualTo("Units"));
            Assert.That(sheet.Cell("C1").GetText(), Is.EqualTo("Active"));
            Assert.That(sheet.Cell("D1").GetText(), Is.EqualTo("Notes"));
            Assert.That(sheet.Cell("E1").GetText(), Is.EqualTo("Extra"));
            Assert.That(sheet.Cell("F1").GetText(), Is.EqualTo("New"));
            Assert.That(sheet.Cell("A1").Style.Font.Bold, Is.True);

            Assert.That(sheet.Cell("A2").GetText(), Is.EqualTo("Pears"));
            Assert.That(sheet.Cell("B2").GetDouble(), Is.EqualTo(12));
            Assert.That(sheet.Cell("C2").GetBoolean(), Is.True);
            Assert.That(sheet.Cell("D2").DataType, Is.EqualTo(XlsxDataType.Blank));

            Assert.That(sheet.Cell("D3").DataType, Is.EqualTo(XlsxDataType.Blank));
            Assert.That(sheet.Cell("E3").GetText(), Is.EqualTo("""{ "a": 1 }"""));

            Assert.That(sheet.Cell("A4").GetText(), Is.EqualTo("Kiwi"));
            Assert.That(sheet.Cell("F4").GetText(), Is.EqualTo("later"));
        });
    }

    [Test]
    public void ParsesDatesOnlyWhenEnabled()
    {
        const string json = """[ { "Date": "2024-01-15" } ]""";

        using var text = JsonSheetConverter.ToXlsx(new StringReader(json), "Data");
        using var dates = JsonSheetConverter.ToXlsx(
            new StringReader(json),
            "Data",
            new JsonSheetOptions { ParseDateTimes = true });

        Assert.Multiple(() =>
        {
            Assert.That(text.Worksheet("Data").Cell("A2").DataType, Is.EqualTo(XlsxDataType.Text));
            Assert.That(dates.Worksheet("Data").Cell("A2").GetDateTime(), Is.EqualTo(new DateTime(2024, 1, 15)));
        });
    }

    [Test]
    public void WritesWorksheetAsJsonAndRoundTrips()
    {
        using var workbook = new XlsxWorkbook();
        var sheet = workbook.Worksheets.Add("Data");
        sheet.Cell("A1").Value = "Item";
        sheet.Cell("B1").Value = "Units";
        sheet.Cell("C1").Value = "Active";
        sheet.Cell("D1").Value = "Date";
        sheet.Cell("A2").Value = "Pears";
        sheet.Cell("B2").Value = 12.5;
        sheet.Cell("C2").Value = true;
        sheet.Cell("D2").Value = new DateTime(2024, 1, 15);

        using var writer = new StringWriter();
        JsonSheetConverter.ToJson(sheet, writer);
        var json = writer.ToString();

        Assert.Multiple(() =>
        {
            Assert.That(json, Does.Contain("\"Item\": \"Pears\""));
            Assert.That(json, Does.Contain("\"Units\": 12.5"));
            Assert.That(json, Does.Contain("\"Active\": true"));
            Assert.That(json, Does.Contain("\"Date\": \"2024-01-15\""));
        });

        using var restored = JsonSheetConverter.ToXlsx(
            new StringReader(json),
            "Data",
            new JsonSheetOptions { ParseDateTimes = true });

        var restoredSheet = restored.Worksheet("Data");
        Assert.Multiple(() =>
        {
            Assert.That(restoredSheet.Cell("A2").GetText(), Is.EqualTo("Pears"));
            Assert.That(restoredSheet.Cell("B2").GetDouble(), Is.EqualTo(12.5));
            Assert.That(restoredSheet.Cell("C2").GetBoolean(), Is.True);
            Assert.That(restoredSheet.Cell("D2").GetDateTime(), Is.EqualTo(new DateTime(2024, 1, 15)));
        });
    }

    [Test]
    public void OmitsNullPropertiesWhenDisabled()
    {
        using var workbook = new XlsxWorkbook();
        var sheet = workbook.Worksheets.Add("Data");
        sheet.Cell("A1").Value = "Name";
        sheet.Cell("B1").Value = "Note";
        sheet.Cell("A2").Value = "Pears";

        using var writer = new StringWriter();
        JsonSheetConverter.ToJson(sheet, writer, new JsonSheetOptions { WriteNulls = false, WriteIndented = false });

        Assert.That(writer.ToString(), Is.EqualTo("""[{"Name":"Pears"}]"""));
    }

    [Test]
    public void GeneratesColumnNamesWithoutHeaderRow()
    {
        using var workbook = new XlsxWorkbook();
        var sheet = workbook.Worksheets.Add("Data");
        sheet.Cell("A1").Value = 1;
        sheet.Cell("B1").Value = "two";

        using var writer = new StringWriter();
        JsonSheetConverter.ToJson(
            sheet,
            writer,
            new JsonSheetOptions { HasHeaderRow = false, WriteIndented = false });

        Assert.That(writer.ToString(), Is.EqualTo("""[{"Column1":1,"Column2":"two"}]"""));
    }

    [Test]
    public void MakesDuplicatePropertyNamesUnique()
    {
        using var workbook = new XlsxWorkbook();
        var sheet = workbook.Worksheets.Add("Data");
        sheet.Cell("A1").Value = "Value";
        sheet.Cell("B1").Value = "Value";
        sheet.Cell("A2").Value = 1;
        sheet.Cell("B2").Value = 2;

        using var writer = new StringWriter();
        JsonSheetConverter.ToJson(sheet, writer, new JsonSheetOptions { WriteIndented = false });

        Assert.That(writer.ToString(), Is.EqualTo("""[{"Value":1,"Value_2":2}]"""));
    }

    [Test]
    public void WritesEmptyArrayForEmptyWorksheet()
    {
        using var workbook = new XlsxWorkbook();
        var sheet = workbook.Worksheets.Add("Data");

        using var writer = new StringWriter();
        JsonSheetConverter.ToJson(sheet, writer);

        Assert.That(writer.ToString(), Is.EqualTo("[]"));
    }

    [Test]
    public void ReadsStreamsAndLeavesThemOpen()
    {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes("""[{"Units":12}]"""));
        using var destination = new MemoryStream();

        JsonSheetConverter.ToXlsx(
            source,
            destination,
            new JsonSheetOptions { HasHeaderRow = true });

        Assert.Multiple(() =>
        {
            Assert.That(source.CanRead, Is.True);
            Assert.That(destination.CanWrite, Is.True);
        });

        destination.Position = 0;
        using var workbook = new XlsxWorkbook(destination);
        Assert.That(workbook.Worksheet(1).Cell("A2").GetDouble(), Is.EqualTo(12));
    }

    [Test]
    public void ConvertsFilesAndUsesTheFileStemAsTheSheetName()
    {
        var directory = Path.Combine(Path.GetTempPath(), "aidxlsx-json-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            var sourcePath = Path.Combine(directory, "records[1].json");
            var xlsxPath = Path.Combine(directory, "records.xlsx");
            var jsonPath = Path.Combine(directory, "roundtrip.json");
            File.WriteAllText(sourcePath, """[{"Item":"Pears","Units":12}]""");

            JsonSheetConverter.ToXlsx(sourcePath, xlsxPath);
            using (var workbook = new XlsxWorkbook(xlsxPath))
            {
                var sheet = workbook.Worksheet(1);
                Assert.Multiple(() =>
                {
                    Assert.That(sheet.Name, Is.EqualTo("records1"));
                    Assert.That(sheet.Cell("B2").GetDouble(), Is.EqualTo(12));
                });

                JsonSheetConverter.ToJson(sheet, jsonPath);
            }

            Assert.That(File.ReadAllText(jsonPath), Does.Contain("\"Item\": \"Pears\""));
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Test]
    public void RejectsInvalidDocuments()
    {
        Assert.Multiple(() =>
        {
            Assert.That(
                () => JsonSheetConverter.ToXlsx(new StringReader("""{ "Item": 1 }"""), "Data"),
                Throws.TypeOf<InvalidDataException>());
            Assert.That(
                () => JsonSheetConverter.ToXlsx(new StringReader("""[1, 2]"""), "Data"),
                Throws.TypeOf<InvalidDataException>());
            Assert.That(
                () => JsonSheetConverter.ToXlsx(new StringReader("[{]"), "Data"),
                Throws.TypeOf<InvalidDataException>());
        });
    }

    [Test]
    public void RejectsSameSourceAndDestinationFile()
    {
        var path = Path.Combine(Path.GetTempPath(), "aidxlsx-json-same-" + Guid.NewGuid().ToString("N") + ".json");
        try
        {
            File.WriteAllText(path, "[]");
            Assert.That(() => JsonSheetConverter.ToXlsx(path, path), Throws.ArgumentException);
        }
        finally
        {
            File.Delete(path);
        }
    }
}
