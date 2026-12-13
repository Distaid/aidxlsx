using System.Text;
using NUnit.Framework;
using Aid.Xlsx.Conversion;
using Aid.Xlsx.Model.Grid.Cells;
using Aid.Xlsx.Model.Workbooks;

namespace Aid.Xlsx.Tests.Conversion.Csv;

[TestFixture]
public class CsvConverterTests
{
    [Test]
    public void ReadsQuotedFieldsAndEmbeddedLineBreaks()
    {
        const string csv = "Name,Note\r\n\"Pears, ripe\",\"Line 1\nLine 2\"\r\n\"He said \"\"hi\"\"\",plain\r\n";
        using var workbook = CsvConverter.ToXlsx(
            new StringReader(csv),
            "Data",
            new CsvOptions());

        var sheet = workbook.Worksheet("Data");
        Assert.Multiple(() =>
        {
            Assert.That(sheet.Cell("A2").GetText(), Is.EqualTo("Pears, ripe"));
            Assert.That(sheet.Cell("B2").GetText(), Is.EqualTo("Line 1\nLine 2"));
            Assert.That(sheet.Cell("A3").GetText(), Is.EqualTo("He said \"hi\""));
            Assert.That(sheet.Cell("B3").GetText(), Is.EqualTo("plain"));
        });
    }

    [Test]
    public void DetectsTypesButKeepsLeadingZeros()
    {
        const string csv = "00123,12.5,-3,true,FALSE,text\n";
        using var workbook = CsvConverter.ToXlsx(
            new StringReader(csv),
            "Data",
            new CsvOptions { HasHeaderRow = false });

        var sheet = workbook.Worksheet("Data");
        Assert.Multiple(() =>
        {
            Assert.That(sheet.Cell("A1").DataType, Is.EqualTo(XlsxDataType.Text));
            Assert.That(sheet.Cell("A1").GetText(), Is.EqualTo("00123"));
            Assert.That(sheet.Cell("B1").GetDouble(), Is.EqualTo(12.5));
            Assert.That(sheet.Cell("C1").GetDouble(), Is.EqualTo(-3));
            Assert.That(sheet.Cell("D1").GetBoolean(), Is.True);
            Assert.That(sheet.Cell("E1").GetBoolean(), Is.False);
            Assert.That(sheet.Cell("F1").GetText(), Is.EqualTo("text"));
        });
    }

    [Test]
    public void DoesNotDetectTypesWhenDisabled()
    {
        using var workbook = CsvConverter.ToXlsx(
            new StringReader("12.5,true\n"),
            "Data",
            new CsvOptions { HasHeaderRow = false, DetectTypes = false });

        var sheet = workbook.Worksheet("Data");
        Assert.Multiple(() =>
        {
            Assert.That(sheet.Cell("A1").DataType, Is.EqualTo(XlsxDataType.Text));
            Assert.That(sheet.Cell("A1").GetText(), Is.EqualTo("12.5"));
            Assert.That(sheet.Cell("B1").GetText(), Is.EqualTo("true"));
        });
    }

    [Test]
    public void ParsesDatesOnlyWhenEnabled()
    {
        const string csv = "2024-01-15\n";
        using var plain = CsvConverter.ToXlsx(
            new StringReader(csv),
            "Data",
            new CsvOptions { HasHeaderRow = false });

        using var dates = CsvConverter.ToXlsx(
            new StringReader(csv),
            "Data",
            new CsvOptions { HasHeaderRow = false, ParseDateTimes = true });

        Assert.Multiple(() =>
        {
            Assert.That(plain.Worksheet("Data").Cell("A1").DataType, Is.EqualTo(XlsxDataType.Text));
            Assert.That(dates.Worksheet("Data").Cell("A1").GetDateTime(), Is.EqualTo(new DateTime(2024, 1, 15)));
        });
    }

    [Test]
    public void WritesHeaderAsTextAndStylesIt()
    {
        using var workbook = CsvConverter.ToXlsx(
            new StringReader("00123,Units\n00456,7\n"),
            "Data",
            new CsvOptions());

        var sheet = workbook.Worksheet("Data");
        Assert.Multiple(() =>
        {
            Assert.That(sheet.Cell("A1").GetText(), Is.EqualTo("00123"));
            Assert.That(sheet.Cell("A1").Style.Font.Bold, Is.True);
            Assert.That(sheet.Cell("A2").GetText(), Is.EqualTo("00456"));
            Assert.That(sheet.Cell("B2").GetDouble(), Is.EqualTo(7));
        });
    }

    [Test]
    public void WritesDelimitedTextAndRoundTripsTypedValues()
    {
        using var workbook = new XlsxWorkbook();
        var sheet = workbook.Worksheets.Add("Data");
        sheet.Cell("A1").Value = "a,b";
        sheet.Cell("B1").Value = "quote \" here";
        sheet.Cell("C1").Value = "line 1\nline 2";
        sheet.Cell("A2").Value = 12.5;
        sheet.Cell("B2").Value = true;
        sheet.Cell("C2").Value = new DateTime(2024, 1, 15);

        using var writer = new StringWriter();
        CsvConverter.ToCsv(sheet, writer);
        var csv = writer.ToString();

        Assert.Multiple(() =>
        {
            Assert.That(csv, Does.Contain("\"a,b\""));
            Assert.That(csv, Does.Contain("\"quote \"\" here\""));
            Assert.That(csv, Does.Contain("\"line 1\nline 2\""));
            Assert.That(csv, Does.Contain("12.5,TRUE,2024-01-15"));
        });

        using var restored = CsvConverter.ToXlsx(
            new StringReader(csv),
            "Data",
            new CsvOptions { ParseDateTimes = true });

        var restoredSheet = restored.Worksheet("Data");
        Assert.Multiple(() =>
        {
            Assert.That(restoredSheet.Cell("A1").GetText(), Is.EqualTo("a,b"));
            Assert.That(restoredSheet.Cell("A2").GetDouble(), Is.EqualTo(12.5));
            Assert.That(restoredSheet.Cell("B2").GetBoolean(), Is.True);
            Assert.That(restoredSheet.Cell("C2").GetDateTime(), Is.EqualTo(new DateTime(2024, 1, 15)));
        });
    }

    [Test]
    public void ReadsAndWritesTabSeparatedText()
    {
        var options = new CsvOptions { Delimiter = '\t', HasHeaderRow = false };
        using var workbook = CsvConverter.ToXlsx(new StringReader("a\tb\tc\n"), "Data", options);
        var sheet = workbook.Worksheet("Data");

        using var writer = new StringWriter();
        CsvConverter.ToCsv(sheet, writer, options);

        Assert.Multiple(() =>
        {
            Assert.That(sheet.Cell("B1").GetText(), Is.EqualTo("b"));
            Assert.That(writer.ToString(), Is.EqualTo("a\tb\tc\n"));
        });
    }

    [Test]
    public void WritesEmptyFieldsForBlankCells()
    {
        using var workbook = CsvConverter.ToXlsx(
            new StringReader("a,,c\n"),
            "Data",
            new CsvOptions { HasHeaderRow = false });

        var sheet = workbook.Worksheet("Data");

        using var writer = new StringWriter();
        CsvConverter.ToCsv(sheet, writer, new CsvOptions { HasHeaderRow = false });

        Assert.Multiple(() =>
        {
            Assert.That(sheet.Cell("B1").DataType, Is.EqualTo(XlsxDataType.Blank));
            Assert.That(writer.ToString(), Is.EqualTo("a,,c\n"));
        });
    }

    [Test]
    public void ConvertsStreamsAndLeavesThemOpen()
    {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes("12.5,TRUE\n"));
        using var destination = new MemoryStream();

        CsvConverter.ToXlsx(source, destination, new CsvOptions { HasHeaderRow = false });

        Assert.Multiple(() =>
        {
            Assert.That(source.CanRead, Is.True);
            Assert.That(destination.CanWrite, Is.True);
        });

        destination.Position = 0;
        using var workbook = new XlsxWorkbook(destination);
        Assert.That(workbook.Worksheet(1).Cell("A1").GetDouble(), Is.EqualTo(12.5));
    }

    [Test]
    public void ConvertsFilesAndUsesTheFileStemAsTheSheetName()
    {
        var directory = Path.Combine(Path.GetTempPath(), "aidxlsx-csv-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            var sourcePath = Path.Combine(directory, "report[1].csv");
            var xlsxPath = Path.Combine(directory, "report.xlsx");
            var roundTripPath = Path.Combine(directory, "roundtrip.txt");
            File.WriteAllText(sourcePath, "Item,Units\r\nPears,12\r\n");

            CsvConverter.ToXlsx(sourcePath, xlsxPath);
            using (var workbook = new XlsxWorkbook(xlsxPath))
            {
                var sheet = workbook.Worksheet(1);
                Assert.Multiple(() =>
                {
                    Assert.That(sheet.Name, Is.EqualTo("report1"));
                    Assert.That(sheet.Cell("B2").GetDouble(), Is.EqualTo(12));
                });

                CsvConverter.ToCsv(workbook.Worksheet(1), roundTripPath);
            }

            var lines = File.ReadAllLines(roundTripPath);
            Assert.That(lines, Is.EqualTo(new[] { "Item,Units", "Pears,12" }));
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Test]
    public void RejectsMalformedInput()
    {
        Assert.Multiple(() =>
        {
            Assert.That(
                () => CsvConverter.ToXlsx(new StringReader("\"unterminated\n"), "Data"),
                Throws.TypeOf<InvalidDataException>());
            Assert.That(
                () => CsvConverter.ToXlsx(TextReader.Null, "Data", new CsvOptions { Delimiter = '"' }),
                Throws.ArgumentException);
            Assert.That(
                () => CsvConverter.ToXlsx((TextReader)null, "Data"),
                Throws.TypeOf<ArgumentNullException>());
        });
    }

    [Test]
    public void RejectsRecordsWiderThanTheWorksheet()
    {
        var csv = new StringBuilder();
        for (var index = 0; index < 16385; index++)
        {
            if (index > 0)
                csv.Append(',');
            csv.Append('1');
        }

        csv.Append('\n');

        Assert.That(
            () => CsvConverter.ToXlsx(new StringReader(csv.ToString()), "Data"),
            Throws.TypeOf<InvalidDataException>());
    }

    [Test]
    public void RejectsSameSourceAndDestinationFile()
    {
        var path = Path.Combine(Path.GetTempPath(), "aidxlsx-same-" + Guid.NewGuid().ToString("N") + ".csv");
        try
        {
            File.WriteAllText(path, "a\n");
            Assert.That(() => CsvConverter.ToXlsx(path, path), Throws.ArgumentException);
        }
        finally
        {
            File.Delete(path);
        }
    }
}
