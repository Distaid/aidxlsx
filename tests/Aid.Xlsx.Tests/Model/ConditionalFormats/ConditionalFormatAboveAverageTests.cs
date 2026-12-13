using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using NUnit.Framework;
using Aid.Xlsx.Model.ConditionalFormats;
using Aid.Xlsx.Model.Styles.Colors;
using Aid.Xlsx.Model.Workbooks;

namespace Aid.Xlsx.Tests.Model.ConditionalFormats;

[TestFixture]
public class ConditionalFormatAboveAverageTests
{
    [Test]
    public void WritesAboveAverageRule()
    {
        using var workbook = CreateWorkbook();
        var sheet = workbook.Worksheet(1);
        sheet.Range("A1:A4").AddConditionalFormat().WhenIsAboveAverage()
            .Fill.SetBackgroundColor(XlsxColor.LightBlue);

        var xml = SaveAndReadSheetXml(workbook);

        Assert.Multiple(() =>
        {
            Assert.That(xml, Does.Contain("type=\"aboveAverage\""));
            Assert.That(xml, Does.Not.Contain("aboveAverage=\"0\""));
        });
    }

    [Test]
    public void WritesBelowAverageRuleWithEqualAverage()
    {
        using var workbook = CreateWorkbook();
        var sheet = workbook.Worksheet(1);
        sheet.Range("A1:A4").AddConditionalFormat().WhenIsBelowAverage(equalAverage: true);

        var xml = SaveAndReadSheetXml(workbook);

        Assert.Multiple(() =>
        {
            Assert.That(xml, Does.Contain("aboveAverage=\"0\""));
            Assert.That(xml, Does.Contain("equalAverage=\"1\""));
        });
    }

    [Test]
    public void PriorityOrdersRulesWhenSaving()
    {
        using var workbook = CreateWorkbook();
        var sheet = workbook.Worksheet(1);
        var first = sheet.Range("A1:A4").AddConditionalFormat();
        first.WhenGreaterThan(10).Fill.SetBackgroundColor(XlsxColor.LightGreen);
        first.Priority = 5;

        var second = sheet.Range("A1:A4").AddConditionalFormat();
        second.WhenLessThan(0).Fill.SetBackgroundColor(XlsxColor.Red);
        second.Priority = 1;

        var xml = SaveAndReadSheetXml(workbook);
        var priorities = Regex.Matches(xml, "priority=\"(\\d+)\"")
            .Select(match => match.Groups[1].Value)
            .ToArray();

        Assert.That(priorities, Is.EqualTo(new[] { "1", "2" }));
    }

    [Test]
    public void PreservesAboveAverageAttributesWhenResaving()
    {
        using var workbook = CreateWorkbook();
        var sheet = workbook.Worksheet(1);
        sheet.Range("A1:A4").AddConditionalFormat().WhenIsBelowAverage(equalAverage: true);

        using var first = new MemoryStream();
        workbook.SaveAs(first);
        first.Position = 0;

        using var reloaded = new XlsxWorkbook(first);
        var xml = SaveAndReadSheetXml(reloaded);

        Assert.Multiple(() =>
        {
            Assert.That(xml, Does.Contain("aboveAverage=\"0\""));
            Assert.That(xml, Does.Contain("equalAverage=\"1\""));
        });
    }

    [Test]
    public void RejectsPriorityBelowOne()
    {
        using var workbook = CreateWorkbook();
        var format = workbook.Worksheet(1).Range("A1:A4").AddConditionalFormat();

        Assert.Multiple(() =>
        {
            Assert.That(() => format.Priority = 0, Throws.TypeOf<ArgumentOutOfRangeException>());
            Assert.That(() => format.Priority = -1, Throws.TypeOf<ArgumentOutOfRangeException>());
            Assert.That(() => format.Priority = 3, Throws.Nothing);
        });
    }

    private static XlsxWorkbook CreateWorkbook()
    {
        var workbook = new XlsxWorkbook();
        var sheet = workbook.Worksheets.Add("Data");
        sheet.Cell("A1").Value = 1;
        sheet.Cell("A2").Value = 2;
        sheet.Cell("A3").Value = 3;
        sheet.Cell("A4").Value = 4;
        return workbook;
    }

    private static string SaveAndReadSheetXml(XlsxWorkbook workbook)
    {
        using var stream = new MemoryStream();
        workbook.SaveAs(stream);
        stream.Position = 0;
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        using var entry = archive.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        using var reader = new StreamReader(entry);
        return reader.ReadToEnd();
    }
}
