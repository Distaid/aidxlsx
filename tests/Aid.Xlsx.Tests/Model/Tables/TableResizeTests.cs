using System.Linq;
using NUnit.Framework;
using Aid.Xlsx.Model.Tables;
using Aid.Xlsx.Model.Workbooks;

namespace Aid.Xlsx.Tests.Model.Tables;

[TestFixture]
public class TableResizeTests
{
    [Test]
    public void ResizesTableWithHeaderRow()
    {
        using var workbook = new XlsxWorkbook();
        var sheet = workbook.Worksheets.Add("Data");
        sheet.Cell("A1").Value = "Item";
        sheet.Cell("B1").Value = "Units";
        sheet.Cell("A2").Value = "Pears";
        sheet.Cell("B2").Value = 12;

        var table = sheet.Range("A1:B2").CreateTable("Items");
        table.Resize("A1:B4");

        Assert.Multiple(() =>
        {
            Assert.That(table.Fields.Count(), Is.EqualTo(2));
            Assert.That(table.Name, Is.EqualTo("Items"));
            Assert.That(sheet.Cell("A2").GetText(), Is.EqualTo("Pears"));
            Assert.That(sheet.Cell("B2").GetDouble(), Is.EqualTo(12));
        });
    }

    [Test]
    public void ResizesTableWithoutHeaderRow()
    {
        using var workbook = new XlsxWorkbook();
        var sheet = workbook.Worksheets.Add("Data");
        sheet.Cell("A1").Value = 1;
        sheet.Cell("B1").Value = 2;
        sheet.Cell("A2").Value = 3;
        sheet.Cell("B2").Value = 4;

        var table = sheet.Range("A1:B2").CreateTable("Numbers");
        table.SetShowHeaderRow(false);
        table.Resize("A1:B3");

        Assert.Multiple(() =>
        {
            Assert.That(table.Fields.Count(), Is.EqualTo(2));
            Assert.That(table.ShowHeaderRow, Is.False);
            Assert.That(sheet.Cell("A1").GetDouble(), Is.EqualTo(1));
            Assert.That(sheet.Cell("B2").GetDouble(), Is.EqualTo(4));
        });
    }

    [Test]
    public void ShrinksTableWithoutHeaderRow()
    {
        using var workbook = new XlsxWorkbook();
        var sheet = workbook.Worksheets.Add("Data");
        sheet.Cell("A1").Value = 1;
        sheet.Cell("B1").Value = 2;
        sheet.Cell("A2").Value = 3;
        sheet.Cell("B2").Value = 4;

        var table = sheet.Range("A1:B2").CreateTable("Numbers");
        table.SetShowHeaderRow(false);
        table.Resize("A1:A2");

        Assert.Multiple(() =>
        {
            Assert.That(table.Fields.Count(), Is.EqualTo(1));
            Assert.That(table.Fields.Single().Name, Is.EqualTo("Column1"));
            Assert.That(sheet.Cell("A1").GetDouble(), Is.EqualTo(1));
        });
    }

    [Test]
    public void KeepsNamedFieldsWhenResizingWithoutHeaderRow()
    {
        using var workbook = new XlsxWorkbook();
        var sheet = workbook.Worksheets.Add("Data");
        sheet.Cell("A1").Value = 1;
        sheet.Cell("B1").Value = 2;

        var table = sheet.Range("A1:B1").CreateTable("Numbers");
        table.SetShowHeaderRow(false);
        table.Field(0).Name = "Amount";
        table.Resize("A1:B2");

        Assert.Multiple(() =>
        {
            Assert.That(table.Fields.Count(), Is.EqualTo(2));
            Assert.That(table.Fields.First().Name, Is.EqualTo("Amount"));
            Assert.That(table.Fields.Last().Name, Is.EqualTo("Column2"));
        });
    }

    [Test]
    public void RejectsRangeOnAnotherWorksheet()
    {
        using var workbook = new XlsxWorkbook();
        var first = workbook.Worksheets.Add("First");
        var second = workbook.Worksheets.Add("Second");
        first.Cell("A1").Value = "Item";
        first.Cell("A2").Value = "Pears";

        var table = first.Range("A1:A2").CreateTable("Items");

        Assert.That(() => table.Resize(second.Range("A1:A2")), Throws.InvalidOperationException);
    }
}
