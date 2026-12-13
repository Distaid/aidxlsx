using System.IO.Compression;
using System.Text.RegularExpressions;
using NUnit.Framework;
using Aid.Xlsx.Model.Workbooks;

namespace Aid.Xlsx.Tests.Model.Worksheets;

[TestFixture]
public class SheetViewSplitTests
{
    [Test]
    public void WritesSplitPaneState()
    {
        using var workbook = CreateWorkbook();
        workbook.Worksheet(1).SheetView.Split(rows: 2, columns: 3);

        var xml = SaveAndReadSheetXml(workbook);

        Assert.Multiple(() =>
        {
            Assert.That(xml, Does.Contain("state=\"split\""));
            Assert.That(xml, Does.Not.Contain("frozenSplit"));
            Assert.That(xml, Does.Contain("topLeftCell=\"D3\""));
            Assert.That(ReadAttribute(xml, "xSplit"), Is.GreaterThan(0));
            Assert.That(ReadAttribute(xml, "ySplit"), Is.GreaterThan(0));
        });
    }

    [Test]
    public void FreezeStillWritesFrozenSplit()
    {
        using var workbook = CreateWorkbook();
        workbook.Worksheet(1).SheetView.Freeze(rows: 1, columns: 2);

        var xml = SaveAndReadSheetXml(workbook);

        Assert.Multiple(() =>
        {
            Assert.That(xml, Does.Contain("frozenSplit"));
            Assert.That(xml, Does.Not.Contain("state=\"split\""));
            Assert.That(xml, Does.Contain("xSplit=\"2\""));
            Assert.That(xml, Does.Contain("ySplit=\"1\""));
        });
    }

    [Test]
    public void ReadsSplitPaneState()
    {
        using var workbook = CreateWorkbook();
        workbook.Worksheet(1).SheetView.Split(rows: 2, columns: 3);

        using var saved = new MemoryStream();
        workbook.SaveAs(saved);
        saved.Position = 0;

        using var reloaded = new XlsxWorkbook(saved);
        var view = reloaded.Worksheet(1).SheetView;

        Assert.Multiple(() =>
        {
            Assert.That(view.HasSplitPanes, Is.True);
            Assert.That(view.SplitRow, Is.EqualTo(2));
            Assert.That(view.SplitColumn, Is.EqualTo(3));
        });
    }

    [Test]
    public void SwitchingBackToFreezeClearsSplitState()
    {
        using var workbook = CreateWorkbook();
        var view = workbook.Worksheet(1).SheetView;
        view.Split(rows: 2, columns: 3);
        view.FreezeRows(1);

        var xml = SaveAndReadSheetXml(workbook);

        Assert.Multiple(() =>
        {
            Assert.That(view.HasSplitPanes, Is.False);
            Assert.That(xml, Does.Contain("frozenSplit"));
            Assert.That(xml, Does.Not.Contain("state=\"split\""));
        });
    }

    [Test]
    public void RejectsNegativeCounts()
    {
        using var workbook = CreateWorkbook();
        var view = workbook.Worksheet(1).SheetView;

        Assert.Multiple(() =>
        {
            Assert.That(() => view.Split(-1, 1), Throws.TypeOf<ArgumentOutOfRangeException>());
            Assert.That(() => view.Split(1, -1), Throws.TypeOf<ArgumentOutOfRangeException>());
        });
    }

    private static XlsxWorkbook CreateWorkbook()
    {
        var workbook = new XlsxWorkbook();
        workbook.Worksheets.Add("Data").Cell("A1").Value = 1;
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

    private static int ReadAttribute(string xml, string name)
    {
        var match = Regex.Match(xml, name + "=\"(\\d+)\"");
        Assert.That(match.Success, Is.True, $"Attribute {name} is missing.");
        return int.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
    }
}
