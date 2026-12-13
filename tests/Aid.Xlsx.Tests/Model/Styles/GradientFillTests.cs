using System.IO.Compression;
using NUnit.Framework;
using Aid.Xlsx.Model.Styles;
using Aid.Xlsx.Model.Styles.Colors;
using Aid.Xlsx.Model.Workbooks;

namespace Aid.Xlsx.Tests.Model.Styles;

[TestFixture]
public class GradientFillTests
{
    [Test]
    public void WritesAndReadsLinearGradient()
    {
        using var workbook = CreateWorkbook();
        workbook.Worksheet(1).Cell("A1").Style.Fill.SetLinearGradient(45, [
            new XlsxGradientStop(0, XlsxColor.Red),
            new XlsxGradientStop(1, XlsxColor.Blue),
        ]);

        using var stream = SaveToStream(workbook);
        var styles = ReadStylesXml(stream);
        Assert.Multiple(() =>
        {
            Assert.That(styles, Does.Contain("gradientFill"));
            Assert.That(styles, Does.Contain("degree=\"45\""));
            Assert.That(styles, Does.Contain("position=\"0\""));
            Assert.That(styles, Does.Contain("position=\"1\""));
        });

        using var reloaded = new XlsxWorkbook(stream);
        var fill = reloaded.Worksheet(1).Cell("A1").Style.Fill;
        Assert.Multiple(() =>
        {
            Assert.That(fill.HasGradient, Is.True);
            Assert.That(fill.Gradient!.Type, Is.EqualTo(XlsxGradientFillType.Linear));
            Assert.That(fill.Gradient.Degrees, Is.EqualTo(45));
            Assert.That(fill.Gradient.Stops, Has.Count.EqualTo(2));
            Assert.That(fill.Gradient.Stops[0].Position, Is.EqualTo(0));
            Assert.That(fill.Gradient.Stops[0].Color, Is.EqualTo(XlsxColor.Red));
            Assert.That(fill.Gradient.Stops[1].Color, Is.EqualTo(XlsxColor.Blue));
        });
    }

    [Test]
    public void WritesAndReadsPathGradient()
    {
        using var workbook = CreateWorkbook();
        workbook.Worksheet(1).Cell("A1").Style.Fill.SetPathGradient(0.25, 0.75, 0.1, 0.9, [
            new XlsxGradientStop(0, XlsxColor.White),
            new XlsxGradientStop(1, XlsxColor.Black),
        ]);

        using var stream = SaveToStream(workbook);
        var styles = ReadStylesXml(stream);
        Assert.Multiple(() =>
        {
            Assert.That(styles, Does.Contain("gradientFill"));
            Assert.That(styles, Does.Contain("type=\"path\""));
            Assert.That(styles, Does.Contain("left=\"0.25\""));
            Assert.That(styles, Does.Contain("bottom=\"0.9\""));
        });

        using var reloaded = new XlsxWorkbook(stream);
        var gradient = reloaded.Worksheet(1).Cell("A1").Style.Fill.Gradient;
        Assert.Multiple(() =>
        {
            Assert.That(gradient, Is.Not.Null);
            Assert.That(gradient!.Type, Is.EqualTo(XlsxGradientFillType.Path));
            Assert.That(gradient.InnerLeft, Is.EqualTo(0.25));
            Assert.That(gradient.InnerRight, Is.EqualTo(0.75));
            Assert.That(gradient.InnerTop, Is.EqualTo(0.1));
            Assert.That(gradient.InnerBottom, Is.EqualTo(0.9));
        });
    }

    [Test]
    public void SettingBackgroundColorReplacesGradient()
    {
        using var workbook = CreateWorkbook();
        var fill = workbook.Worksheet(1).Cell("A1").Style.Fill;
        fill.SetLinearGradient(0, [new XlsxGradientStop(0, XlsxColor.Red), new XlsxGradientStop(1, XlsxColor.Blue)]);

        fill.BackgroundColor = XlsxColor.Yellow;

        Assert.Multiple(() =>
        {
            Assert.That(fill.HasGradient, Is.False);
            Assert.That(fill.Gradient, Is.Null);
            Assert.That(fill.PatternType, Is.EqualTo(XlsxFillPatternValues.Solid));
            Assert.That(fill.BackgroundColor, Is.EqualTo(XlsxColor.Yellow));
        });
    }

    [Test]
    public void WritesGradientInDifferentialFormat()
    {
        using var workbook = CreateWorkbook();
        workbook.Worksheet(1).Range("A1:A2").AddConditionalFormat()
            .WhenGreaterThan(0)
            .Fill.SetLinearGradient(90, [new XlsxGradientStop(0, XlsxColor.Red), new XlsxGradientStop(1, XlsxColor.Blue)]);

        using var stream = SaveToStream(workbook);
        var styles = ReadStylesXml(stream);
        Assert.That(styles, Does.Contain("gradientFill"));
    }

    [Test]
    public void RejectsInvalidGradients()
    {
        Assert.Multiple(() =>
        {
            Assert.That(
                () => XlsxGradientFill.CreateLinear(361, []),
                Throws.TypeOf<ArgumentOutOfRangeException>());
            Assert.That(
                () => XlsxGradientFill.CreateLinear(0, [new XlsxGradientStop(2, XlsxColor.Red)]),
                Throws.TypeOf<ArgumentOutOfRangeException>());
            Assert.That(
                () => XlsxGradientFill.CreateLinear(0, [
                    new XlsxGradientStop(0, XlsxColor.Red),
                    new XlsxGradientStop(0, XlsxColor.Blue),
                ]),
                Throws.ArgumentException);
            Assert.That(
                () => XlsxGradientFill.CreatePath(0.8, 0.2, 0, 1, []),
                Throws.ArgumentException);
        });
    }

    private static XlsxWorkbook CreateWorkbook()
    {
        var workbook = new XlsxWorkbook();
        var sheet = workbook.Worksheets.Add("Data");
        sheet.Cell("A1").Value = 1;
        sheet.Cell("A2").Value = 2;
        return workbook;
    }

    private static MemoryStream SaveToStream(XlsxWorkbook workbook)
    {
        var stream = new MemoryStream();
        workbook.SaveAs(stream);
        stream.Position = 0;
        return stream;
    }

    private static string ReadStylesXml(MemoryStream stream)
    {
        stream.Position = 0;
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        using var entry = archive.GetEntry("xl/styles.xml")!.Open();
        using var reader = new StreamReader(entry);
        var xml = reader.ReadToEnd();
        stream.Position = 0;
        return xml;
    }
}
