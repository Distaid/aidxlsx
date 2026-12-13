using System.IO.Compression;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using NUnit.Framework;
using Aid.Xlsx.Model.PageSetup;
using Aid.Xlsx.Model.Workbooks;

namespace Aid.Xlsx.Tests.Model.PageSetup;

[TestFixture]
public class HeaderFooterImageTests
{
    private const string PngBase64 =
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9Y9ZQmcAAAAASUVORK5CYII=";

    [Test]
    public void AddsHeaderImageAndWritesVml()
    {
        var directory = Path.Combine(Path.GetTempPath(), "aidxlsx-hf-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            var imagePath = Path.Combine(directory, "logo.png");
            File.WriteAllBytes(imagePath, Convert.FromBase64String(PngBase64));

            using var workbook = new XlsxWorkbook();
            var sheet = workbook.Worksheets.Add("Data");
            sheet.PageSetup.Header.Center.AddImage(imagePath);

            using var stream = new MemoryStream();
            workbook.SaveAs(stream);

            var headerText = sheet.PageSetup.Header.Center.GetText(XlsxHFOccurrence.OddPages);
            Assert.That(headerText, Does.Contain("&G"));

            var entries = ReadEntries(stream);
            Assert.Multiple(() =>
            {
                Assert.That(entries["xl/worksheets/sheet1.xml"], Does.Contain("legacyDrawing"));
                Assert.That(entries["xl/worksheets/sheet1.xml"], Does.Contain("&amp;C&amp;G"));
                Assert.That(entries.Keys, Has.Some.Matches<string>(name => name.EndsWith(".vml")));
                Assert.That(entries.Keys, Has.Some.Matches<string>(name => name.StartsWith("xl/media/image")));

                var vml = entries.First(entry => entry.Key.EndsWith(".vml")).Value;
                Assert.That(vml, Does.Contain("id=\"CH\""));
                Assert.That(vml, Does.Contain("imagedata"));

                var vmlRels = entries.First(entry => entry.Key.EndsWith(".vml.rels")).Value;
                Assert.That(vmlRels, Does.Contain("relationships/image"));
            });

            stream.Position = 0;
            using var document = SpreadsheetDocument.Open(stream, false);
            var errors = new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document)
                .Select(error => $"{error.Part?.Uri} {error.Path?.XPath}: {error.Description}")
                .ToArray();
            Assert.That(errors, Is.Empty, string.Join(Environment.NewLine, errors));
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Test]
    public void RejectsSecondImageAndUnsupportedFormat()
    {
        var directory = Path.Combine(Path.GetTempPath(), "aidxlsx-hf-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            var pngPath = Path.Combine(directory, "logo.png");
            File.WriteAllBytes(pngPath, Convert.FromBase64String(PngBase64));
            var textPath = Path.Combine(directory, "logo.txt");
            File.WriteAllText(textPath, "not an image");

            using var workbook = new XlsxWorkbook();
            var sheet = workbook.Worksheets.Add("Data");
            var item = sheet.PageSetup.Header.Left;
            item.AddImage(pngPath);

            Assert.Multiple(() =>
            {
                Assert.That(() => item.AddImage(pngPath), Throws.InvalidOperationException);
                Assert.That(() => sheet.PageSetup.Header.Right.AddImage(textPath), Throws.ArgumentException);
                Assert.That(() => item.AddImage(Path.Combine(directory, "missing.png")), Throws.TypeOf<FileNotFoundException>());
            });
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Test]
    public void MarksFooterImageWithFooterShapeId()
    {
        var directory = Path.Combine(Path.GetTempPath(), "aidxlsx-hf-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            var imagePath = Path.Combine(directory, "logo.png");
            File.WriteAllBytes(imagePath, Convert.FromBase64String(PngBase64));

            using var workbook = new XlsxWorkbook();
            var sheet = workbook.Worksheets.Add("Data");
            sheet.PageSetup.Footer.Right.AddImage(imagePath);

            using var stream = new MemoryStream();
            workbook.SaveAs(stream);
            var vml = ReadEntries(stream).First(entry => entry.Key.EndsWith(".vml")).Value;

            Assert.That(vml, Does.Contain("id=\"RF\""));
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    private static Dictionary<string, string> ReadEntries(MemoryStream stream)
    {
        stream.Position = 0;
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        var entries = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var entry in archive.Entries)
        {
            var isText = entry.FullName.EndsWith(".xml", StringComparison.Ordinal)
                || entry.FullName.EndsWith(".vml", StringComparison.Ordinal)
                || entry.FullName.EndsWith(".rels", StringComparison.Ordinal);
            if (!isText)
            {
                entries[entry.FullName] = string.Empty;
                continue;
            }

            using var entryStream = entry.Open();
            using var reader = new StreamReader(entryStream);
            entries[entry.FullName] = reader.ReadToEnd();
        }

        return entries;
    }
}
