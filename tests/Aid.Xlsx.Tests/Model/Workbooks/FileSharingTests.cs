using System.IO.Compression;
using System.Text.RegularExpressions;
using NUnit.Framework;
using Aid.Xlsx.Model.Workbooks;

namespace Aid.Xlsx.Tests.Model.Workbooks;

[TestFixture]
public class FileSharingTests
{
    [Test]
    public void WritesAndReadsWriteReservationPassword()
    {
        using var workbook = new XlsxWorkbook();
        workbook.Worksheets.Add("Data");
        workbook.FileSharing.ReadOnlyRecommended = true;
        workbook.FileSharing.UserName = "owner";
        workbook.FileSharing.SetWriteReservationPassword("secret");

        using var saved = new MemoryStream();
        workbook.SaveAs(saved);

        var xml = ReadWorkbookXml(saved);
        Assert.Multiple(() =>
        {
            Assert.That(xml, Does.Contain("readOnlyRecommended=\"1\""));
            Assert.That(xml, Does.Contain("userName=\"owner\""));
            Assert.That(xml, Does.Contain("reservationPassword=\""));
            Assert.That(ReadPasswordHash(xml), Has.Length.EqualTo(4));
        });

        saved.Position = 0;
        using var reloaded = new XlsxWorkbook(saved);
        Assert.Multiple(() =>
        {
            Assert.That(reloaded.FileSharing.HasWriteReservationPassword, Is.True);
            Assert.That(reloaded.FileSharing.ReadOnlyRecommended, Is.True);
            Assert.That(reloaded.FileSharing.UserName, Is.EqualTo("owner"));
        });

        using var resaved = new MemoryStream();
        reloaded.SaveAs(resaved);
        Assert.That(ReadPasswordHash(ReadWorkbookXml(resaved)), Is.EqualTo(ReadPasswordHash(xml)));
    }

    [Test]
    public void ProducesAStableHash()
    {
        using var first = new XlsxWorkbook();
        first.Worksheets.Add("Data");
        first.FileSharing.SetWriteReservationPassword("secret");

        using var second = new XlsxWorkbook();
        second.Worksheets.Add("Data");
        second.FileSharing.SetWriteReservationPassword("secret");

        using var firstStream = new MemoryStream();
        using var secondStream = new MemoryStream();
        first.SaveAs(firstStream);
        second.SaveAs(secondStream);

        Assert.That(
            ReadPasswordHash(ReadWorkbookXml(firstStream)),
            Is.EqualTo(ReadPasswordHash(ReadWorkbookXml(secondStream))));
    }

    [Test]
    public void ClearRemovesThePassword()
    {
        using var workbook = new XlsxWorkbook();
        workbook.Worksheets.Add("Data");
        workbook.FileSharing.SetWriteReservationPassword("secret");
        workbook.FileSharing.ClearWriteReservationPassword();

        using var saved = new MemoryStream();
        workbook.SaveAs(saved);

        Assert.Multiple(() =>
        {
            Assert.That(workbook.FileSharing.HasWriteReservationPassword, Is.False);
            Assert.That(ReadWorkbookXml(saved), Does.Not.Contain("reservationPassword"));
        });
    }

    [Test]
    public void RejectsEmptyPasswords()
    {
        using var workbook = new XlsxWorkbook();
        var sharing = workbook.FileSharing;

        Assert.Multiple(() =>
        {
            Assert.That(() => sharing.SetWriteReservationPassword(string.Empty), Throws.ArgumentException);
            Assert.That(() => sharing.SetWriteReservationPassword("  "), Throws.ArgumentException);
            Assert.That(() => sharing.SetWriteReservationPassword(null), Throws.InstanceOf<ArgumentException>());
        });
    }

    private static string ReadWorkbookXml(Stream stream)
    {
        stream.Position = 0;
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        using var entry = archive.GetEntry("xl/workbook.xml")!.Open();
        using var reader = new StreamReader(entry);
        return reader.ReadToEnd();
    }

    private static string ReadPasswordHash(string workbookXml)
    {
        var match = Regex.Match(workbookXml, "reservationPassword=\"([^\"]+)\"");
        Assert.That(match.Success, Is.True, "The fileSharing element has no reservationPassword attribute.");
        return match.Groups[1].Value;
    }
}
