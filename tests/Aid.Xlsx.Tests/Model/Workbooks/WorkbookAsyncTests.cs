using System.Threading;
using NUnit.Framework;
using Aid.Xlsx.Model.Workbooks;

namespace Aid.Xlsx.Tests.Model.Workbooks;

[TestFixture]
public class WorkbookAsyncTests
{
    [Test]
    public async Task SavesAndLoadsAFile()
    {
        var path = Path.Combine(Path.GetTempPath(), "aidxlsx-async-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            using (var workbook = new XlsxWorkbook())
            {
                workbook.Worksheets.Add("Data").Cell("A1").Value = 42;
                await workbook.SaveAsync(path);
            }

            Assert.That(File.Exists(path), Is.True);

            using (var loaded = await XlsxWorkbook.LoadAsync(path))
            {
                Assert.That(loaded.Worksheet(1).Cell("A1").GetDouble(), Is.EqualTo(42));
                loaded.Worksheet(1).Cell("A1").Value = 43;
                await loaded.SaveAsync(path);
            }

            using var reloaded = await XlsxWorkbook.LoadAsync(path);
            Assert.That(reloaded.Worksheet(1).Cell("A1").GetDouble(), Is.EqualTo(43));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Test]
    public async Task SavesAndLoadsThroughStreams()
    {
        using var buffer = new MemoryStream();
        using (var workbook = new XlsxWorkbook())
        {
            workbook.Worksheets.Add("Data").Cell("A1").Value = 7;
            await workbook.SaveAsync(buffer);
        }

        Assert.That(buffer.CanWrite, Is.True);
        buffer.Position = 0;

        using var loaded = await XlsxWorkbook.LoadAsync(buffer);
        Assert.Multiple(() =>
        {
            Assert.That(buffer.CanRead, Is.True);
            Assert.That(loaded.Worksheet(1).Cell("A1").GetDouble(), Is.EqualTo(7));
        });
    }

    [Test]
    public async Task OverwritesASeekableDestinationFromTheStart()
    {
        using var destination = new MemoryStream();
        destination.Write(new byte[4096], 0, 4096);

        using (var workbook = new XlsxWorkbook())
        {
            workbook.Worksheets.Add("Data").Cell("A1").Value = 1;
            await workbook.SaveAsync(destination);
        }

        var packageBytes = destination.ToArray();
        Assert.That(packageBytes.Length, Is.GreaterThan(1));
        Assert.That(packageBytes[0], Is.EqualTo((byte)'P'));
        Assert.That(packageBytes[1], Is.EqualTo((byte)'K'));

        destination.Position = 0;
        using var loaded = await XlsxWorkbook.LoadAsync(destination);
        Assert.That(loaded.Worksheet(1).Cell("A1").GetDouble(), Is.EqualTo(1));
    }

    [Test]
    public void RejectsInvalidArguments()
    {
        Assert.Multiple(() =>
        {
            Assert.That(
                async () => await XlsxWorkbook.LoadAsync((string)null),
                Throws.ArgumentNullException);
            Assert.That(
                async () => await XlsxWorkbook.LoadAsync(string.Empty),
                Throws.ArgumentException);
            Assert.That(
                async () => await XlsxWorkbook.LoadAsync((Stream)null),
                Throws.ArgumentNullException);
        });
    }

    [Test]
    public void HonorsCancellation()
    {
        using var source = new CancellationTokenSource();
        source.Cancel();

        Assert.That(
            async () => await XlsxWorkbook.LoadAsync("book.xlsx", cancellationToken: source.Token),
            Throws.InstanceOf<OperationCanceledException>());

        using var workbook = new XlsxWorkbook();
        workbook.Worksheets.Add("Data");

        Assert.That(
            async () => await workbook.SaveAsync("book.xlsx", cancellationToken: source.Token),
            Throws.InstanceOf<OperationCanceledException>());
    }
}
