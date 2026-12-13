using System.IO;
using System.Threading;
using System.Threading.Tasks;

namespace Aid.Xlsx.Model.Workbooks;

public sealed partial class XlsxWorkbook
{
    /// <summary>
    /// Asynchronously opens a workbook from a file.
    /// </summary>
    /// <remarks>
    /// The file is read asynchronously and parsed on a thread-pool thread. The returned
    /// workbook is owned by the caller.
    /// </remarks>
    /// <exception cref="ArgumentException"><paramref name="path"/> is empty or whitespace.</exception>
    /// <exception cref="FileNotFoundException">The file does not exist.</exception>
    /// <exception cref="OperationCanceledException">The operation was cancelled.</exception>
    public static async Task<XlsxWorkbook> LoadAsync(
        string path,
        LoadOptions? loadOptions = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();

        var bytes = await File.ReadAllBytesAsync(path, cancellationToken).ConfigureAwait(false);
        return await CreateFromBytesAsync(bytes, loadOptions, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Asynchronously opens a workbook from a readable stream.
    /// </summary>
    /// <remarks>
    /// The stream is copied into memory before parsing; it remains open and can be disposed
    /// after this method returns.
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="stream"/> is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException">The stream is not readable.</exception>
    /// <exception cref="OperationCanceledException">The operation was cancelled.</exception>
    public static async Task<XlsxWorkbook> LoadAsync(
        Stream stream,
        LoadOptions? loadOptions = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead)
            throw new ArgumentException("The stream must be readable.", nameof(stream));
        cancellationToken.ThrowIfCancellationRequested();

        var buffer = new MemoryStream();
        await stream.CopyToAsync(buffer, cancellationToken).ConfigureAwait(false);
        buffer.Position = 0;
        return await CreateFromStreamAsync(buffer, loadOptions, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Asynchronously saves the workbook to a file.
    /// </summary>
    /// <remarks>
    /// The package is created on a thread-pool thread and written to the file asynchronously.
    /// The destination is created or truncated only after the package has been created.
    /// </remarks>
    /// <exception cref="ArgumentException"><paramref name="path"/> is empty or whitespace.</exception>
    /// <exception cref="OperationCanceledException">The operation was cancelled.</exception>
    public async Task SaveAsync(
        string path,
        SaveOptions? saveOptions = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();

        using var buffer = new MemoryStream();
        await Task.Run(() => SaveToBuffer(buffer, saveOptions), cancellationToken).ConfigureAwait(false);
        buffer.Position = 0;

        using var file = new FileStream(
            path,
            FileMode.Create,
            FileAccess.Write,
            FileShare.None,
            bufferSize: 81920,
            useAsync: true);
        await buffer.CopyToAsync(file, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Asynchronously saves the workbook to a writable stream.
    /// </summary>
    /// <remarks>
    /// The stream is not disposed. When it is seekable, its length is set to the end of the
    /// written package.
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="destination"/> is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException">The stream is not writable.</exception>
    /// <exception cref="OperationCanceledException">The operation was cancelled.</exception>
    public async Task SaveAsync(
        Stream destination,
        SaveOptions? saveOptions = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite)
            throw new ArgumentException("The stream must be writable.", nameof(destination));
        cancellationToken.ThrowIfCancellationRequested();

        using var buffer = new MemoryStream();
        await Task.Run(() => SaveToBuffer(buffer, saveOptions), cancellationToken).ConfigureAwait(false);
        buffer.Position = 0;
        if (destination.CanSeek)
            destination.Position = 0;
        await buffer.CopyToAsync(destination, cancellationToken).ConfigureAwait(false);
        if (destination.CanSeek)
            destination.SetLength(destination.Position);
    }

    private static Task<XlsxWorkbook> CreateFromBytesAsync(
        byte[] bytes,
        LoadOptions? loadOptions,
        CancellationToken cancellationToken)
    {
        return Task.Run(
            () =>
            {
                var stream = new MemoryStream(bytes, writable: true);
                return loadOptions is null ? new XlsxWorkbook(stream) : new XlsxWorkbook(stream, loadOptions);
            },
            cancellationToken);
    }

    private static Task<XlsxWorkbook> CreateFromStreamAsync(
        Stream stream,
        LoadOptions? loadOptions,
        CancellationToken cancellationToken)
    {
        return Task.Run(
            () => loadOptions is null ? new XlsxWorkbook(stream) : new XlsxWorkbook(stream, loadOptions),
            cancellationToken);
    }

    private void SaveToBuffer(MemoryStream buffer, SaveOptions? saveOptions)
    {
        if (saveOptions is null)
            SaveAs(buffer);
        else
            SaveAs(buffer, saveOptions);
    }
}
