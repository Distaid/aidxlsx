using Aid.Xlsx.Model.Drawings;

namespace Aid.Xlsx.Model.PageSetup;

/// <summary>
/// An image attached to a header or footer section.
/// </summary>
internal sealed class XlsxHFImage(byte[] bytes, XlsxPictureFormat format)
{
    internal byte[] Bytes { get; } = bytes;

    internal XlsxPictureFormat Format { get; } = format;
}
