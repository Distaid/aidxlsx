#nullable disable

using System.Text;
using Aid.Xlsx.Infrastructure.Extensions;
using Aid.Xlsx.Model.Drawings;
using Aid.Xlsx.Model.RichText;

namespace Aid.Xlsx.Model.PageSetup;

internal class XlsxHFItem(XlsxHeaderFooter headerFooter) : IXlsxHFItem
{
    internal readonly XlsxHeaderFooter HeaderFooter = headerFooter;

    public XlsxHFItem(XlsxHFItem defaultHFItem, XlsxHeaderFooter headerFooter)
        : this(headerFooter)
    {
        defaultHFItem.texts.ForEach(kp => texts.Add(kp.Key, kp.Value));
        Images.AddRange(defaultHFItem.Images);
    }
    private readonly Dictionary<XlsxHFOccurrence, List<XlsxHFText>> texts = [];
    public string GetText(XlsxHFOccurrence occurrence)
    {
        var sb = new StringBuilder();
        if (texts.TryGetValue(occurrence, out List<XlsxHFText> hfTexts))
        {
            foreach (XlsxHFText hfText in hfTexts)
                sb.Append(hfText.GetHFText(sb.ToString()));
        }

        return sb.ToString();
    }

    public IXlsxRichString AddText(string text)
    {
        return AddText(text, XlsxHFOccurrence.AllPages);
    }
    public IXlsxRichString AddText(XlsxHFPredefinedText predefinedText)
    {
        return AddText(predefinedText, XlsxHFOccurrence.AllPages);
    }

    public IXlsxRichString AddText(string text, XlsxHFOccurrence occurrence)
    {
        // TODO Styles: This doesn't update source when API object changes
        var richText = new XlsxRichString(text, HeaderFooter.Worksheet.GetFormat().Font, this, HeaderFooter.Worksheet.Workbook.Styles, null);

        var hfText = new XlsxHFText(richText, this);
        if (occurrence == XlsxHFOccurrence.AllPages)
        {
            AddTextToOccurrence(hfText, XlsxHFOccurrence.EvenPages);
            AddTextToOccurrence(hfText, XlsxHFOccurrence.FirstPage);
            AddTextToOccurrence(hfText, XlsxHFOccurrence.OddPages);
        }
        else
        {
            AddTextToOccurrence(hfText, occurrence);
        }

        return richText;
    }

    public IXlsxRichString AddNewLine()
    {
        return AddText(Environment.NewLine);
    }

    public IXlsxRichString AddImage(string imagePath, XlsxHFOccurrence occurrence = XlsxHFOccurrence.AllPages)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(imagePath);
        if (!File.Exists(imagePath))
            throw new FileNotFoundException("The image file was not found.", imagePath);
        if (Images.Count > 0)
            throw new InvalidOperationException("A header or footer section can contain only one image.");

        XlsxPictureFormat format = GetImageFormat(imagePath);
        Images.Add(new XlsxHFImage(File.ReadAllBytes(imagePath), format));
        return AddText("&G", occurrence);
    }

    internal List<XlsxHFImage> Images { get; } = [];

    internal char Position { get; set; }

    internal string ShapeId => Position.ToString() + (HeaderFooter.IsHeader ? "H" : "F");

    private static XlsxPictureFormat GetImageFormat(string imagePath)
    {
        return Path.GetExtension(imagePath).ToUpperInvariant() switch
        {
            ".BMP" => XlsxPictureFormat.Bmp,
            ".EMF" => XlsxPictureFormat.Emf,
            ".GIF" => XlsxPictureFormat.Gif,
            ".ICO" => XlsxPictureFormat.Icon,
            ".JPEG" or ".JPG" => XlsxPictureFormat.Jpeg,
            ".PCX" => XlsxPictureFormat.Pcx,
            ".PNG" => XlsxPictureFormat.Png,
            ".TIFF" or ".TIF" => XlsxPictureFormat.Tiff,
            ".WEBP" => XlsxPictureFormat.Webp,
            ".WMF" => XlsxPictureFormat.Wmf,
            _ => throw new ArgumentException("The image format is not supported. Use PNG, JPEG, GIF, BMP, TIFF, EMF, WMF, ICO, WebP, or PCX.", nameof(imagePath)),
        };
    }

    private void AddTextToOccurrence(XlsxHFText hfText, XlsxHFOccurrence occurrence)
    {
        if (texts.TryGetValue(occurrence, out List<XlsxHFText> hfTexts))
            hfTexts.Add(hfText);
        else
            texts.Add(occurrence, [hfText]);

        this.HeaderFooter.Changed = true;
    }

    public IXlsxRichString AddText(XlsxHFPredefinedText predefinedText, XlsxHFOccurrence occurrence)
    {
        var hfText = predefinedText switch
        {
            XlsxHFPredefinedText.PageNumber => "&P",
            XlsxHFPredefinedText.NumberOfPages => "&N",
            XlsxHFPredefinedText.Date => "&D",
            XlsxHFPredefinedText.Time => "&T",
            XlsxHFPredefinedText.Path => "&Z",
            XlsxHFPredefinedText.File => "&F",
            XlsxHFPredefinedText.SheetName => "&A",
            XlsxHFPredefinedText.FullPath => "&Z&F",
            _ => throw new NotImplementedException(),
        };
        return AddText(hfText, occurrence);
    }

    public void Clear(XlsxHFOccurrence occurrence = XlsxHFOccurrence.AllPages)
    {
        if (occurrence == XlsxHFOccurrence.AllPages)
        {
            ClearOccurrence(XlsxHFOccurrence.EvenPages);
            ClearOccurrence(XlsxHFOccurrence.FirstPage);
            ClearOccurrence(XlsxHFOccurrence.OddPages);
        }
        else
        {
            ClearOccurrence(occurrence);
        }
    }

    private void ClearOccurrence(XlsxHFOccurrence occurrence)
    {
        texts.Remove(occurrence);
    }
}
