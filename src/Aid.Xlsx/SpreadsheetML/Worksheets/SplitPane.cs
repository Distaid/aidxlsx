using Aid.Xlsx.Infrastructure.Utilities;
using Aid.Xlsx.Model.Styles;
using Aid.Xlsx.Model.Worksheets;

namespace Aid.Xlsx.SpreadsheetML.Worksheets;

/// <summary>
/// Converts between cell counts and the twip offsets Excel uses for split panes.
/// </summary>
internal static class SplitPane
{
    internal static int GetColumnOffset(XlsxWorksheet worksheet, int columns)
    {
        if (columns <= 0)
            return 0;

        IXlsxFont font = worksheet.Workbook.Style.Font;
        var pixels = 0;
        for (var index = 1; index <= columns; index++)
            pixels += XlsxHelper.NoCToPixels(worksheet.Column(index).Width, font, worksheet.Workbook);

        return PixelsToTwips(worksheet.Workbook.DpiX, pixels);
    }

    internal static int GetRowOffset(XlsxWorksheet worksheet, int rows)
    {
        if (rows <= 0)
            return 0;

        var points = 0.0;
        for (var index = 1; index <= rows; index++)
            points += worksheet.Row(index).Height;

        return (int)Math.Round(points * 20, MidpointRounding.AwayFromZero);
    }

    internal static int GetColumnCount(XlsxWorksheet worksheet, int offsetTwips)
    {
        if (offsetTwips <= 0)
            return 0;

        var targetPixels = TwipsToPixels(worksheet.Workbook.DpiX, offsetTwips);
        IXlsxFont font = worksheet.Workbook.Style.Font;
        var pixels = 0;
        for (var index = 1; index <= XlsxHelper.MaxColumnNumber; index++)
        {
            pixels += XlsxHelper.NoCToPixels(worksheet.Column(index).Width, font, worksheet.Workbook);
            if (pixels >= targetPixels)
                return index;
        }

        return XlsxHelper.MaxColumnNumber;
    }

    internal static int GetRowCount(XlsxWorksheet worksheet, int offsetTwips)
    {
        if (offsetTwips <= 0)
            return 0;

        var targetPoints = offsetTwips / 20.0;
        var points = 0.0;
        for (var index = 1; index <= XlsxHelper.MaxRowNumber; index++)
        {
            points += worksheet.Row(index).Height;
            if (points >= targetPoints)
                return index;
        }

        return XlsxHelper.MaxRowNumber;
    }

    private static int PixelsToTwips(double dpi, int pixels)
    {
        return (int)Math.Round(pixels * 1440.0 / Math.Max(dpi, 1.0), MidpointRounding.AwayFromZero);
    }

    private static int TwipsToPixels(double dpi, int twips)
    {
        return (int)Math.Round(twips * Math.Max(dpi, 1.0) / 1440.0, MidpointRounding.AwayFromZero);
    }
}
