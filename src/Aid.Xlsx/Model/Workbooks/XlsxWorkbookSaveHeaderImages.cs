using Aid.Xlsx.Model.PageSetup;
using Aid.Xlsx.Model.Worksheets;

namespace Aid.Xlsx.Model.Workbooks;

public partial class XlsxWorkbook
{
    private static List<(string ShapeId, XlsxHFImage Image)> CollectHeaderImages(XlsxWorksheet worksheet)
    {
        var images = new List<(string ShapeId, XlsxHFImage Image)>();
        Collect(worksheet.PageSetup.Header as XlsxHeaderFooter);
        Collect(worksheet.PageSetup.Footer as XlsxHeaderFooter);
        return images;

        void Collect(XlsxHeaderFooter? headerFooter)
        {
            if (headerFooter is null)
                return;

            CollectItem((XlsxHFItem)headerFooter.Left);
            CollectItem((XlsxHFItem)headerFooter.Center);
            CollectItem((XlsxHFItem)headerFooter.Right);
        }

        void CollectItem(XlsxHFItem item)
        {
            foreach (XlsxHFImage image in item.Images)
                images.Add((item.ShapeId, image));
        }
    }
}
