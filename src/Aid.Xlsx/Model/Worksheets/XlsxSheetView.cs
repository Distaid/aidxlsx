#nullable disable

// Keep this file CodeMaid organised and cleaned
using Aid.Xlsx.Model.Grid.Coordinates;

namespace Aid.Xlsx.Model.Worksheets;

internal class XlsxSheetView : IXlsxSheetView
{
    private XlsxAddress _topLeftCellAddress;
    private int _zoomScale;

    public XlsxSheetView(XlsxWorksheet worksheet)
    {
        Worksheet = worksheet;
        View = XlsxSheetViewOptions.Normal;

        ZoomScale = 100;
        ZoomScaleNormal = 100;
        ZoomScalePageLayoutView = 100;
        ZoomScaleSheetLayoutView = 100;
    }

    public XlsxSheetView(XlsxWorksheet worksheet, XlsxSheetView sheetView)
        : this(worksheet)
    {
        this.SplitRow = sheetView.SplitRow;
        this.SplitColumn = sheetView.SplitColumn;
        this.HasSplitPanes = sheetView.HasSplitPanes;
        this.FreezePanes = sheetView.FreezePanes;
        this.TopLeftCellAddress = new XlsxAddress(this.Worksheet, sheetView.TopLeftCellAddress.RowNumber, sheetView.TopLeftCellAddress.ColumnNumber, sheetView.TopLeftCellAddress.FixedRow, sheetView.TopLeftCellAddress.FixedColumn);
    }

    public bool FreezePanes { get; set; }
    public int SplitColumn { get; set; }
    public int SplitRow { get; set; }

    public bool HasSplitPanes { get; internal set; }

    IXlsxAddress IXlsxSheetView.TopLeftCellAddress { get => TopLeftCellAddress; set => TopLeftCellAddress = (XlsxAddress)value; }

    public XlsxAddress TopLeftCellAddress
    {
        get => _topLeftCellAddress;
        set
        {
            if (value.HasWorksheet && !value.Worksheet.Equals(this.Worksheet))
                throw new ArgumentException($"The value should be on the same worksheet as the sheet view.");

            _topLeftCellAddress = value;
        }
    }

    public XlsxSheetViewOptions View { get; set; }

    IXlsxWorksheet IXlsxSheetView.Worksheet { get => Worksheet; }
    public XlsxWorksheet Worksheet { get; internal set; }

    public int ZoomScale
    {
        get { return _zoomScale; }
        set
        {
            _zoomScale = value;
            switch (View)
            {
                case XlsxSheetViewOptions.Normal:
                    ZoomScaleNormal = value;
                    break;

                case XlsxSheetViewOptions.PageBreakPreview:
                    ZoomScalePageLayoutView = value;
                    break;

                case XlsxSheetViewOptions.PageLayout:
                    ZoomScaleSheetLayoutView = value;
                    break;
            }
        }
    }

    public int ZoomScaleNormal { get; set; }

    public int ZoomScalePageLayoutView { get; set; }

    public int ZoomScaleSheetLayoutView { get; set; }

    public void Freeze(int rows, int columns)
    {
        HasSplitPanes = false;
        SplitRow = rows;
        SplitColumn = columns;
        FreezePanes = true;
    }

    public void FreezeColumns(int columns)
    {
        HasSplitPanes = false;
        SplitColumn = columns;
        FreezePanes = true;
    }

    public void FreezeRows(int rows)
    {
        HasSplitPanes = false;
        SplitRow = rows;
        FreezePanes = true;
    }

    public void Split(int rows, int columns)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(rows);
        ArgumentOutOfRangeException.ThrowIfNegative(columns);

        SplitRow = rows;
        SplitColumn = columns;
        HasSplitPanes = rows > 0 || columns > 0;
        FreezePanes = false;
    }

    public IXlsxSheetView SetView(XlsxSheetViewOptions value)
    {
        View = value;
        return this;
    }
}
