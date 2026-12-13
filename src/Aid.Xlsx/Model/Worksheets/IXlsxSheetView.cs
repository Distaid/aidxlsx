#nullable disable

// Keep this file CodeMaid organised and cleaned
using Aid.Xlsx.Model.Grid.Coordinates;

namespace Aid.Xlsx.Model.Worksheets;

public enum XlsxSheetViewOptions { Normal, PageBreakPreview, PageLayout }

public interface IXlsxSheetView
{
    /// <summary>
    /// Gets or sets the column after which the horizontal split should take place.
    /// </summary>
    int SplitColumn { get; set; }

    /// <summary>
    /// Gets or sets the row after which the vertical split should take place.
    /// </summary>
    int SplitRow { get; set; }

    /// <summary>
    /// Gets a value indicating whether the sheet uses movable split panes instead of frozen
    /// panes.
    /// </summary>
    bool HasSplitPanes { get; }

    /// <summary>
    /// Splits the window after the given number of rows and columns. A zero keeps that axis
    /// unsplit; calling this method switches the sheet from frozen to split panes.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">A count is negative.</exception>
    void Split(int rows, int columns);

    /// <summary>
    /// Gets or sets the location of the top left visible cell
    /// </summary>
    /// <value>
    /// The scroll position's top left cell.
    /// </value>
    IXlsxAddress TopLeftCellAddress { get; set; }

    XlsxSheetViewOptions View { get; set; }

    IXlsxWorksheet Worksheet { get; }

    /// <summary>
    /// Window zoom magnification for current view representing percent values. Horizontal and vertical scale together.
    /// </summary>
    /// <remarks>Representing percent values ranging from 10 to 400.</remarks>
    int ZoomScale { get; set; }

    /// <summary>
    /// Zoom magnification to use when in normal view. Horizontal and vertical scale together
    /// </summary>
    /// <remarks>Representing percent values ranging from 10 to 400.</remarks>
    int ZoomScaleNormal { get; set; }

    /// <summary>
    /// Zoom magnification to use when in page layout view. Horizontal and vertical scale together.
    /// </summary>
    /// <remarks>Representing percent values ranging from 10 to 400.</remarks>
    int ZoomScalePageLayoutView { get; set; }

    /// <summary>
    /// Zoom magnification to use when in page break preview. Horizontal and vertical scale together.
    /// </summary>
    /// <remarks>Representing percent values ranging from 10 to 400.</remarks>
    int ZoomScaleSheetLayoutView { get; set; }

    /// <summary>
    /// Freezes the specified rows and columns.
    /// </summary>
    /// <param name="rows">The rows to freeze.</param>
    /// <param name="columns">The columns to freeze.</param>
    void Freeze(int rows, int columns);

    /// <summary>
    /// Freezes the left X columns.
    /// </summary>
    /// <param name="columns">The columns to freeze.</param>
    void FreezeColumns(int columns);

    //Boolean FreezePanes { get; set; }
    /// <summary>
    /// Freezes the top X rows.
    /// </summary>
    /// <param name="rows">The rows to freeze.</param>
    void FreezeRows(int rows);

    IXlsxSheetView SetView(XlsxSheetViewOptions value);
}
