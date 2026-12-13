using Aid.Xlsx.Model.Styles.Colors;
using Aid.Xlsx.Model.Styles.Formatting;

namespace Aid.Xlsx.Model.Styles;

/// <summary>
/// An API object to modify fill of a cell range.
/// </summary>
/// <remarks>
/// Most of the various logic that adjusts background color or pattern based on changes to pattern
/// type or background color have been inherited from original implementation.
/// </remarks>
internal sealed partial class XlsxFillCellFormat(XlsxCellFormat parent)
{
    private static readonly XlsxPatternFill PatternNone = new()
    {
        PatternType = XlsxFillPatternValues.None,
        PatternColor = XlsxColor.Automatic,
        BackgroundColor = XlsxColor.Automatic
    };

    private readonly XlsxCellFormat _parent = parent;

    private XlsxColor BackgroundColor
    {
        get => _parent.Resolve(static x => (x.Fill.Pattern ?? PatternNone).BackgroundColor);
        set => _parent.ModifyFill(static (fill, bgColor) =>
        {
            XlsxPatternFill currentPattern = fill.Pattern ?? PatternNone;
            XlsxPatternFill newPattern = currentPattern.WithModifiedBgColor(bgColor);
            return new XlsxFillFormatValue(newPattern);
        }, value);
    }

    private XlsxColor PatternColor
    {
        get => _parent.Resolve(x => (x.Fill.Pattern ?? PatternNone).PatternColor);
        set => _parent.ModifyFill((fill, patternColor) =>
        {
            XlsxPatternFill pattern = fill.Pattern ?? PatternNone;
            return new XlsxFillFormatValue(pattern with { PatternColor = patternColor });
        }, value);
    }

    private XlsxFillPatternValues PatternType
    {
        get => _parent.Resolve(static x => (x.Fill.Pattern ?? PatternNone).PatternType);
        set => _parent.ModifyFill(static (fill, patternType) =>
        {
            XlsxPatternFill pattern = fill.Pattern ?? PatternNone;
            XlsxPatternFill newPattern = pattern.WithModifiedPattern(patternType);
            return new XlsxFillFormatValue(newPattern);
        }, value);
    }

    private XlsxGradientFill? GradientValue => XlsxGradientFill.FromFill(_parent.Resolve(static x => x.Fill));

    private IXlsxStyle SetLinearGradient(double degrees, IReadOnlyList<XlsxGradientStop> stops)
    {
        var gradient = XlsxGradientFill.CreateLinear(degrees, stops);
        _parent.ModifyFill(static (_, value) => new XlsxFillFormatValue(value.ToLinear()), gradient);
        return _parent;
    }

    private IXlsxStyle SetPathGradient(
        double innerLeft,
        double innerRight,
        double innerTop,
        double innerBottom,
        IReadOnlyList<XlsxGradientStop> stops)
    {
        var gradient = XlsxGradientFill.CreatePath(innerLeft, innerRight, innerTop, innerBottom, stops);
        _parent.ModifyFill(static (_, value) => new XlsxFillFormatValue(value.ToPath()), gradient);
        return _parent;
    }

    public override bool Equals(object? obj)
    {
        return obj is IXlsxFill other && (this as IEquatable<IXlsxFill>).Equals(other);
    }

    public override int GetHashCode()
    {
        return 0;
    }

    internal void SetValue(IXlsxFill value)
    {
        // No need for shenanigans with changing pattern fill or colors, the original should be valid and consistent.
        _parent.ModifyFill(static (_, patternFill) => new XlsxFillFormatValue(new XlsxPatternFill
        {
            PatternType = patternFill.PatternType,
            PatternColor = patternFill.PatternColor,
            BackgroundColor = patternFill.BackgroundColor,
        }), value);
    }
}
