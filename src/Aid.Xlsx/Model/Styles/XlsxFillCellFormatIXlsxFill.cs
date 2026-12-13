using Aid.Xlsx.Model.Styles.Colors;

namespace Aid.Xlsx.Model.Styles;

internal sealed partial class XlsxFillCellFormat : IXlsxFill
{
    XlsxColor IXlsxFill.BackgroundColor
    {
        get => BackgroundColor;
        set => BackgroundColor = value;
    }

    XlsxColor IXlsxFill.PatternColor
    {
        get => PatternColor;
        set => PatternColor = value;
    }

    XlsxFillPatternValues IXlsxFill.PatternType
    {
        get => PatternType;
        set => PatternType = value;
    }

    bool IXlsxFill.HasGradient => GradientValue is not null;

    XlsxGradientFill? IXlsxFill.Gradient => GradientValue;

    IXlsxStyle IXlsxFill.SetLinearGradient(double degrees, IReadOnlyList<XlsxGradientStop> stops)
    {
        return SetLinearGradient(degrees, stops);
    }

    IXlsxStyle IXlsxFill.SetPathGradient(
        double innerLeft,
        double innerRight,
        double innerTop,
        double innerBottom,
        IReadOnlyList<XlsxGradientStop> stops)
    {
        return SetPathGradient(innerLeft, innerRight, innerTop, innerBottom, stops);
    }

    IXlsxStyle IXlsxFill.SetBackgroundColor(XlsxColor value)
    {
        BackgroundColor = value;
        return _parent;
    }

    IXlsxStyle IXlsxFill.SetPatternColor(XlsxColor value)
    {
        PatternColor = value;
        return _parent;
    }

    IXlsxStyle IXlsxFill.SetPatternType(XlsxFillPatternValues value)
    {
        PatternType = value;
        return _parent;
    }

    bool IEquatable<IXlsxFill>.Equals(IXlsxFill? other)
    {
        if (other is null)
            return false;

        // This is a "business" equality, i.e. will both fills look the same.
        XlsxGradientFill? gradient = GradientValue;
        if (gradient is not null)
            return gradient.Matches(other.Gradient);

        if (_parent.Resolve(static x => x.Fill.Pattern) is null)
            return false;

        if (!HasFill(this) && !HasFill(other))
            return true;

        if (PatternType != other.PatternType)
            return false;

        if (BackgroundColor != other.BackgroundColor)
            return false;

        XlsxColor? patternColor = UsesPatternColor(this) ? PatternColor : null;
        XlsxColor? otherPatternColor = UsesPatternColor(other) ? other.PatternColor : null;
        if (patternColor != otherPatternColor)
            return false;

        return true;

        static bool HasFill(IXlsxFill fill)
        {
            XlsxFillPatternValues patternType = fill.PatternType;
            if (patternType == XlsxFillPatternValues.None)
                return false;

            if (patternType == XlsxFillPatternValues.Solid && fill.BackgroundColor.IsAuto)
                return false;

            return true;
        }

        static bool UsesPatternColor(IXlsxFill fill)
        {
            return fill.PatternType is not XlsxFillPatternValues.None and not XlsxFillPatternValues.Solid;
        }
    }
}
