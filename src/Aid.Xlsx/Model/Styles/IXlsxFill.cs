using Aid.Xlsx.Model.Styles.Colors;

namespace Aid.Xlsx.Model.Styles;

public enum XlsxFillPatternValues
{
    DarkDown,
    DarkGray,
    DarkGrid,
    DarkHorizontal,
    DarkTrellis,
    DarkUp,
    DarkVertical,
    Gray0625,
    Gray125,
    LightDown,
    LightGray,
    LightGrid,
    LightHorizontal,
    LightTrellis,
    LightUp,
    LightVertical,
    MediumGray,
    None,

    /// <summary>
    /// For solid fill, the fill color is taken from the <see cref="IXlsxFill.PatternColor"/>.
    /// The <see cref="IXlsxFill.BackgroundColor"/> is not used.
    /// </summary>
    Solid
}

public interface IXlsxFill : IEquatable<IXlsxFill>
{
    /// <summary>
    /// Gets or set the background color of a fill.
    /// </summary>
    /// <remarks>
    /// Setter will automatically change the fill to an empty pattern fill if needed (e.g.,
    /// from a gradient fill). It then sets the background color and updates the pattern type
    /// if necessary:
    /// <list type="bullet">
    ///   <item>If the set color is transparent, and the fill type is <see cref="XlsxFillPatternValues.Solid"/>
    ///     the fill type becomes <see cref="XlsxFillPatternValues.None"/>.</item>
    ///   <item>If the set color is not transparent and the fill type is <see cref="XlsxFillPatternValues.None"/>,
    ///     the fill type is changed to <see cref="XlsxFillPatternValues.Solid"/>.</item>
    /// </list>
    /// </remarks>
    XlsxColor BackgroundColor { get; set; }

    /// <summary>
    /// Gets or set the pattern color of a fill.
    /// </summary>
    XlsxColor PatternColor { get; set; }

    /// <summary>
    /// Change pattern type of a fill.
    /// </summary>
    /// <remarks>
    /// If the pattern type is changed from <see cref="XlsxFillPatternValues.None"/> to
    /// a different pattern type, the <see cref="BackgroundColor"/> is set to
    /// a <see cref="XlsxThemeColor.Text1"/> color.
    /// </remarks>
    XlsxFillPatternValues PatternType { get; set; }

    /// <summary>
    /// Gets a value indicating whether the fill is a gradient fill rather than a pattern fill.
    /// </summary>
    bool HasGradient { get; }

    /// <summary>
    /// Gets the gradient of the fill, or <see langword="null"/> when the fill is a pattern.
    /// </summary>
    XlsxGradientFill? Gradient { get; }

    /// <summary>
    /// Replaces the fill with a linear gradient. The angle is in degrees from 0 to 360.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The angle is outside 0 to 360.</exception>
    /// <exception cref="ArgumentException">Stop positions are duplicated.</exception>
    IXlsxStyle SetLinearGradient(double degrees, IReadOnlyList<XlsxGradientStop> stops);

    /// <summary>
    /// Replaces the fill with a path gradient. The inner rectangle is defined by fractions
    /// from 0 to 1 of the cell width and height.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">A fraction is outside 0 to 1.</exception>
    /// <exception cref="ArgumentException">The rectangle is inverted or stop positions are duplicated.</exception>
    IXlsxStyle SetPathGradient(
        double innerLeft,
        double innerRight,
        double innerTop,
        double innerBottom,
        IReadOnlyList<XlsxGradientStop> stops);

    /// <summary>
    /// Set the background color of a fill.
    /// </summary>
    /// <inheritdoc cref="BackgroundColor"/>
    IXlsxStyle SetBackgroundColor(XlsxColor value);

    /// <summary>
    /// Set the pattern color of a fill.
    /// </summary>
    /// <inheritdoc cref="PatternColor"/>
    IXlsxStyle SetPatternColor(XlsxColor value);

    /// <summary>
    /// Set the pattern type of a fill.
    /// </summary>
    /// <inheritdoc cref="PatternType"/>
    IXlsxStyle SetPatternType(XlsxFillPatternValues value);
}
