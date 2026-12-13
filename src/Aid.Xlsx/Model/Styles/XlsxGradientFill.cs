using Aid.Xlsx.Model.Grid.Coordinates;
using Aid.Xlsx.Model.Styles.Colors;
using Aid.Xlsx.Model.Styles.Formatting;

namespace Aid.Xlsx.Model.Styles;

/// <summary>
/// The kind of a gradient fill.
/// </summary>
public enum XlsxGradientFillType
{
    /// <summary>
    /// The color changes along a line at an angle.
    /// </summary>
    Linear,

    /// <summary>
    /// The color changes from an inner rectangle to the cell borders.
    /// </summary>
    Path
}

/// <summary>
/// A color stop of a gradient fill.
/// </summary>
public sealed class XlsxGradientStop
{
    /// <summary>
    /// Creates a stop at a position between 0 (the start) and 1 (the end).
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException"><paramref name="position"/> is not between 0 and 1.</exception>
    /// <exception cref="ArgumentNullException"><paramref name="color"/> is <see langword="null"/>.</exception>
    public XlsxGradientStop(double position, XlsxColor color)
    {
        ArgumentNullException.ThrowIfNull(color);
        if (double.IsNaN(position) || double.IsInfinity(position) || position is < 0 or > 1)
            throw new ArgumentOutOfRangeException(nameof(position), "The position must be between 0 and 1.");

        Position = position;
        Color = color;
    }

    /// <summary>
    /// Position of the stop from 0 (the start) to 1 (the end).
    /// </summary>
    public double Position { get; }

    /// <summary>
    /// Color of the stop.
    /// </summary>
    public XlsxColor Color { get; }
}

/// <summary>
/// A gradient fill of a cell: either linear or path.
/// </summary>
public sealed class XlsxGradientFill
{
    private readonly XlsxGradientStop[] _stops;

    private XlsxGradientFill(
        XlsxGradientFillType type,
        double degrees,
        double innerLeft,
        double innerRight,
        double innerTop,
        double innerBottom,
        XlsxGradientStop[] stops)
    {
        Type = type;
        Degrees = degrees;
        InnerLeft = innerLeft;
        InnerRight = innerRight;
        InnerTop = innerTop;
        InnerBottom = innerBottom;
        _stops = stops;
    }

    /// <summary>
    /// Kind of the gradient.
    /// </summary>
    public XlsxGradientFillType Type { get; }

    /// <summary>
    /// Angle of a linear gradient, in degrees. Zero for a path gradient.
    /// </summary>
    public double Degrees { get; }

    /// <summary>
    /// Left side of the inner rectangle of a path gradient, as a fraction of the cell width.
    /// </summary>
    public double InnerLeft { get; }

    /// <summary>
    /// Right side of the inner rectangle of a path gradient, as a fraction of the cell width.
    /// </summary>
    public double InnerRight { get; }

    /// <summary>
    /// Top side of the inner rectangle of a path gradient, as a fraction of the cell height.
    /// </summary>
    public double InnerTop { get; }

    /// <summary>
    /// Bottom side of the inner rectangle of a path gradient, as a fraction of the cell height.
    /// </summary>
    public double InnerBottom { get; }

    /// <summary>
    /// Color stops ordered by position.
    /// </summary>
    public IReadOnlyList<XlsxGradientStop> Stops => _stops;

    /// <summary>
    /// Creates a linear gradient.
    /// </summary>
    /// <param name="degrees">Angle in degrees, from 0 to 360.</param>
    /// <param name="stops">Color stops with unique positions.</param>
    /// <exception cref="ArgumentOutOfRangeException">The angle is outside 0 to 360.</exception>
    /// <exception cref="ArgumentException">A stop position is duplicated.</exception>
    public static XlsxGradientFill CreateLinear(double degrees, IReadOnlyList<XlsxGradientStop> stops)
    {
        ArgumentNullException.ThrowIfNull(stops);
        if (double.IsNaN(degrees) || double.IsInfinity(degrees) || degrees is < 0 or > 360)
            throw new ArgumentOutOfRangeException(nameof(degrees), "The angle must be between 0 and 360 degrees.");

        return new XlsxGradientFill(XlsxGradientFillType.Linear, degrees, 0, 0, 0, 0, Normalize(stops));
    }

    /// <summary>
    /// Creates a path gradient with an inner rectangle and a transition to the cell borders.
    /// </summary>
    /// <param name="innerLeft">Left side of the inner rectangle, from 0 to 1.</param>
    /// <param name="innerRight">Right side of the inner rectangle, from 0 to 1.</param>
    /// <param name="innerTop">Top side of the inner rectangle, from 0 to 1.</param>
    /// <param name="innerBottom">Bottom side of the inner rectangle, from 0 to 1.</param>
    /// <param name="stops">Color stops with unique positions.</param>
    /// <exception cref="ArgumentOutOfRangeException">A fraction is outside 0 to 1.</exception>
    /// <exception cref="ArgumentException">The rectangle is inverted or a stop position is duplicated.</exception>
    public static XlsxGradientFill CreatePath(
        double innerLeft,
        double innerRight,
        double innerTop,
        double innerBottom,
        IReadOnlyList<XlsxGradientStop> stops)
    {
        ArgumentNullException.ThrowIfNull(stops);
        ValidateFraction(innerLeft, nameof(innerLeft));
        ValidateFraction(innerRight, nameof(innerRight));
        ValidateFraction(innerTop, nameof(innerTop));
        ValidateFraction(innerBottom, nameof(innerBottom));
        if (innerLeft > innerRight)
            throw new ArgumentException("The inner rectangle is inverted horizontally.", nameof(innerLeft));
        if (innerTop > innerBottom)
            throw new ArgumentException("The inner rectangle is inverted vertically.", nameof(innerTop));

        return new XlsxGradientFill(
            XlsxGradientFillType.Path,
            degrees: 0,
            innerLeft,
            innerRight,
            innerTop,
            innerBottom,
            Normalize(stops));
    }

    internal static XlsxGradientFill? FromFill(XlsxFillFormatValue fill)
    {
        if (fill.LinearGradient is { } linear)
            return FromLinear(linear);
        if (fill.PathGradient is { } path)
            return FromPath(path);
        return null;
    }

    internal static XlsxGradientFill? FromDifferentialFill(XlsxDifferentialFillValue fill)
    {
        if (fill.LinearGradient is { } linear)
            return FromLinear(linear);
        if (fill.PathGradient is { } path)
            return FromPath(path);
        return null;
    }

    internal XlsxLinearGradientFill ToLinear()
    {
        if (Type != XlsxGradientFillType.Linear)
            throw new InvalidOperationException("The gradient is not linear.");

        return new XlsxLinearGradientFill
        {
            Degrees = Degrees,
            Stops = CreateStops(),
        };
    }

    internal XlsxPathGradientFill ToPath()
    {
        if (Type != XlsxGradientFillType.Path)
            throw new InvalidOperationException("The gradient is not a path gradient.");

        return new XlsxPathGradientFill
        {
            InnerLeft = InnerLeft,
            InnerRight = InnerRight,
            InnerTop = InnerTop,
            InnerBottom = InnerBottom,
            Stops = CreateStops(),
        };
    }

    internal bool Matches(XlsxGradientFill? other)
    {
        if (other is null || Type != other.Type || Degrees != other.Degrees
            || InnerLeft != other.InnerLeft || InnerRight != other.InnerRight
            || InnerTop != other.InnerTop || InnerBottom != other.InnerBottom
            || _stops.Length != other._stops.Length)
            return false;

        for (var index = 0; index < _stops.Length; index++)
        {
            if (_stops[index].Position != other._stops[index].Position
                || _stops[index].Color != other._stops[index].Color)
                return false;
        }

        return true;
    }

    private static XlsxGradientFill FromLinear(XlsxLinearGradientFill fill)
    {
        return new XlsxGradientFill(
            XlsxGradientFillType.Linear,
            fill.Degrees,
            0,
            0,
            0,
            0,
            [.. fill.Stops.OrderBy(stop => stop.Key.Value).Select(stop => new XlsxGradientStop(stop.Key.Value, stop.Value))]);
    }

    private static XlsxGradientFill FromPath(XlsxPathGradientFill fill)
    {
        return new XlsxGradientFill(
            XlsxGradientFillType.Path,
            degrees: 0,
            fill.InnerLeft.Value,
            fill.InnerRight.Value,
            fill.InnerTop.Value,
            fill.InnerBottom.Value,
            [.. fill.Stops.OrderBy(stop => stop.Key.Value).Select(stop => new XlsxGradientStop(stop.Key.Value, stop.Value))]);
    }

    private IReadOnlyDictionary<FractionOfOne, XlsxColor> CreateStops()
    {
        var stops = new Dictionary<FractionOfOne, XlsxColor>(_stops.Length);
        foreach (XlsxGradientStop stop in _stops)
            stops.Add(stop.Position, stop.Color);

        return stops;
    }

    private static XlsxGradientStop[] Normalize(IReadOnlyList<XlsxGradientStop> stops)
    {
        if (stops.Any(stop => stop is null))
            throw new ArgumentException("The stop collection contains null.", nameof(stops));

        XlsxGradientStop[] ordered = [.. stops.OrderBy(stop => stop.Position)];
        for (var index = 1; index < ordered.Length; index++)
        {
            if (ordered[index - 1].Position == ordered[index].Position)
                throw new ArgumentException("Stop positions must be unique.", nameof(stops));
        }

        return ordered;
    }

    private static void ValidateFraction(double value, string parameterName)
    {
        if (double.IsNaN(value) || double.IsInfinity(value) || value is < 0 or > 1)
            throw new ArgumentOutOfRangeException(parameterName, "The fraction must be between 0 and 1.");
    }
}
