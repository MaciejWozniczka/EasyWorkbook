using System.Drawing;
using System.Globalization;
using DocumentFormat.OpenXml;
using EasyWorkbook.Storage;
using A = DocumentFormat.OpenXml.Drawing;

namespace EasyWorkbook;

/// <summary>Fill and line of a chart element.</summary>
public sealed class ChartFormat
{
    private readonly Workbook _workbook;
    private readonly Func<bool, OpenXmlCompositeElement?> _properties;

    /// <param name="workbook">Workbook with the chart.</param>
    /// <param name="properties">Finds the shape properties; the argument tells whether to add missing ones.</param>
    internal ChartFormat(Workbook workbook, Func<bool, OpenXmlCompositeElement?> properties)
    {
        _workbook = workbook;
        _properties = properties;
    }

    /// <summary>Fill.</summary>
    public FillFormat Fill => new(_workbook, _properties);

    /// <summary>Line or border.</summary>
    public LineFormat Line => new(
        _workbook, isNeeded => isNeeded ? _properties(true)!.GetOrAddChild<A.Outline>() : _properties(false)?.GetFirstChild<A.Outline>());
}

/// <summary>Fill of a chart element.</summary>
public sealed class FillFormat
{
    private readonly Workbook _workbook;
    private readonly Func<bool, OpenXmlCompositeElement?> _owner;

    internal FillFormat(Workbook workbook, Func<bool, OpenXmlCompositeElement?> owner)
    {
        _workbook = workbook;
        _owner = owner;
    }

    /// <summary>Color.</summary>
    public ColorFormat ForeColor => new(_workbook, _owner);

    /// <summary>False when there is no fill or line. Setting it to true brings back the automatic one.</summary>
    public bool Visible
    {
        get => _owner(false)?.GetFirstChild<A.NoFill>() is null;
        set
        {
            ColorFormat.SetFill(_owner(true)!, value ? null : new A.NoFill());
            _workbook.Saved = false;
        }
    }

    /// <summary>Transparency from 0 (opaque) to 1 (clear). Set the color first.</summary>
    public double Transparency
    {
        get => 1 - ((ForeColor.Element?.GetFirstChild<A.Alpha>()?.Val?.Value ?? 100_000) / 100_000.0);
        set
        {
            if (value is not (>= 0 and <= 1))
            {
                throw new ArgumentOutOfRangeException(nameof(value), "Transparency must be from 0 to 1.");
            }

            var color = ForeColor.Element ?? throw new InvalidOperationException("Set ForeColor before Transparency.");
            color.SetChild(value == 0 ? null : new A.Alpha { Val = (int)Math.Round((1 - value) * 100_000) });
            _workbook.Saved = false;
        }
    }
}

/// <summary>Line or border of a chart element.</summary>
public sealed class LineFormat
{
    private const double EmusPerPoint = 12700;
    private const double DefaultWeight = 0.75;

    private static readonly EnumMap<MsoLineDashStyle, A.PresetLineDashValues> DashStyles = new(
        (MsoLineDashStyle.msoLineSolid, A.PresetLineDashValues.Solid),
        (MsoLineDashStyle.msoLineSquareDot, A.PresetLineDashValues.SystemDash),
        (MsoLineDashStyle.msoLineRoundDot, A.PresetLineDashValues.SystemDot),
        (MsoLineDashStyle.msoLineDash, A.PresetLineDashValues.Dash),
        (MsoLineDashStyle.msoLineDashDot, A.PresetLineDashValues.DashDot),
        (MsoLineDashStyle.msoLineLongDash, A.PresetLineDashValues.LargeDash),
        (MsoLineDashStyle.msoLineLongDashDot, A.PresetLineDashValues.LargeDashDot));

    private readonly Workbook _workbook;
    private readonly Func<bool, OpenXmlCompositeElement?> _outline;

    internal LineFormat(Workbook workbook, Func<bool, OpenXmlCompositeElement?> outline)
    {
        _workbook = workbook;
        _outline = outline;
    }

    /// <summary>Color.</summary>
    public ColorFormat ForeColor => new(_workbook, _outline);

    /// <summary>False when there is no line. Setting it to true brings back the automatic one.</summary>
    public bool Visible
    {
        get => Fill.Visible;
        set => Fill.Visible = value;
    }

    /// <summary>Transparency from 0 (opaque) to 1 (clear). Set the color first.</summary>
    public double Transparency
    {
        get => Fill.Transparency;
        set => Fill.Transparency = value;
    }

    /// <summary>Thickness in points.</summary>
    public double Weight
    {
        get => ((A.Outline?)_outline(false))?.Width?.Value / EmusPerPoint ?? DefaultWeight;
        set
        {
            if (value is not (>= 0 and <= 1584))
            {
                throw new ArgumentOutOfRangeException(nameof(value), "Weight must be from 0 to 1584 points.");
            }

            ((A.Outline)_outline(true)!).Width = (int)Math.Round(value * EmusPerPoint);
            _workbook.Saved = false;
        }
    }

    /// <summary>Dash style.</summary>
    public MsoLineDashStyle DashStyle
    {
        get => DashStyles.Read(_outline(false)?.GetFirstChild<A.PresetDash>()?.Val?.Value);
        set
        {
            _outline(true)!.SetChild(new A.PresetDash { Val = DashStyles[value] });
            _workbook.Saved = false;
        }
    }

    private FillFormat Fill => new(_workbook, _outline);
}

/// <summary>Color of a chart element.</summary>
public sealed class ColorFormat
{
    private static readonly EnumMap<MsoThemeColorIndex, A.SchemeColorValues> ThemeColors = new(
        (MsoThemeColorIndex.msoThemeColorText1, A.SchemeColorValues.Text1),
        (MsoThemeColorIndex.msoThemeColorBackground1, A.SchemeColorValues.Background1),
        (MsoThemeColorIndex.msoThemeColorText2, A.SchemeColorValues.Text2),
        (MsoThemeColorIndex.msoThemeColorBackground2, A.SchemeColorValues.Background2),
        (MsoThemeColorIndex.msoThemeColorDark1, A.SchemeColorValues.Dark1),
        (MsoThemeColorIndex.msoThemeColorLight1, A.SchemeColorValues.Light1),
        (MsoThemeColorIndex.msoThemeColorDark2, A.SchemeColorValues.Dark2),
        (MsoThemeColorIndex.msoThemeColorLight2, A.SchemeColorValues.Light2),
        (MsoThemeColorIndex.msoThemeColorAccent1, A.SchemeColorValues.Accent1),
        (MsoThemeColorIndex.msoThemeColorAccent2, A.SchemeColorValues.Accent2),
        (MsoThemeColorIndex.msoThemeColorAccent3, A.SchemeColorValues.Accent3),
        (MsoThemeColorIndex.msoThemeColorAccent4, A.SchemeColorValues.Accent4),
        (MsoThemeColorIndex.msoThemeColorAccent5, A.SchemeColorValues.Accent5),
        (MsoThemeColorIndex.msoThemeColorAccent6, A.SchemeColorValues.Accent6));

    private readonly Workbook _workbook;
    private readonly Func<bool, OpenXmlCompositeElement?> _owner;

    internal ColorFormat(Workbook workbook, Func<bool, OpenXmlCompositeElement?> owner)
    {
        _workbook = workbook;
        _owner = owner;
    }

    /// <summary>The color, or null when it is automatic or comes from the theme.</summary>
    public Color? RGB
    {
        get => Element is A.RgbColorModelHex { Val.Value: { } text } && int.TryParse(text, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var rgb)
            ? Color.FromArgb(unchecked((int)0xFF000000) | rgb)
            : null;
        set => SetColor(value is { } color ? new A.RgbColorModelHex { Val = ToHex(color) } : null);
    }

    /// <summary>The theme color, or null when the color does not come from the theme.</summary>
    public MsoThemeColorIndex? ObjectThemeColor
    {
        get => Element is A.SchemeColor { Val: { } value } ? ThemeColors.Read(value.Value) : null;
        set => SetColor(value is { } color ? new A.SchemeColor { Val = ThemeColors[color] } : null);
    }

    internal OpenXmlCompositeElement? Element => (OpenXmlCompositeElement?)_owner(false)?.GetFirstChild<A.SolidFill>()?.FirstChild;

    internal static string ToHex(Color color) => (color.ToArgb() & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture);

    /// <summary>Replaces the fill of any kind; null makes it automatic.</summary>
    internal static void SetFill(OpenXmlCompositeElement owner, OpenXmlElement? fill)
    {
        foreach (var existing in owner.ChildElements.Where(item => item is A.NoFill or A.SolidFill or A.GradientFill or A.PatternFill or A.BlipFill or A.GroupFill).ToList())
        {
            existing.Remove();
        }

        if (fill is not null)
        {
            owner.AddChild(fill);
        }
    }

    private void SetColor(OpenXmlElement? color)
    {
        SetFill(_owner(true)!, color is null ? null : new A.SolidFill(color));
        _workbook.Saved = false;
    }
}

/// <summary>Font of a chart element.</summary>
public sealed class ChartFont
{
    private readonly Workbook _workbook;
    private readonly Func<bool, OpenXmlCompositeElement?> _text;

    /// <param name="workbook">Workbook with the chart.</param>
    /// <param name="text">Finds the element with text and its properties; the argument tells whether to add a missing one.</param>
    internal ChartFont(Workbook workbook, Func<bool, OpenXmlCompositeElement?> text)
    {
        _workbook = workbook;
        _text = text;
    }

    /// <summary>Name of the font, or null when it is automatic.</summary>
    public string? Name
    {
        get => Read(item => item.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
        set => Change(item => item.SetChild(value is null ? null : new A.LatinFont { Typeface = value }));
    }

    /// <summary>Size in points, or null when it is automatic.</summary>
    public double? Size
    {
        get => Read(item => item.FontSize?.Value / 100.0);
        set
        {
            if (value is < 1 or > 4000)
            {
                throw new ArgumentOutOfRangeException(nameof(value), "Size must be from 1 to 4000 points.");
            }

            Change(item => item.FontSize = value is null ? null : (int)Math.Round(value.Value * 100));
        }
    }

    /// <summary>Bold.</summary>
    public bool Bold
    {
        get => Read(item => item.Bold?.Value) ?? false;
        set => Change(item => item.Bold = value);
    }

    /// <summary>Italic.</summary>
    public bool Italic
    {
        get => Read(item => item.Italic?.Value) ?? false;
        set => Change(item => item.Italic = value);
    }

    /// <summary>Color, or null when it is automatic.</summary>
    public Color? Color
    {
        get => _text(false) is null ? null : new ColorFormat(_workbook, _ => Properties(_text(false)!).FirstOrDefault()).RGB;
        set => Change(item => ColorFormat.SetFill(item, value is { } color ? new A.SolidFill(new A.RgbColorModelHex { Val = ColorFormat.ToHex(color) }) : null));
    }

    private static IEnumerable<A.TextCharacterPropertiesType> Properties(OpenXmlElement text) =>
        text.Descendants<A.TextCharacterPropertiesType>().Where(item => item is A.DefaultRunProperties or A.RunProperties);

    private T? Read<T>(Func<A.TextCharacterPropertiesType, T?> read) =>
        _text(false) is { } text && Properties(text).FirstOrDefault() is { } properties ? read(properties) : default;

    private void Change(Action<A.TextCharacterPropertiesType> change)
    {
        var text = _text(true)!;
        foreach (var paragraph in text.Elements<A.Paragraph>())
        {
            paragraph.GetOrAddChild<A.ParagraphProperties>().GetOrAddChild<A.DefaultRunProperties>();
        }

        foreach (var properties in Properties(text).ToList())
        {
            change(properties);
        }

        _workbook.Saved = false;
    }
}
